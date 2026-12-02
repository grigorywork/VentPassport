from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED
import json

from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

ROOT = Path(__file__).resolve().parent
OUTPUT = ROOT / "dist"
DEFAULT_LAYOUT = "6"
LAYOUTS = [
    dict(id="1", name="По присланному образцу", file="01-po-obraztsu.docx", color="2D333B", pale="F1F2F4"),
    dict(id="2", name="Компактный", file="02-kompaktnyi.docx", color="485C91", pale="EEF0FA"),
    dict(id="3", name="Приточная система", file="03-pritochnaya.docx", color="1B6C5A", pale="E8F4EE"),
    dict(id="4", name="Вытяжная система", file="04-vytyazhnaya.docx", color="45516B", pale="ECF0F6"),
    dict(id="5", name="Приточно-вытяжная система", file="05-pritochno-vytyazhnaya.docx", color="414477", pale="EFEDF8"),
    dict(
        id="6", name="Паспорт системы вентиляции", file="06-pasport-sistemy-ventilyatsii.docx",
        color="273B53", pale="EFF3F7",
        source="https://meganorm.ru/mega_doc/norm_update_01092026/akt_forma/0/sp_73_13330_2016_svod_pravil_vnutrennie.html",
        source_label="СП 73.13330.2016, приложение Е", print_from_word=True,
    ),
    dict(
        id="7", name="Паспорт наладки вентиляции", file="07-pasport-naladki-ventilyatsii.docx",
        color="3A554A", pale="EDF4F0",
        source="https://base.garant.ru/72127956/53f89421bbdaf741eb2d1ecc4ddb4c33/",
        source_label="ГОСТ 34060-2017, приложение А", print_from_word=True,
    ),
    dict(
        id="8", name="Эксплуатационный паспорт вентиляции", file="08-ekspluatatsionnyi-pasport.docx",
        color="4C4D66", pale="F0EFF6",
        source="https://base.garant.ru/71935680/c9c989f1e999992b41b30686f0032f7d/",
        source_label="СП 336.1325800.2017, приложение Д", print_from_word=True,
    ),
]
LAYOUT_NUMBERS = ",".join(layout["id"] for layout in LAYOUTS)
SYSTEM_PASSPORT_EQUIPMENT = (
    ("Вентилятор", "fan"),
    ("Электродвигатель", "motor"),
    ("Воздухонагреватели, включая зональные", "heater"),
    ("Воздухоохладители", "cooler"),
    ("Увлажнитель", "humidifier"),
    ("Теплоутилизатор", "recovery"),
    ("Воздушно-тепловые завесы", "curtain"),
    ("Пылегазоулавливающее устройство", "filter"),
)
CLASSIC_PASSPORT_EQUIPMENT = (
    ("Вентилятор", "fan"),
    ("Электродвигатель", "motor"),
    ("Воздухонагреватели и воздухоохладители", "coil"),
    ("Пылегазоулавливающее устройство", "filter"),
    ("Увлажнитель воздуха", "humidifier"),
)
SHEETS = {
    "systems": {
        "name": "Системы",
        "headers": dict(code="Код системы", system="Система", object="Объект", address="Адрес",
                        zone="Зона / помещения", purpose="Назначение", location="Место установки",
                        date="Дата замеров", operator="Исполнитель", layout="Макет", scheme="Схема / приложение",
                        remarks="Примечания", customer="Заказчик / наладчик", designer="Проектная организация",
                        installer="Монтажная организация", source="Источник факта"),
        "required": ["code", "system"],
    },
    "measurements": {
        "name": "Замеры",
        "headers": dict(code="Код системы", section="Мерное сечение", room="Помещение / решётка",
                        type="Поток", design="Проект, м³/ч", actual="Факт, м³/ч", method="Метод расчёта",
                        area="Площадь, м²", height="Высота, м", volume="Объём, м³", rate="Кратность, 1/ч",
                        people="Люди, чел.", norm="Норма, м³/ч на чел."),
        "required": ["code", "room", "type"],
    },
    "equipment": {
        "name": "Оборудование",
        "headers": dict(code="Код системы", name="Оборудование / обозначение", model="Тип / модель",
                        design="По проекту", actual="Фактически", note="Примечание"),
        "required": ["code", "name"],
    },
}
QUICK_COLUMNS = (
    "system", "room", "design",
    "actual", "type", "method", "area", "height", "volume", "rate", "people", "norm", "section",
    "object", "layout", "address", "zone", "purpose", "location", "date", "operator",
    "scheme", "remarks", "customer", "designer", "installer", "source",
)
AVAILABLE_HEADERS = SHEETS["systems"]["headers"] | SHEETS["measurements"]["headers"]
QUICK_SHEET = {
    "name": "Паспорта",
    "headers": {field: AVAILABLE_HEADERS[field] for field in QUICK_COLUMNS},
    "required": ["system"],
}


def rgb(value):
    return RGBColor.from_string(value)


def shade(cell, fill):
    element = OxmlElement("w:shd")
    element.set(qn("w:fill"), fill)
    cell._tc.get_or_add_tcPr().append(element)


def table(document, records, widths, layout, heading=True, stripe=True):
    grid = document.add_table(rows=0, cols=len(widths))
    grid.style = "Table Grid"
    grid.autofit = False
    for column, width in zip(grid.columns, widths):
        column.width = Cm(width)
    for index, record in enumerate(records):
        row = grid.add_row()
        proper = row._tr.get_or_add_trPr()
        proper.append(OxmlElement("w:cantSplit"))
        if index == 0 and heading:
            proper.append(OxmlElement("w:tblHeader"))
        for cell, value, width in zip(row.cells, record, widths):
            cell.width = Cm(width)
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            paragraph = cell.paragraphs[0]
            paragraph.paragraph_format.space_before = Pt(3)
            paragraph.paragraph_format.space_after = Pt(3)
            run = paragraph.add_run(value)
            if index == 0 and heading:
                shade(cell, layout["color"])
                run.font.color.rgb = rgb("FFFFFF")
                run.bold = True
            elif stripe and index % 2 == (1 if heading else 0):
                shade(cell, layout["pale"])
    return grid


def text(document, value, bold=False):
    paragraph = document.add_paragraph()
    paragraph.add_run(value).bold = bold
    return paragraph


def title(document, value, subtitle):
    p = document.add_paragraph(value, style="Title")
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    if subtitle:
        p = document.add_paragraph(subtitle)
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(9)
    status = text(document, "{issue_status}", True)
    status.alignment = WD_ALIGN_PARAGRAPH.CENTER


def heading(document, value):
    document.add_heading(value, 1)


def metadata(document, layout, width, compact):
    labels = [
        ("Система", "{system}"), ("Объект", "{object}"), ("Адрес", "{address}"),
        ("Зона / помещения", "{zone}"), ("Назначение", "{purpose}"), ("Размещение", "{location}"),
        ("Дата замеров", "{date}"), ("Исполнитель", "{operator}"),
    ]
    if compact:
        records = [tuple(labels[index] + labels[index + 1]) for index in range(0, len(labels), 2)]
        table(document, records, [2.4, width / 2 - 2.4, 2.4, width / 2 - 2.4], layout, heading=False)
    else:
        table(document, labels, [3.8, width - 3.8], layout, heading=False)


def equipment(document, layout, width, section="Оборудование системы", key="equipment", subsection=False):
    if subsection:
        p = text(document, section, True)
        p.paragraph_format.keep_with_next = True
        p.paragraph_format.space_before = Pt(5)
    else:
        heading(document, section)
    table(document, [
        ("Оборудование", "Тип / модель", "Проектные параметры", "Фактические параметры", "Примечание"),
        ("{#" + key + "}{name}", "{model}", "{design}", "{actual}", "{note}{/" + key + "}"),
    ], [width * ratio for ratio in (.19, .16, .225, .225, .20)], layout)
    text(document, "{" + key + "_note}")


def measurements(document, layout, width, key="measurements", kind_column=True, standard=False):
    if standard:
        columns = [
            ("Мерное сечение", "section", .14), ("Помещение / решётка", "room", .30),
            ("Поток", "type", .12), ("{actual_heading}", "actual", .15),
            ("Проект, м³/ч", "design", .15), ("Невязка, %", "delta", .14),
        ]
    else:
        columns = [
            ("Сечение", "section", .09), ("Помещение / решётка", "room", .21),
            ("Поток", "type", .09), ("Проект, м³/ч", "design", .105),
            ("{actual_heading}", "actual", .105), ("Диапазон, м³/ч", "range", .16),
            ("Откл., %", "delta", .10), ("Результат", "status", .14)
        ]
        if not kind_column:
            columns.pop(2)
            columns[1] = ("Помещение / решётка", "room", .30)
    tags = ["{" + field + "}" for _, field, _ in columns]
    tags[0] = "{#" + key + "}" + tags[0]
    tags[-1] += "{/" + key + "}"
    table(document, [tuple(col[0] for col in columns), tags], [width * col[2] for col in columns], layout)
    text(document, "{" + key + "_note}")


def totals(document, layout, width, flow):
    name = {"supply": "Приток", "exhaust": "Вытяжка"}[flow]
    table(document, [(name, "Проект, м³/ч", "{actual_heading}", "Отклонение, %"),
                     ("Итого", "{" + flow + "_design}", "{" + flow + "_actual}", "{" + flow + "_delta}")],
          [width * .25] * 4, layout)


def signatures(document, layout, width, section, extra_space=False):
    heading(document, section)
    text(document, "Схема / приложение — {scheme}")
    text(document, "Источник фактических расходов — {source}")
    text(document, "Примечания — {remarks}")
    if extra_space:
        p = text(document, "Место для схемы или ссылки на отдельный лист")
        p.paragraph_format.space_after = Pt(12)
    signatures_table = table(document, [
        ("Представитель", "Ф. И. О.", "Подпись"),
        ("Заказчик / наладочная организация", "{customer}", ""),
        ("Проектная организация", "{designer}", ""),
        ("Монтажная организация", "{installer}", ""),
    ], [width * .47, width * .31, width * .22], layout)
    for row in signatures_table.rows[:-1]:
        for cell in row.cells:
            cell.paragraphs[0].paragraph_format.keep_with_next = True


def make_standard_passport(document, layout, width):
    kind = layout["id"]
    title(document, layout["name"].upper(), "{system}  •  {object}")

    heading(document, "А. Общие сведения" if kind == "8" else "Общие сведения")
    metadata(document, layout, width, True)

    equipment_heading, prefix, groups, other = {
        "6": ("Е.1 Характеристики оборудования", "Е.1.", SYSTEM_PASSPORT_EQUIPMENT, "equipment_other_standard"),
        "7": ("А.1 Характеристики оборудования", "А.1.", CLASSIC_PASSPORT_EQUIPMENT, "equipment_other"),
        "8": ("Б. Характеристики оборудования", "", CLASSIC_PASSPORT_EQUIPMENT, "equipment_other"),
    }[kind]
    heading(document, equipment_heading)
    for index, (label, key) in enumerate(groups, 1):
        number = f"{prefix}{index}" if prefix else f"{index}."
        equipment(document, layout, width, f"{number} {label}", "equipment_" + key, subsection=True)
    equipment(document, layout, width, "Дополнительное оборудование", other, subsection=True)

    airflow_heading, scheme_heading = {
        "6": ("Е.2 Расход воздуха по помещениям", "Е.3 Схема системы и подписи"),
        "7": ("А.2 Расход воздуха по помещениям", "А.3 Схема с местами измерений и подписи"),
        "8": ("6. Расход воздуха по помещениям", "Схема системы и подписи"),
    }[kind]
    heading(document, airflow_heading)
    measurements(document, layout, width, standard=True)
    text(document, "{check_summary}")
    if kind == "7":
        text(document, "Заключение по результатам наладки __________________________")
    signatures(document, layout, width, scheme_heading)


def make_template(layout):
    kind = layout["id"]
    document = Document()
    section = document.sections[0]
    section.page_width = Cm(29.7 if kind == "5" else 21)
    section.page_height = Cm(21 if kind == "5" else 29.7)
    if kind == "5":
        from docx.enum.section import WD_ORIENT
        section.orientation = WD_ORIENT.LANDSCAPE
    margin = 1.5 if kind == "2" else 1.65
    section.left_margin = section.right_margin = Cm(margin)
    section.top_margin = Cm(1.35 if kind == "2" else 1.55)
    section.bottom_margin = Cm(1.45)
    section.footer_distance = Cm(.75)
    width = (29.7 if kind == "5" else 21) - margin * 2

    styles = document.styles
    normal = styles["Normal"]
    family = "Times New Roman" if kind == "1" else "Calibri"
    directional = kind in {"3", "4"}
    normal.font.name = family
    normal.font.size = Pt(9 if kind == "2" else 10)
    normal.paragraph_format.space_after = Pt(4)
    normal.paragraph_format.line_spacing = 1.02 if kind == "2" else 1.08
    if directional:
        normal.font.size = Pt(9.5)
        normal.paragraph_format.space_after = Pt(2.5)
        normal.paragraph_format.line_spacing = 1.02
    for style_name, size in [("Title", 19 if kind == "2" else 22), ("Heading 1", 11.5 if kind == "2" else 13)]:
        style = styles[style_name]
        style.font.name = family
        style.font.size = Pt(size)
        style.font.color.rgb = rgb(layout["color"])
        style.font.bold = True
        style.paragraph_format.space_before = Pt(8 if style_name == "Heading 1" else 0)
        style.paragraph_format.space_after = Pt(5)

    footer = section.footer.paragraphs[0]
    footer.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    run = footer.add_run("{footer_label}Паспорт системы  •  {system}")
    run.font.size = Pt(8)
    run.font.color.rgb = rgb(layout["color"])

    if kind == "1":
        title(document, "ПАСПОРТ ВЕНТИЛЯЦИОННОЙ СИСТЕМЫ", "{system}")
        heading(document, "А. Общие данные")
        metadata(document, layout, width, False)
        heading(document, "Б. Основные технические характеристики оборудования")
        for heading_text, key in [
            ("1. Вентилятор", "fan"), ("2. Электродвигатель", "motor"),
            ("3. Воздухонагреватели и воздухоохладители", "coil"),
            ("4. Пылегазоулавливающие устройства и фильтры", "filter"),
            ("5. Увлажнитель воздуха", "humidifier"), ("Прочее оборудование", "other"),
        ]:
            equipment(document, layout, width, heading_text, "equipment_" + key, subsection=True)
        heading(document, "В. Расходы воздуха по помещениям (по сети)")
        measurements(document, layout, width)
        text(document, "{check_summary}")
        signatures(document, layout, width, "Схема системы и подписи", True)
    elif kind == "2":
        title(document, "Паспорт вентиляции", "")
        metadata(document, layout, width, True)
        heading(document, "Замеры по помещениям")
        measurements(document, layout, width)
        text(document, "{check_summary}")
        equipment(document, layout, width)
        signatures(document, layout, width, "Схема и подписи")
    elif kind in {"3", "4"}:
        supply = kind == "3"
        main_flow = "supply" if supply else "exhaust"
        second_flow = "exhaust" if supply else "supply"
        main_name = "Приток" if supply else "Вытяжка"
        second_name = "Вытяжка" if supply else "Приток"
        title(document, "Паспорт приточной системы" if supply else "Паспорт вытяжной системы", "{system}")
        metadata(document, layout, width, True)
        totals(document, layout, width, main_flow)
        if supply:
            equipment(document, layout, width)
        heading(document, main_name + " · замеры по помещениям")
        measurements(document, layout, width, main_flow + "_rows", False)
        text(document, "{#has_" + second_flow + "}")
        heading(document, second_name + " · дополнительные замеры")
        measurements(document, layout, width, second_flow + "_rows", False)
        text(document, "{/has_" + second_flow + "}")
        text(document, "{check_summary}")
        if not supply:
            equipment(document, layout, width)
        signatures(document, layout, width, "Схема, примечания и подписи")
    elif kind == "5":
        title(document, "Паспорт приточно-вытяжной системы", "{system}  •  {object}")
        metadata(document, layout, width, True)
        table(document, [
            ("Поток", "Проект, м³/ч", "{actual_heading}", "Отклонение, %"),
            ("Приток", "{supply_design}", "{supply_actual}", "{supply_delta}"),
            ("Вытяжка", "{exhaust_design}", "{exhaust_actual}", "{exhaust_delta}"),
        ], [width * .25] * 4, layout)
        heading(document, "Приток · замеры по помещениям")
        measurements(document, layout, width, "supply_rows", False)
        heading(document, "Вытяжка · замеры по помещениям")
        measurements(document, layout, width, "exhaust_rows", False)
        text(document, "{check_summary}")
        equipment(document, layout, width)
        signatures(document, layout, width, "Схема и подписи")
    else:
        make_standard_passport(document, layout, width)
    document.core_properties.title = layout["name"] if "source_label" in layout else "Паспорт вентиляции — " + layout["name"]
    document.core_properties.subject = layout.get("source_label", "Редактируемый макет для программы ПТО")
    document.core_properties.author = "ПТО"
    document.save(OUTPUT / layout["file"])


def make_workbook():
    book = Workbook()
    instructions = book.active
    instructions.title = "Инструкция"
    for row in [
        ["Пакетная выгрузка паспортов вентиляции"],
        ["1. Скопируйте свои данные на три листа. Заполняйте строки со второй. Оставьте заголовки."],
        ["2. Системы — одна строка на паспорт. Код системы должен быть уникальным во всей книге."],
        ["3. Замеры — одна строка на помещение или решётку. Код системы точно совпадает с листом «Системы»."],
        ["4. Оборудование — одна строка на единицу. Если оборудования нет, оставьте этот лист пустым."],
        ["5. Если проектный расход неизвестен, заполните объём и кратность либо площадь, высоту и кратность."],
        ["   Второй способ — указать число людей и норму на человека. Впишите норму из вашей документации."],
        ["   При заполненном столбце «Проект» программа берёт готовое значение."],
        ["   Если факт отсутствует, оставьте ячейку пустой. Такой паспорт будет отмечен как черновик."],
        ["6. В столбце «Макет» выберите номер из списка ниже. Пустая ячейка использует текущий макет программы."],
        [f"   При первом запуске выбран макет №{DEFAULT_LAYOUT} «Паспорт системы вентиляции»."],
        ["7. Откройте книгу в окне «Пакетная выгрузка» и скачайте ZIP с паспортами Word."],
        [],
        ["Пример. Система: код А-П1, обозначение П1, объект Корпус А, макет 3."],
        ["Пример. Помещение 101, Приток, площадь 20 м², высота 2,5 м, кратность 2 → проект 100 м³/ч."],
        [],
        ["Номер макета", "Название", "Нормативная основа"],
        *[[layout["id"], layout["name"], layout.get("source_label", "")] for layout in LAYOUTS],
    ]:
        instructions.append(row)
    instructions.column_dimensions["A"].width = 110
    instructions.column_dimensions["B"].width = 35
    instructions.column_dimensions["C"].width = 42
    legend = next(row for row in instructions.iter_rows() if row[0].value == "Номер макета")
    for cell in [instructions["A1"], *legend[:3]]:
        cell.fill = PatternFill("solid", fgColor="485C91")
        cell.font = Font(color="FFFFFF", bold=True, size=12)
    for key, schema in SHEETS.items():
        sheet = book.create_sheet(schema["name"])
        sheet.append(list(schema["headers"].values()))
        sheet.freeze_panes = "B2"
        for cell in sheet[1]:
            field = list(schema["headers"])[cell.column - 1]
            cell.fill = PatternFill("solid", fgColor="485C91")
            cell.font = Font(color="FFFFFF", bold=True)
            cell.alignment = Alignment(vertical="center", wrap_text=True)
            dimension = sheet.column_dimensions[cell.column_letter]
            dimension.width = max(17, len(str(cell.value)) + 4)
            if field in {"code", "section", "system"}:
                dimension.number_format = "@"
            if field == "date":
                dimension.number_format = "dd.mm.yyyy"
        sheet.row_dimensions[1].height = 29
        if key in {"systems", "measurements"}:
            values = f'"{LAYOUT_NUMBERS}"' if key == "systems" else '"Приток,Вытяжка"'
            validation = DataValidation(type="list", formula1=values, allow_blank=key == "systems")
            validation.showErrorMessage = True
            validation.errorTitle = "Выберите значение из списка"
            validation.error = "Допустимые значения доступны в раскрывающемся списке."
            sheet.add_data_validation(validation)
            column = next(c.column_letter for c in sheet[1] if c.value == schema["headers"]["layout" if key == "systems" else "type"])
            validation.add(f"{column}2:{column}20000")
        if key == "measurements":
            method = DataValidation(type="list", formula1='"Кратность,Люди"', allow_blank=True)
            sheet.add_data_validation(method)
            column = next(c.column_letter for c in sheet[1] if c.value == schema["headers"]["method"])
            method.add(f"{column}2:{column}20000")
    book.save(OUTPUT / "ventilation-batch.xlsx")


def make_quick_workbook():
    book = Workbook()
    sheet = book.active
    sheet.title = QUICK_SHEET["name"]
    sheet.append(list(QUICK_SHEET["headers"].values()))
    sheet.freeze_panes = "B2"
    sheet.row_dimensions[1].height = 30
    sheet.sheet_properties.outlinePr.summaryRight = False
    sheet.sheet_properties.outlinePr.showOutlineSymbols = True
    sheet.sheet_format.outlineLevelCol = 1

    widths = {"system": 20, "room": 34, "design": 20}
    selections = {"type": "Приток,Вытяжка", "method": "Кратность,Люди", "layout": LAYOUT_NUMBERS}
    for cell, field in zip(sheet[1], QUICK_COLUMNS):
        primary = cell.column <= len(widths)
        cell.fill = PatternFill("solid", fgColor="485C91" if primary else "68799D")
        cell.font = Font(color="FFFFFF", bold=True)
        cell.alignment = Alignment(vertical="center", wrap_text=True)
        column = sheet.column_dimensions[cell.column_letter]
        column.width = widths.get(field, max(17, len(str(cell.value)) + 4))
        if not primary:
            column.outlineLevel = 1
            column.hidden = True
        if field in {"system", "room", "section"}:
            column.number_format = "@"
        elif field == "date":
            column.number_format = "dd.mm.yyyy"
        if field in selections:
            validation = DataValidation(type="list", formula1=f'"{selections[field]}"', allow_blank=True)
            if field == "layout":
                validation.showInputMessage = True
                validation.promptTitle = "Макет Word"
                validation.prompt = f"Выберите номер формы. При первом запуске выбран №{DEFAULT_LAYOUT}."
            validation.showErrorMessage = True
            validation.errorTitle = "Выберите значение из списка"
            validation.error = "Допустимые значения доступны в раскрывающемся списке."
            sheet.add_data_validation(validation)
            validation.add(f"{cell.column_letter}2:{cell.column_letter}20000")
    sheet.column_dimensions[get_column_letter(len(widths))].collapsed = True
    book.save(OUTPUT / "ventilation-quick.xlsx")


def write_asset_config():
    config = {"layouts": LAYOUTS, "sheets": SHEETS, "quickSheet": QUICK_SHEET, "defaultLayout": DEFAULT_LAYOUT}
    (OUTPUT / "asset_config.json").write_text(json.dumps(config, ensure_ascii=False), encoding="utf-8")


if __name__ == "__main__":
    OUTPUT.mkdir(exist_ok=True)
    for item in LAYOUTS:
        make_template(item)
    make_workbook()
    make_quick_workbook()
    for filename, items in (("ventilation-layouts.zip", LAYOUTS), ("ventilation-5-layouts.zip", LAYOUTS[:5])):
        with ZipFile(OUTPUT / filename, "w", ZIP_DEFLATED) as archive:
            for item in items:
                archive.write(OUTPUT / item["file"], item["file"])
    write_asset_config()
