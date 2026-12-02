"use strict";

const docxType = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
const workbookType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
const layoutKey = "pto-ventilation-layout";
const layoutsById = new Map(assets.layouts.map(layout => [layout.id, layout]));
const builtInTemplates = new Map();
const validLayoutNumbers = assets.layouts.map(layout => layout.id).join(", ");
const assetBytes = base64 => Uint8Array.from(atob(base64), character => character.charCodeAt(0));
let customTemplate = null;
let batch = null;

function feedback(id, message, error = false) {
  const box = byId(id);
  box.textContent = message;
  box.dataset.error = String(error);
}

function activeTemplate() {
  const selected = byId("layout").value || assets.defaultLayout;
  return selected === "custom" ? customTemplate : builtInTemplate(selected);
}

function builtInTemplate(id) {
  const layout = layoutsById.get(id);
  if (!layout) throw new Error("Неизвестный номер макета: " + id);
  if (!builtInTemplates.has(id)) builtInTemplates.set(id, { name: layout.file, bytes: assetBytes(layout.data) });
  return builtInTemplates.get(id);
}

function layoutForPrint(id = layoutSelect.value) {
  const selected = id || assets.defaultLayout;
  if (selected === "custom") return { layout: assets.defaultLayout, template: customTemplate };
  return { layout: selected, template: layoutsById.get(selected)?.print_from_word ? builtInTemplate(selected) : null };
}

function cleanFilename(value) {
  return value.trim().replace(/[<>:"/\\|?*\x00-\x1f]/g, "_").replace(/[. ]+$/, "").slice(0, 80);
}

function wordData(draft, simulation = null) {
  const results = draft.rows.filter(isFilled).map(row => calculate(row, simulation?.(row) ?? null));
  const totals = summarize(results);
  const checked = results.filter(result => result.comparison);
  const outside = checked.filter(result => !result.comparison.inTolerance).length;
  const pending = results.length - checked.length;
  const data = Object.fromEntries(fields.map(field => [field, draft[field].trim() || dash]));
  data.scheme = draft.scheme.trim() || draft.schemeAttachment?.name || "________________________";
  for (const field of ["customer", "designer", "installer"]) {
    data[field] = draft[field].trim() || "________________________";
  }
  data.date = draft.date.trim() ? describeDate(draft.date.trim()) : dash;
  data.tolerance = "±8%";
  data.issue_status = simulation ? demoTitle : issueStatus(results);
  data.footer_label = simulation ? "ДЕМО · " : "";
  data.actual_heading = simulation ? "Демо, м³/ч" : "Факт, м³/ч";
  if (simulation) data.source = "Демонстрационный расчёт";
  const count = checked.length ? "в допуске " + (checked.length - outside) + ", вне допуска " + outside : "расчётных строк нет";
  data.check_summary = "Рабочий допуск ±8%: " + count + (pending ? ", без расчёта " + pending : "") + ".";
  const toRow = result => ({
    section: result.row.section.trim() || dash, room: result.row.room.trim() || dash,
    type: types[result.row.type], design: flow(result.design.value),
    actual: simulation && result.actual.value !== null ? "ДЕМО " + flow(result.actual.value) : flow(result.actual.value),
    range: limits(result.design.value), difference: flow(difference(result), { signed: true }),
    delta: result.comparison?.display ?? dash, status: statusLabels[result.status]
  });

  data.measurements = results.map(toRow);
  data.measurements_note = data.measurements.length ? "" : "Замеры не внесены.";
  for (const [type, total] of Object.entries(totals)) {
    const group = results.filter(result => result.row.type === type).map(toRow);
    data[type + "_rows"] = group;
    data[type + "_rows_note"] = group.length ? "" : "Замеры не внесены.";
    data["has_" + type] = group.length > 0;
    data[type + "_design"] = flow(total.design);
    data[type + "_actual"] = simulation && total.actual !== null ? "ДЕМО " + flow(total.actual) : flow(total.actual);
    data[type + "_delta"] = total.comparison?.display ?? dash;
  }
  data.equipment = draft.equipment
    .filter(item => Object.values(item).some(value => value.trim()))
    .map(item => Object.fromEntries(Object.entries(item).map(([field, value]) => [field, value.trim() || dash])));
  data.equipment_note = data.equipment.length ? "" : "Сведения об оборудовании не внесены.";
  const groups = {
    fan: /вентилятор/i, motor: /двигател|мотор/i, heater: /нагревател|калорифер/i,
    cooler: /охладител/i, filter: /фильтр|пылегазоулав|пылеулов/i, humidifier: /увлажнител/i,
    recovery: /теплоутилизат|рекуперат/i, curtain: /завес/i
  };
  const categories = [...Object.keys(groups), "coil", "other", "other_standard"];
  for (const key of categories) data["equipment_" + key] = [];
  for (const item of data.equipment) {
    const category = Object.keys(groups).find(key => groups[key].test(item.name)) ?? "other_standard";
    data["equipment_" + category].push(item);
    if (category === "heater" || category === "cooler") data.equipment_coil.push(item);
    if (["recovery", "curtain", "other_standard"].includes(category)) data.equipment_other.push(item);
  }
  for (const key of categories) {
    const equipment = "equipment_" + key;
    data[equipment + "_note"] = data[equipment].length ? "" : "Сведения не внесены.";
  }
  return data;
}

function openTemplate(template) {
  const zip = new PizZip(template.bytes);
  if (!zip.file("word/document.xml")) throw new Error("Файл должен быть документом Word с расширением .docx.");
  return new docxtemplater(zip, { paragraphLoop: true, linebreaks: true, errorLogging: false, nullGetter: () => "" });
}

function generateWord(template, draft, simulation = null, includeScheme = true) {
  const document = openTemplate(template);
  const data = wordData(draft, simulation);
  const needsDraftNotice = data.issue_status && !document.getFullText().includes("{issue_status}");
  document.render(data);
  const zip = document.getZip();
  if (needsDraftNotice) insertDraftNotice(zip, data.issue_status);
  if (includeScheme && draft.schemeAttachment) appendSchemeToWord(zip, draft.schemeAttachment, draft.system);
  return zip.generate({ type: "uint8array", compression: "DEFLATE" });
}

function insertDraftNotice(zip, title) {
  const path = "word/document.xml";
  const xml = new DOMParser().parseFromString(zip.file(path).asText(), "application/xml");
  const namespace = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
  const body = xml.getElementsByTagNameNS(namespace, "body")[0];
  if (!body) throw new Error("В шаблоне Word отсутствует основная часть документа.");
  const paragraph = xml.createElementNS(namespace, "w:p");
  const run = xml.createElementNS(namespace, "w:r");
  const text = xml.createElementNS(namespace, "w:t");
  text.textContent = title;
  run.append(text);
  paragraph.append(run);
  body.prepend(paragraph);
  zip.file(path, new XMLSerializer().serializeToString(xml));
}

async function renderWordPrint(parent, { template, draft, simulation }) {
  const contents = generateWord(template, draft, simulation, false);
  const xml = new PizZip(contents).file("word/document.xml").asText();
  const pageSize = xml.match(/<w:pgSz\b[^>]*>/)?.[0] ?? "";
  const width = Number(pageSize.match(/\bw:w="(\d+)"/)?.[1]);
  const height = Number(pageSize.match(/\bw:h="(\d+)"/)?.[1]);
  const container = addElement(parent, "article", "");
  container.className = "print-document print-custom";
  container.dataset.landscape = String(width > height || pageSize.includes('w:orient="landscape"'));
  await docx.renderAsync(contents, container, container, {
    className: "pto-word", ignoreHeight: true, ignoreWidth: true, breakPages: false,
    useBase64URL: true, renderAltChunks: false
  });
  appendSchemeToPrint(container, draft);
}

function templateError(error) {
  const issues = error.properties?.errors;
  if (issues?.length) {
    return issues.slice(0, 3).map(item => item.properties?.explanation || item.message).join("\n");
  }
  return error.message || "Не удалось сформировать документ.";
}

const layoutSelect = byId("layout");
const defaultLayout = layoutsById.get(assets.defaultLayout);
for (const layout of [defaultLayout, ...assets.layouts.filter(item => item !== defaultLayout)]) {
  const option = addElement(layoutSelect, "option", layout.id + ". " + layout.name);
  option.value = layout.id;
}
try {
  const previous = localStorage.getItem(layoutKey);
  if (layoutsById.has(previous)) layoutSelect.value = previous;
} catch {}

function refreshLayoutSource() {
  const layout = layoutsById.get(layoutSelect.value);
  const source = byId("layout-source");
  source.hidden = !layout?.source;
  if (layout?.source) {
    const link = byId("layout-source-link");
    link.href = layout.source;
    link.textContent = layout.source_label;
  }
}

refreshLayoutSource();
layoutSelect.addEventListener("change", () => {
  feedback("word-feedback", "");
  refreshLayoutSource();
  if (layoutSelect.value !== "custom") {
    try { localStorage.setItem(layoutKey, layoutSelect.value); } catch {}
  }
});

byId("word-open").addEventListener("click", () => byId("word-dialog").showModal());
byId("download-template").addEventListener("click", () => {
  const template = activeTemplate();
  download(template.name, template.bytes, docxType);
});
byId("pick-template").addEventListener("click", () => byId("word-file").click());
byId("word-file").addEventListener("change", async event => {
  const file = event.target.files[0];
  event.target.value = "";
  if (!file) return;
  try {
    if (!/\.docx$/i.test(file.name)) throw new Error("Выберите файл .docx.");
    const template = { name: file.name, bytes: new Uint8Array(await file.arrayBuffer()) };
    const document = openTemplate(template);
    const tags = Object.keys(wordData(blankPassport()));
    if (!tags.some(tag => document.getFullText().includes("{" + tag + "}") || document.getFullText().includes("{#" + tag + "}"))) {
      throw new Error("В документе отсутствуют поля для подстановки. Возьмите за основу один из встроенных макетов.");
    }
    document.render(wordData(blankPassport()));
    customTemplate = template;
    let option = layoutSelect.querySelector('[value="custom"]');
    if (!option) {
      option = addElement(layoutSelect, "option", "");
      option.value = "custom";
    }
    option.textContent = "Свой макет · " + file.name;
    layoutSelect.value = "custom";
    refreshLayoutSource();
    feedback("word-feedback", "Свой макет загружен на время текущего сеанса.");
  } catch (error) {
    feedback("word-feedback", "Шаблон не открыт. " + templateError(error), true);
  }
});
function exportSingleWord() {
  try {
    const name = cleanFilename(passport.system);
    const simulation = demoEnabled() ? demoOffset : null;
    const bytes = generateWord(activeTemplate(), passport, simulation);
    download((simulation ? "ДЕМО — " : "") + "Паспорт " + (name || "вентиляции") + ".docx", bytes, docxType);
    const message = simulation ? "Демонстрационный Word подготовлен." : "Паспорт Word подготовлен для скачивания.";
    feedback("word-feedback", message);
    notice(message);
  } catch (error) {
    const message = "Паспорт не создан. " + templateError(error);
    feedback("word-feedback", message, true);
    notice(message, true);
  }
}
byId("export-word").addEventListener("click", exportSingleWord);
byId("word-quick").addEventListener("click", exportSingleWord);

function cellText(cell, rowNumber, sheetName) {
  let value = cell?.value;
  if (value && typeof value === "object" && !(value instanceof Date)) {
    const hasFormula = "formula" in value || "sharedFormula" in value;
    if (value.error || (hasFormula && value.result == null)) {
      throw new Error(sheetName + ", строка " + rowNumber + ": ячейка " + cell.address + " содержит ошибку или формулу без сохранённого результата.");
    }
    value = Array.isArray(value.richText) ? value.richText.map(part => part.text).join("") : value.result ?? value.text;
    if (value?.error) throw new Error(sheetName + ", строка " + rowNumber + ": ошибка в ячейке " + cell.address + ".");
  }
  return value instanceof Date ? value.toISOString().slice(0, 10) : String(value ?? "").trim();
}

function sheetRecords(workbook, schema, errors, optional = false) {
  const sheet = workbook.getWorksheet(schema.name);
  if (!sheet) {
    if (!optional) errors.push("В книге отсутствует лист «" + schema.name + "».");
    return [];
  }
  const header = new Map();
  sheet.getRow(1).eachCell((cell, index) => {
    const name = cell.text.trim().replace(/\s+/g, " ").toLowerCase();
    if (name) header.set(name, header.has(name) ? null : index);
  });
  const columns = Object.entries(schema.headers).map(([field, label]) => ({
    field, label, index: header.get(label.toLowerCase()),
  }));
  const missing = columns.filter(({ field, index }) => schema.required.includes(field) && index === undefined);
  const duplicate = columns.filter(({ index }) => index === null);
  if (missing.length) {
    errors.push(schema.name + ": отсутствуют столбцы «" + missing.map(({ label }) => label).join("», «") + "».");
  }
  if (duplicate.length) {
    errors.push(schema.name + ": повторяются столбцы «" + duplicate.map(({ label }) => label).join("», «") + "».");
  }
  if (missing.length || duplicate.length) return [];

  const records = [];
  sheet.eachRow((row, number) => {
    if (number === 1) return;
    try {
      const entries = columns.map(({ field, index }) => [
        field, index ? cellText(row.getCell(index), number, schema.name) : "",
      ]);
      const record = Object.fromEntries(entries);
      if (Object.values(record).some(Boolean)) records.push({ number, record });
    } catch (error) {
      errors.push(error.message);
    }
  });
  return records;
}

function workbookDesign(record) {
  if (record.design) return record.design;
  const hasPeople = Boolean(record.people || record.norm);
  const hasVolume = Boolean(record.volume || record.area || record.height || record.rate);
  if (!record.method && !hasPeople && !hasVolume) return "";
  const requestedMethod = record.method.toLowerCase();
  let method;
  if (requestedMethod === "люди" || (!requestedMethod && hasPeople && !hasVolume)) {
    method = "people";
  } else if (requestedMethod === "кратность" || (!requestedMethod && hasVolume && !hasPeople)) {
    method = "volume";
  } else {
    throw new Error("в столбце «Метод расчёта» выберите «Кратность» или «Люди».");
  }
  return formatDecimal(deriveDesign(record, method), 6, { grouped: false });
}

function newWorkbookSystem(code, record) {
  return { code, layout: record.layout, calculated: 0,
    draft: { ...blankPassport(), ...readFields(record, fields), rows: [] } };
}

function validWorkbookLayout(layout) {
  return !layout || layoutsById.has(layout);
}

function importWorkbookMeasurement(system, record, source, errors, defaultType = "") {
  const type = record.type
    ? Object.keys(types).find(key => types[key].toLowerCase() === record.type.toLowerCase())
    : defaultType;
  if (!type) {
    errors.push(source + "укажите поток «Приток» или «Вытяжка».");
    return;
  }
  if (!record.room) {
    errors.push(source + "укажите помещение или решётку.");
    return;
  }
  if ([record.design, record.actual].some(value => readFlow(value).state === "invalid")) {
    errors.push(source + "расход должен быть неотрицательным числом, до 6 знаков после запятой.");
    return;
  }
  try {
    const design = workbookDesign(record);
    if (!record.design && design) system.calculated += 1;
    system.draft.rows.push({ ...readFields(record, Object.keys(rowFields)), type, design });
  } catch (error) {
    errors.push(source + error.message);
  }
}

function readFullWorkbook(workbook, errors) {
  const sheets = assets.sheets;
  const systems = new Map();
  const systemRows = sheetRecords(workbook, sheets.systems, errors);
  for (const { number, record } of systemRows) {
    const source = "Системы, строка " + number + ": ";
    if (!record.code || !record.system) {
      errors.push(source + "укажите код и обозначение системы.");
      continue;
    }
    if (systems.has(record.code)) {
      errors.push(source + "повторяется код «" + record.code + "».");
      continue;
    }
    if (!validWorkbookLayout(record.layout)) {
      errors.push(source + "выберите номер макета из списка: " + validLayoutNumbers + ".");
    }
    systems.set(record.code, newWorkbookSystem(record.code, record));
  }
  if (!systems.size && !errors.length) errors.push("Добавьте хотя бы одну систему на лист «Системы».");

  const measurements = sheetRecords(workbook, sheets.measurements, errors);
  for (const { number, record } of measurements) {
    const source = "Замеры, строка " + number + ": ";
    const system = systems.get(record.code);
    if (!system) {
      errors.push(source + "код «" + (record.code || "пусто") + "» отсутствует на листе «Системы».");
      continue;
    }
    importWorkbookMeasurement(system, record, source, errors);
  }
  const equipment = sheetRecords(workbook, sheets.equipment, errors, true);
  for (const { number, record } of equipment) {
    const source = "Оборудование, строка " + number + ": ";
    const system = systems.get(record.code);
    if (!system || !record.name) {
      errors.push(source + "проверьте код системы и укажите оборудование.");
      continue;
    }
    system.draft.equipment.push(readFields(record, Object.keys(equipmentFields)));
  }

  return Array.from(systems.values());
}

function readQuickWorkbook(workbook, errors, defaultObject) {
  const schema = assets.quickSheet;
  const measurements = Object.keys(assets.sheets.measurements.headers).filter(field => field !== "code");
  const details = Object.keys(assets.sheets.systems.headers).filter(field => field !== "code" && field !== "system");
  const systems = new Map();
  for (const { number, record } of sheetRecords(workbook, schema, errors)) {
    const source = schema.name + ", строка " + number + ". ";
    if (!record.system) {
      errors.push(source + "Укажите обозначение системы.");
      continue;
    }
    if (!validWorkbookLayout(record.layout)) {
      errors.push(source + "Выберите номер макета из списка: " + validLayoutNumbers + ".");
      continue;
    }

    const key = record.system.toUpperCase();
    let system = systems.get(key);
    if (system) {
      for (const field of details) {
        const value = record[field];
        if (!value) continue;
        const target = field === "layout" ? system : system.draft;
        if (target[field] && target[field] !== value) {
          errors.push(source + "Проверьте «" + schema.headers[field] + "». Для системы " + system.code + " указаны разные значения.");
        } else {
          target[field] = value;
        }
      }
    } else {
      system = newWorkbookSystem(record.system, record);
      systems.set(key, system);
    }

    if (measurements.some(field => record[field])) {
      importWorkbookMeasurement(system, record, source, errors, defaultFlowType(system.draft.system));
    }
  }
  if (!systems.size && !errors.length) errors.push("Добавьте хотя бы одну систему на лист «" + schema.name + "».");
  for (const { draft } of systems.values()) {
    if (!draft.object) draft.object = defaultObject;
  }
  return Array.from(systems.values());
}

async function parseWorkbook(file, defaultObject = passport.object.trim()) {
  if (!/\.xlsx$/i.test(file.name)) throw new Error("Выберите книгу Excel .xlsx.");
  const workbook = new ExcelJS.Workbook();
  try {
    await workbook.xlsx.load(await file.arrayBuffer());
  } catch {
    throw new Error("Книга Excel не читается. Сохраните её в формате .xlsx и повторите загрузку.");
  }
  const errors = [];
  const systems = workbook.getWorksheet(assets.quickSheet.name)
    ? readQuickWorkbook(workbook, errors, defaultObject)
    : readFullWorkbook(workbook, errors);
  if (errors.length) {
    const shown = errors.slice(0, 12);
    const remaining = errors.length - shown.length;
    throw new Error(shown.join("\n") + (remaining ? "\nОсталось исправить ещё строк: " + remaining + "." : ""));
  }
  return systems;
}

const batchExport = byId("export-batch");
const batchReissue = byId("reissue-batch");
const batchInput = byId("workbook-file");
const progress = byId("batch-progress");
const batchList = byId("batch-systems");
const batchCurrentLayout = byId("batch-current-layout");
const printSelected = byId("print-batch-selected");
const printAll = byId("print-batch-all");
let selectedCodes = new Set();

function refreshBatchActions() {
  const total = batch?.length ?? 0;
  const busy = byId("batch-scheme-panel").getAttribute("aria-busy") === "true" || !progress.hidden;
  printSelected.disabled = !selectedCodes.size || busy;
  printAll.disabled = !total || busy;
  batchExport.disabled = !total || busy;
  batchReissue.disabled = batchExport.disabled;
  batchCurrentLayout.hidden = !total;
  printSelected.textContent = "Печать выбранных (" + selectedCodes.size + ")";
  printAll.textContent = "Печать всех (" + total + ")";
}

function renderBatchChecklist() {
  const matches = byId("batch-search").value.trim().toLowerCase();
  byId("batch-checklist").hidden = !batch;
  batchList.replaceChildren();
  for (const { code, draft } of batch ?? []) {
    const title = [draft.system, draft.object, code === draft.system ? "" : code].filter(Boolean).join(" · ");
    if (!title.toLowerCase().includes(matches)) continue;
    const label = addElement(batchList, "label", "");
    const box = addElement(label, "input", "");
    box.type = "checkbox";
    box.checked = selectedCodes.has(code);
    box.addEventListener("change", () => {
      if (box.checked) selectedCodes.add(code);
      else selectedCodes.delete(code);
      refreshBatchActions();
    });
    addElement(label, "span", title);
    if (draft.schemeAttachment) {
      const mark = addElement(label, "span", "Схема");
      mark.className = "scheme-mark";
      mark.title = draft.schemeAttachment.name;
    }
  }
  if (batch && !batchList.children.length) addElement(batchList, "p", "Системы не найдены.");
  refreshBatchSchemePanel();
}

function batchDemoSimulation() {
  if (!byId("batch-demo").checked) return null;
  const mode = byId("batch-demo-mode").value;
  const order = byId("batch-demo-order").value;
  return draft => {
    const assignments = createDemoAssignments(draft.rows, mode, order);
    return row => assignments.get(row) ?? 0;
  };
}

function printFromBatch(selection) {
  const makeSimulation = batchDemoSimulation();
  if (selection.length) startPrint(selection.map(item => ({
    ...layoutForPrint(item.layout || layoutSelect.value),
    draft: { ...item.draft },
    simulation: makeSimulation?.(item.draft) ?? null
  })), (message, error) => feedback("batch-feedback", message, error));
}

byId("batch-search").addEventListener("input", renderBatchChecklist);
byId("pick-all").addEventListener("click", () => {
  selectedCodes = new Set((batch ?? []).map(item => item.code));
  renderBatchChecklist();
});
byId("pick-none").addEventListener("click", () => {
  selectedCodes.clear();
  renderBatchChecklist();
});
printSelected.addEventListener("click", () => printFromBatch((batch ?? []).filter(item => selectedCodes.has(item.code))));
printAll.addEventListener("click", () => printFromBatch(batch ?? []));
byId("batch-open").addEventListener("click", () => {
  batchCurrentLayout.textContent = "Для перевыпуска всех: " + layoutSelect.selectedOptions[0].textContent;
  byId("batch-dialog").showModal();
});
byId("download-workbook").addEventListener("click", () => {
  download("ventilation-quick.xlsx", assetBytes(assets.quickWorkbook), workbookType);
});
byId("download-workbook-full").addEventListener("click", () => {
  download("ventilation-batch.xlsx", assetBytes(assets.workbook), workbookType);
});
byId("pick-workbook").addEventListener("click", () => batchInput.click());
batchInput.addEventListener("change", async event => {
  const file = event.target.files[0];
  event.target.value = "";
  if (!file) return;
  batch = null;
  selectedCodes.clear();
  renderBatchChecklist();
  byId("pick-workbook").disabled = true;
  feedback("batch-feedback", "Проверяю книгу…");
  try {
    batch = await parseWorkbook(file);
    selectedCodes = new Set(batch.map(item => item.code));
    byId("batch-search").value = "";
    renderBatchChecklist();
    const measurements = batch.reduce((sum, item) => sum + item.draft.rows.length, 0);
    const noMeasurements = batch.filter(item => item.draft.rows.length === 0).length;
    const calculated = batch.reduce((sum, item) => sum + item.calculated, 0);
    const drafts = batch.filter(item => issueStatus(item.draft.rows.map(row => calculate(row)))).length;
    feedback("batch-feedback", "Систем: " + batch.length + " · строк замеров: " + measurements +
      (calculated ? " · рассчитано по исходным данным: " + calculated : "") +
      (noMeasurements ? " · систем без замеров: " + noMeasurements : "") +
      (drafts ? " · черновиков: " + drafts : "") + ".");
  } catch (error) {
    feedback("batch-feedback", error.message, true);
  } finally {
    byId("pick-workbook").disabled = false;
    refreshBatchActions();
  }
});

async function exportBatch(useCurrentLayout) {
  if (!batch || batchExport.disabled) return;
  byId("pick-workbook").disabled = true;
  progress.hidden = false;
  refreshBatchSchemePanel();
  progress.max = batch.length;
  progress.value = 0;
  let current = "";
  try {
    const archive = new PizZip();
    const names = new Set();
    const fallback = activeTemplate();
    const makeSimulation = batchDemoSimulation();
    for (const [index, item] of batch.entries()) {
      current = item.code;
      if (index % 4 === 0) {
        feedback("batch-feedback", "Сформировано: " + index + " из " + batch.length + "…");
        await new Promise(resolve => setTimeout(resolve, 0));
      }
      const code = cleanFilename(item.code);
      const system = cleanFilename(item.draft.system);
      const base = "Паспорт " + (system || "вентиляции") + (code && code !== system ? " — " + code : "");
      let name = base + ".docx";
      let suffix = 2;
      while (names.has(name.toLowerCase())) name = base + " (" + suffix++ + ").docx";
      names.add(name.toLowerCase());
      const template = !useCurrentLayout && item.layout ? builtInTemplate(item.layout) : fallback;
      archive.file((makeSimulation ? "ДЕМО — " : "") + name, generateWord(template, item.draft, makeSimulation?.(item.draft) ?? null));
      progress.value = index + 1;
    }
    current = "";
    const bytes = archive.generate({ type: "uint8array", compression: "STORE" });
    download((makeSimulation ? "ДЕМО — " : "") + "Паспорта вентиляции — " + batch.length + ".zip", bytes, "application/zip");
    feedback("batch-feedback", "Архив подготовлен. Паспортов Word: " + batch.length + ".");
  } catch (error) {
    feedback("batch-feedback", (current ? "Ошибка в паспорте «" + current + "». " : "Архив не создан. ") + templateError(error), true);
  } finally {
    progress.hidden = true;
    byId("pick-workbook").disabled = false;
    refreshBatchSchemePanel();
  }
}

batchExport.addEventListener("click", () => exportBatch(false));
batchReissue.addEventListener("click", () => exportBatch(true));

const calcKeys = ["volume", "area", "height", "rate", "people", "norm"];
const calcDialog = byId("calc-dialog");
const calcTarget = byId("calc-row");
const calcMethod = byId("calc-method");
const calcApply = byId("calc-apply");
let calculatedFlow = null;

function refreshCalculator() {
  const volume = calcMethod.value === "volume";
  byId("calc-volume-fields").hidden = !volume;
  byId("calc-people-fields").hidden = volume;
  const input = Object.fromEntries(calcKeys.map(key => [key, byId("calc-" + key).value]));
  calculatedFlow = null;
  try {
    calculatedFlow = deriveDesign(input, calcMethod.value);
    feedback("calc-feedback", "Проект " + flow(calculatedFlow) + " м³/ч. Рабочий диапазон " + limits(calculatedFlow) + " м³/ч.");
  } catch (error) {
    const started = (volume ? [input.area, input.height, input.volume, input.rate] : [input.people, input.norm]).some(value => value.trim());
    feedback("calc-feedback", started ? error.message : "", started);
  }
  calcApply.disabled = calculatedFlow === null;
}

byId("calc-open").addEventListener("click", () => {
  calcTarget.replaceChildren();
  passport.rows.forEach((row, index) => {
    const description = row.room.trim() || row.section.trim() || "без названия";
    const option = addElement(calcTarget, "option", (index + 1) + ". " + description);
    option.value = String(index);
  });
  const create = addElement(calcTarget, "option", "Новая строка");
  create.value = "";
  const emptyRow = passport.rows.findIndex(row => !row.design.trim());
  calcTarget.value = emptyRow === -1 ? "" : String(emptyRow);
  refreshCalculator();
  calcDialog.showModal();
});
calcMethod.addEventListener("change", refreshCalculator);
for (const key of calcKeys) byId("calc-" + key).addEventListener("input", refreshCalculator);
calcApply.addEventListener("click", () => {
  if (calculatedFlow === null) return;
  const create = calcTarget.value === "";
  const index = create ? passport.rows.length : Number(calcTarget.value);
  const row = create ? blankRow(passport.system) : passport.rows[index];
  row.design = formatDecimal(calculatedFlow, 6, { grouped: false });
  if (create) passport.rows.push(row);
  renderRows();
  calcDialog.close();
  storeDraft();
  rows.children[index].querySelector('[data-field="room"]').focus();
});
