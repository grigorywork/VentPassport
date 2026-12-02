"use strict";

const storageKey = "pto-ventilation-passport-v1";
const tableHeaders = [
  "Мерное сечение", "Помещение / решётка", "Поток", "Проект, м³/ч", "Факт, м³/ч",
  "Допуск, м³/ч", "Откл., м³/ч", "Откл., %", "Результат"
];
const byId = id => document.getElementById(id);
const rows = byId("rows");
let demoDraws = new WeakMap();
let demoAssignments = new WeakMap();

function demoEnabled() {
  return byId("demo-toggle").checked;
}

function demoOffset(row) {
  return demoAssignments.get(row) ?? 0;
}

function updateDemoAssignments() {
  if (demoEnabled()) {
    demoAssignments = createDemoAssignments(passport.rows, byId("demo-mode").value, byId("demo-order").value, demoDraws);
  }
}

function refreshDemoRows() {
  updateDemoAssignments();
  passport.rows.forEach((row, index) => refreshRow(rows.children[index], row));
}

let passport = blankPassport();
let loadedNotice = "";
let loadingScheme = false;
try {
  const previous = localStorage.getItem(storageKey);
  if (previous !== null) passport = readPassport(previous);
} catch {
  loadedNotice = "Черновик недоступен. Паспорт можно сохранить отдельным файлом.";
}

function feedback(id, message, error = false) {
  const box = byId(id);
  box.textContent = message;
  box.dataset.error = String(error);
}

function notice(text, error = false) {
  const message = byId("notice");
  message.textContent = text;
  message.dataset.error = String(error);
}

function storeDraft(message = "Черновик сохранён в этом браузере.") {
  try {
    localStorage.setItem(storageKey, JSON.stringify(passport));
    notice(message);
  } catch {
    if (passport.schemeAttachment) {
      try {
        localStorage.setItem(storageKey, JSON.stringify({ ...passport, schemeAttachment: null }));
        notice("Реквизиты сохранены. Чтобы сохранить черновик вместе со схемой, нажмите «Сохранить черновик».", true);
        return;
      } catch {}
    }
    notice("Черновик не сохранился. Используйте кнопку «Сохранить черновик».", true);
  }
}

function renderSchemeFile(message = "", error = false) {
  const attachment = passport.schemeAttachment;
  const status = byId("scheme-file-status");
  status.textContent = message || (attachment ? attachment.name + " · листов: " + attachment.pages.length : "");
  status.dataset.error = String(error);
  byId("scheme-open").textContent = attachment ? "Заменить аксонометрию" : "Прикрепить аксонометрию";
  byId("scheme-remove").hidden = !attachment;
  for (const id of ["scheme-open", "scheme-remove", "word-quick", "export-word", "print"]) {
    byId(id).disabled = loadingScheme;
  }
}

function refreshSummary() {
  const results = passport.rows.filter(isFilled).map(row => calculate(row, demoEnabled() ? demoOffset(row) : null));
  const totals = summarize(results);
  for (const [type, total] of Object.entries(totals)) {
    byId(type + "-design").textContent = flow(total.design);
    byId(type + "-actual").textContent = flow(total.actual);
    byId(type + "-actual-label").textContent = demoEnabled() ? "Демо" : "Факт";
    const deviation = byId(type + "-deviation");
    deviation.textContent = total.comparison?.display ?? dash;
    deviation.className = "stat-value";
    if (total.comparison) deviation.classList.add(total.comparison.inTolerance ? "good" : "bad");
  }
  const good = results.filter(result => result.status === "good").length;
  const bad = results.filter(result => result.status === "bad").length;
  byId("count-good").textContent = good;
  byId("count-bad").textContent = bad;
  byId("count-pending").textContent = results.length - good - bad;
}

function refreshRow(tr, row) {
  const original = calculate(row);
  const result = demoEnabled() ? calculate(row, demoOffset(row)) : original;
  for (const field of ["design", "actual"]) {
    const input = tr.querySelector('[data-field="' + field + '"]');
    if (original[field].state === "invalid") {
      input.setAttribute("aria-invalid", "true");
      input.title = "Введите расход от 0, до 6 знаков после запятой.";
    } else {
      input.removeAttribute("aria-invalid");
      input.removeAttribute("title");
    }
  }
  tr.querySelector(".range").textContent = limits(result.design.value);
  tr.querySelector(".flow-diff").textContent = flow(difference(result), { signed: true });
  tr.querySelector(".delta").textContent = result.comparison?.display ?? dash;
  const demoValue = tr.querySelector(".demo-number");
  demoValue.hidden = !demoEnabled() || result.actual.value === null;
  demoValue.textContent = "Демо: " + flow(result.actual.value);

  const badge = tr.querySelector(".badge");
  badge.textContent = statusLabels[result.status];
  badge.className = "badge " + (["good", "bad", "empty"].includes(result.status) ? result.status : "pending");
  badge.title = result.status === "zero" ? "Процент отклонения рассчитывается при проектном расходе больше нуля." : "";
}

function appendRow(row, index) {
  const tr = byId("row-template").content.firstElementChild.cloneNode(true);
  for (const [field, label] of Object.entries(rowFields)) {
    const control = tr.querySelector('[data-field="' + field + '"]');
    control.value = row[field];
    control.setAttribute("aria-label", label + ", строка " + (index + 1));
    control.addEventListener("input", () => {
      row[field] = control.value;
      if (field === "type") row.automaticType = false;
      if (field === "design" && demoEnabled() && demoAssignments.has(row) !== canSimulateRow(row)) {
        refreshDemoRows();
      } else {
        refreshRow(tr, row);
      }
      refreshSummary();
      storeDraft();
    });
  }
  const remove = tr.querySelector(".remove");
  remove.setAttribute("aria-label", "Удалить строку " + (index + 1));
  remove.addEventListener("click", () => {
    passport.rows.splice(index, 1);
    if (!passport.rows.length) passport.rows.push(blankRow(passport.system));
    renderRows();
    rows.children[Math.min(index, rows.children.length - 1)].querySelector('[data-field="room"]').focus();
    storeDraft();
  });
  refreshRow(tr, row);
  rows.append(tr);
  return tr;
}

function renderRows() {
  updateDemoAssignments();
  rows.replaceChildren();
  passport.rows.forEach(appendRow);
  refreshSummary();
}

function renderPassport() {
  for (const field of fields) byId(field).value = passport[field];
  byId("extra-passport").open = ["address", "zone", "purpose", "location", "date", "operator"]
    .some(field => passport[field].trim());
  setExtraRowFields(demoEnabled() || passport.rows.some(row => row.section.trim() || row.actual.trim() ||
    row.type !== defaultFlowType(passport.system)));
  renderRows();
  renderEquipment();
  renderSchemeFile();
}

function setExtraRowFields(visible) {
  const button = byId("extra-row-fields");
  button.setAttribute("aria-expanded", String(visible));
  button.textContent = visible ? "Скрыть дополнительные поля" : "Показать факт, поток и сечение";
  byId("measurement-table").classList.toggle("compact", !visible);
}

function updateAutomaticTypes() {
  const type = defaultFlowType(passport.system);
  passport.rows.forEach((row, index) => {
    if (!row.automaticType) return;
    row.type = type;
    rows.children[index].querySelector('[data-field="type"]').value = type;
  });
  refreshSummary();
}

function renderEquipment() {
  const container = byId("equipment");
  container.replaceChildren();
  passport.equipment.forEach((item, index) => {
    const card = addElement(container, "div", "");
    card.className = "equipment-card";
    const grid = addElement(card, "div", "");
    grid.className = "fields";
    for (const [field, [label, placeholder]] of Object.entries(equipmentFields)) {
      const wrap = addElement(grid, "label", label);
      const input = addElement(wrap, ["design", "actual", "note"].includes(field) ? "textarea" : "input", "");
      input.className = "control";
      input.placeholder = placeholder;
      input.value = item[field];
      input.addEventListener("input", () => {
        item[field] = input.value;
        storeDraft();
      });
    }
    const footer = addElement(card, "div", "");
    footer.className = "actions";
    const remove = addElement(footer, "button", "Удалить оборудование");
    remove.type = "button";
    remove.className = "remove";
    remove.addEventListener("click", () => {
      passport.equipment.splice(index, 1);
      renderEquipment();
      storeDraft();
      byId("add-equipment").focus();
    });
  });
}

function download(filename, contents, type) {
  const url = URL.createObjectURL(new Blob([contents], { type }));
  const anchor = document.createElement("a");
  anchor.href = url;
  anchor.download = filename;
  document.body.append(anchor);
  anchor.click();
  anchor.remove();
  setTimeout(() => URL.revokeObjectURL(url), 30000);
}

function fileName(extension) {
  const name = passport.system.trim().replace(/[<>:"/\\|?*\x00-\x1f]/g, "_").slice(0, 60);
  return (name ? "ventilation-" + name : "ventilation-passport") + "." + extension;
}

function describeDate(date) {
  return /^\d{4}-\d{2}-\d{2}$/.test(date) ? date.split("-").reverse().join(".") : date;
}

function metadata(draft = passport) {
  return [
    ["Объект", draft.object], ["Система", draft.system],
    ["Адрес", draft.address], ["Зона / помещения", draft.zone],
    ["Назначение", draft.purpose], ["Место установки", draft.location],
    ["Дата замеров", describeDate(draft.date)], ["Исполнитель", draft.operator]
  ];
}

function resultCells(result, csv = false) {
  const numberOptions = { grouped: !csv };
  const values = [
    result.row.section || (csv ? "" : dash), result.row.room, types[result.row.type],
    flow(result.design.value, numberOptions), flow(result.actual.value, numberOptions),
    limits(result.design.value), flow(difference(result), { ...numberOptions, signed: !csv }),
    csv ? result.comparison?.csv ?? "" : result.comparison?.display ?? dash,
    statusLabels[result.status]
  ];
  if (csv) {
    for (const [column, field] of [[3, "design"], [4, "actual"]]) {
      if (result[field].state === "invalid") values[column] = escapeSpreadsheetText(result.row[field]);
      if (result[field].state === "missing") values[column] = "";
    }
    if (difference(result) === null) values[6] = "";
    values[6] = values[6].replace("−", "-");
    values[1] = escapeSpreadsheetText(values[1]);
    values[0] = escapeSpreadsheetText(values[0]);
  }
  return values;
}

function escapeSpreadsheetText(value) {
  return /^[=+\-@＝＋－＠\t\r\n]/u.test(value.trimStart()) || /^[\t\r\n]/.test(value) ? "'" + value : value;
}

function exportCsv() {
  const results = passport.rows.filter(isFilled).map(row => calculate(row));
  const lines = [
    ["Лист замеров расхода воздуха"],
    ...metadata().map(([label, value]) => [label, escapeSpreadsheetText(value)]),
    ["Допуск", "±8%"], [],
    tableHeaders, ...results.map(result => resultCells(result, true))
  ];
  const totals = summarize(results);
  lines.push([], ["Итого", "Проект, м³/ч", "Факт, м³/ч", "Откл., %"]);
  for (const [type, total] of Object.entries(totals)) {
    lines.push([
      types[type], flow(total.design, { grouped: false }),
      flow(total.actual, { grouped: false }), total.comparison?.csv ?? ""
    ]);
  }
  const csv = lines.map(line => line.map(value => '"' + String(value).replaceAll('"', '""') + '"').join(";")).join("\r\n");
  download(fileName("csv"), "\ufeff" + csv, "text/csv;charset=utf-8");
  notice("Таблица CSV подготовлена для скачивания.");
}

function addElement(parent, tag, content) {
  const element = document.createElement(tag);
  element.textContent = content;
  parent.append(element);
  return element;
}

function hasData() {
  return passport.schemeAttachment || fields.some(field => passport[field].trim()) || passport.rows.some(isFilled) ||
    passport.equipment.some(item => Object.values(item).some(value => value.trim()));
}

for (const field of fields) {
  byId(field).addEventListener("input", event => {
    passport[field] = event.target.value;
    if (field === "system") updateAutomaticTypes();
    storeDraft();
  });
}
byId("extra-row-fields").addEventListener("click", event => {
  setExtraRowFields(event.currentTarget.getAttribute("aria-expanded") !== "true");
});
byId("add").addEventListener("click", () => {
  const row = blankRow(passport.system);
  passport.rows.push(row);
  appendRow(row, passport.rows.length - 1).querySelector('[data-field="room"]').focus();
  storeDraft();
});
byId("add-equipment").addEventListener("click", () => {
  passport.equipment.push(Object.fromEntries(Object.keys(equipmentFields).map(field => [field, ""])));
  renderEquipment();
  byId("equipment").lastElementChild.querySelector("input").focus();
  storeDraft();
});
byId("save").addEventListener("click", () => {
  download(fileName("json"), JSON.stringify(passport, null, 2), "application/json");
  notice("Файл паспорта подготовлен для скачивания.");
});
byId("open").addEventListener("click", () => byId("file").click());
byId("file").addEventListener("change", async event => {
  const file = event.target.files[0];
  event.target.value = "";
  if (!file) return;
  let imported;
  try {
    imported = readPassport(await file.text());
  } catch {
    notice("Не удалось открыть файл. Выберите JSON, сохранённый в этой программе.", true);
    return;
  }
  if (hasData() && !confirm("Открыть файл и заменить текущий черновик?")) return;
  passport = imported;
  renderPassport();
  storeDraft("Паспорт открыт и сохранён как черновик в этом браузере.");
});
byId("reset").addEventListener("click", () => {
  if (hasData() && !confirm("Начать новый паспорт и очистить текущий черновик?")) return;
  passport = blankPassport();
  renderPassport();
  storeDraft("Открыт новый паспорт.");
  byId("system").focus();
});
byId("csv").addEventListener("click", exportCsv);
byId("print").addEventListener("click", () => startPrint());
byId("scheme-open").addEventListener("click", () => byId("scheme-file").click());
byId("scheme-file").addEventListener("change", async event => {
  const file = event.target.files[0];
  event.target.value = "";
  if (!file || loadingScheme) return;
  const draft = passport;
  loadingScheme = true;
  renderSchemeFile("Загружаю схему…");
  let error = "";
  try {
    const attachment = await loadSchemeAttachment(file);
    if (passport === draft) {
      passport.schemeAttachment = attachment;
      storeDraft();
    }
  } catch (failure) {
    error = failure.message || "Не удалось открыть схему.";
  } finally {
    loadingScheme = false;
    const currentError = passport === draft ? error : "";
    renderSchemeFile(currentError, Boolean(currentError));
  }
});
byId("scheme-remove").addEventListener("click", () => {
  passport.schemeAttachment = null;
  renderSchemeFile();
  storeDraft();
});
for (const target of [byId("demo-mode"), byId("batch-demo-mode")]) {
  for (const [mode, config] of Object.entries(demoModes)) addElement(target, "option", config.label).value = mode;
  target.value = "full";
}
for (const target of [byId("demo-order"), byId("batch-demo-order")]) {
  for (const [order, label] of Object.entries(demoOrders)) addElement(target, "option", label).value = order;
}
function refreshDemo() {
  const enabled = demoEnabled();
  for (const field of ["demo-mode", "demo-order-field", "demo-refresh", "demo-label"]) byId(field).hidden = !enabled;
  if (enabled) setExtraRowFields(true);
  refreshDemoRows();
  refreshSummary();
  byId("export-word").textContent = enabled ? "Скачать демо Word" : "Скачать паспорт Word";
  byId("word-quick").textContent = enabled ? "Скачать демо Word" : "Скачать Word";
}
function refreshDemoDraws() {
  demoDraws = new WeakMap();
  refreshDemo();
}
byId("demo-toggle").addEventListener("change", refreshDemo);
byId("demo-mode").addEventListener("change", refreshDemoDraws);
byId("demo-order").addEventListener("change", refreshDemo);
byId("demo-refresh").addEventListener("click", refreshDemoDraws);
byId("batch-demo").addEventListener("change", event => {
  for (const field of ["batch-demo-mode", "batch-demo-order-field"]) byId(field).hidden = !event.target.checked;
});

renderPassport();
notice(loadedNotice || "Черновик хранится в браузере. Для переноса используйте файл паспорта.", Boolean(loadedNotice));

const themeKey = "pto-ventilation-theme";
function applyTheme(dark) {
  document.documentElement.dataset.theme = dark ? "dark" : "light";
  byId("theme").textContent = dark ? "Светлая тема" : "Тёмная тема";
  byId("theme").setAttribute("aria-pressed", String(dark));
}
let theme = null;
try { theme = localStorage.getItem(themeKey); } catch {}
applyTheme(theme ? theme === "dark" : matchMedia("(prefers-color-scheme: dark)").matches);
byId("theme").addEventListener("click", () => {
  const dark = document.documentElement.dataset.theme !== "dark";
  applyTheme(dark);
  try { localStorage.setItem(themeKey, dark ? "dark" : "light"); } catch {}
});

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
