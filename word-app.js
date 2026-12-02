"use strict";

const {
  activeTemplate, builtInTemplate, currentLayoutLabel, layoutForPrint,
  cleanFilename, generateWord, renderWordPrint, templateError
} = (() => {
  const docxType = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
  const layoutKey = "pto-ventilation-layout";
  const layoutsById = new Map(assets.layouts.map(layout => [layout.id, layout]));
  const builtInTemplates = new Map();
  let customTemplate = null;
  let layoutRevision = 0;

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

  function currentLayoutLabel() {
    return layoutSelect.selectedOptions[0].textContent;
  }

  function layoutForPrint(id) {
    const selected = id || layoutSelect.value || assets.defaultLayout;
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
    layoutRevision += 1;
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
    const revision = ++layoutRevision;
    try {
      if (!/\.docx$/i.test(file.name)) throw new Error("Выберите файл .docx.");
      const template = { name: file.name, bytes: new Uint8Array(await file.arrayBuffer()) };
      if (layoutRevision !== revision) return;
      const document = openTemplate(template);
      const replacements = wordData(blankPassport());
      const text = document.getFullText();
      if (!Object.keys(replacements).some(tag => text.includes("{" + tag + "}") || text.includes("{#" + tag + "}"))) {
        throw new Error("В документе отсутствуют поля для подстановки. Возьмите за основу один из встроенных макетов.");
      }
      document.render(replacements);
      customTemplate = template;
      let option = layoutSelect.querySelector('[value="custom"]');
      if (!option) {
        option = addElement(layoutSelect, "option", "");
        option.value = "custom";
      }
      option.textContent = "Свой макет · " + file.name;
      layoutSelect.value = "custom";
      layoutSelect.dispatchEvent(new Event("change", { bubbles: true }));
      feedback("word-feedback", "Свой макет загружен на время текущего сеанса.");
    } catch (error) {
      if (layoutRevision === revision) {
        feedback("word-feedback", "Шаблон не открыт. " + templateError(error), true);
      }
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

  return {
    activeTemplate, builtInTemplate, currentLayoutLabel, layoutForPrint,
    cleanFilename, generateWord, renderWordPrint, templateError
  };
})();
