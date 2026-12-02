"use strict";

const { startPrint, appendSchemeToPrint } = (() => {
  let printQueue = null;
  let printPrepared = false;
  let preparingPrint = false;

  function currentPrintItem() {
    return {
      ...layoutForPrint(),
      draft: passport,
      simulation: demoEnabled() ? demoOffset : null
    };
  }

  async function startPrint(queue = null, status = notice) {
    if (preparingPrint) return;
    preparingPrint = true;
    printPrepared = false;
    printQueue = queue ?? [currentPrintItem()];
    try {
      if (printQueue.some(item => item.template || item.draft.schemeAttachment)) {
        const report = byId("report");
        report.replaceChildren();
        for (const [index, item] of printQueue.entries()) {
          if (item.template) {
            if (printQueue.length > 1) status("Подготовка печати: " + (index + 1) + " из " + printQueue.length + "…");
            await renderWordPrint(report, item);
          } else {
            renderReport(report, item);
          }
        }
        for (const image of report.querySelectorAll(".print-scheme-page img")) {
          if (!image.complete) {
            await new Promise(resolve => {
              image.addEventListener("load", resolve, { once: true });
              image.addEventListener("error", resolve, { once: true });
            });
          }
          if (!image.naturalWidth) throw new Error("Не удалось открыть изображение аксонометрии.");
        }
        printPrepared = true;
      }
      window.print();
    } catch (error) {
      printQueue = null;
      printPrepared = false;
      status("Не удалось подготовить печать. " + error.message, true);
    } finally {
      preparingPrint = false;
    }
  }

  function renderPrintQueue() {
    if (printPrepared) return;
    const report = byId("report");
    report.replaceChildren();
    const queue = printQueue ?? [currentPrintItem()];
    for (const item of queue) renderReport(report, item);
  }

  function renderReport(container, { draft, layout, simulation }) {
    const report = addElement(container, "article", "");
    report.className = "print-document print-form";
    report.dataset.layout = layout;
    const title = {
      "3": "Паспорт приточной системы",
      "4": "Паспорт вытяжной системы",
      "5": "Паспорт приточно-вытяжной системы"
    };
    addElement(report, "h1", title[layout] ?? "Паспорт системы вентиляции");
    const results = draft.rows.filter(isFilled).map(row => calculate(row, simulation?.(row) ?? null));
    const draftStatus = simulation ? demoTitle : issueStatus(results);
    if (draftStatus) addElement(report, "p", draftStatus);
    const standard = layout === "1";
    if (standard) addElement(report, "h2", "А. Общие данные");
    const meta = addElement(report, "div", "");
    if (layout !== "1") meta.className = "print-meta-compact";
    for (const [label, value] of metadata(draft)) {
      addElement(meta, "p", label + " — " + (value.trim() || dash));
    }

    addElement(report, "h2", standard ? "Б. Характеристики оборудования" : "Оборудование системы");
    const equipment = draft.equipment.filter(item => Object.values(item).some(value => value.trim()));
    if (equipment.length) {
      const table = addElement(report, "table", "");
      const header = table.createTHead().insertRow();
      for (const [title] of Object.values(equipmentFields)) addElement(header, "th", title);
      for (const item of equipment) {
        const row = table.insertRow();
        for (const key of Object.keys(equipmentFields)) addElement(row, "td", item[key] || dash);
      }
    } else {
      addElement(report, "p", "Сведения об оборудовании не внесены.");
    }

    addElement(report, "h2", standard ? "В. Расходы воздуха по помещениям" : "Расход воздуха по помещениям");
    addElement(report, "p", "Рабочий допуск ±8%. Отклонение = (факт − проект) / проект × 100%.");
    if (!simulation && draft.source.trim()) addElement(report, "p", "Источник факта — " + draft.source.trim());

    if (["3", "4", "5"].includes(layout)) {
      for (const [index, type] of (layout === "4" ? ["exhaust", "supply"] : ["supply", "exhaust"]).entries()) {
        const group = results.filter(result => result.row.type === type);
        if (layout === "5" || index === 0 || group.length) {
          addElement(report, "h2", types[type]);
          renderPrintTable(report, group, Boolean(simulation));
        }
      }
    } else {
      renderPrintTable(report, results, Boolean(simulation));
    }

    const totals = addElement(report, "div", "");
    totals.className = "print-totals";
    for (const [type, total] of Object.entries(summarize(results))) {
      const line = types[type] + " — проект " + flow(total.design) + (simulation ? " м³/ч, демо " : " м³/ч, факт ") +
        flow(total.actual) + " м³/ч, отклонение " + (total.comparison?.display ?? dash);
      addElement(totals, "p", line);
    }
    addElement(report, "h2", "Схема системы и замечания");
    addElement(report, "p", "Схема / приложение — " + (draft.scheme.trim() || draft.schemeAttachment?.name || "____________________________"));
    addElement(report, "p", "Примечания — " + (draft.remarks.trim() || dash));
    const signatures = addElement(report, "div", "");
    signatures.className = "signatures";
    for (const [field, label] of Object.entries({
      customer: "Представитель заказчика / наладочной организации",
      designer: "Представитель проектной организации",
      installer: "Представитель монтажной организации"
    })) {
      addElement(signatures, "p", label + " — __________________   " + (draft[field].trim() || "________________________"));
    }
    appendSchemeToPrint(report, draft);
  }

  function appendSchemeToPrint(report, draft) {
    const attachment = draft.schemeAttachment;
    if (!attachment) return;
    for (const [index, page] of attachment.pages.entries()) {
      const section = addElement(report, "section", "");
      section.className = "print-scheme-page";
      addElement(section, "h2", "Аксонометрическая схема");
      const caption = [
        draft.system.trim() ? "Система " + draft.system.trim() : "",
        attachment.name,
        attachment.pages.length > 1 ? "Лист " + (index + 1) + " из " + attachment.pages.length : ""
      ].filter(Boolean).join(" · ");
      addElement(section, "p", caption);
      const image = addElement(section, "img", "");
      image.src = page.data;
      image.alt = caption;
      image.width = page.width;
      image.height = page.height;
    }
  }

  function renderPrintTable(report, results, demo) {
    const table = addElement(report, "table", "");
    const header = table.createTHead().insertRow();
    for (const [index, title] of tableHeaders.entries()) {
      const cell = addElement(header, "th", demo && index === 4 ? "Демо, м³/ч" : title);
      cell.scope = "col";
      if (index === 1) cell.className = "sheet-room";
    }
    const body = table.createTBody();
    for (const result of results) {
      const tr = body.insertRow();
      const values = resultCells(result);
      if (demo && result.actual.value !== null) values[4] = "ДЕМО " + values[4];
      for (const value of values) addElement(tr, "td", value);
    }
    if (!results.length) {
      const cell = addElement(body.insertRow(), "td", "Расходы не внесены.");
      cell.colSpan = tableHeaders.length;
    }
  }

  window.addEventListener("beforeprint", renderPrintQueue);
  window.addEventListener("afterprint", () => {
    printQueue = null;
    printPrepared = false;
  });

  return { startPrint, appendSchemeToPrint };
})();
