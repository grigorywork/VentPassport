"use strict";

(() => {
  const workbookType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
  const parseWorkbook = createWorkbookParser({
    Workbook: ExcelJS.Workbook, Zip: PizZip, sheets: assets.sheets, quickSheet: assets.quickSheet,
    layoutIds: assets.layouts.map(layout => layout.id), fields, rowFields, equipmentFields, types,
    blankPassport, readFields, readFlow, deriveDesign, formatDecimal, defaultFlowType,
  });
  let batch = null;
  let workbookRequest = null;

  const batchExport = byId("export-batch");
  const batchReissue = byId("reissue-batch");
  const batchInput = byId("workbook-file");
  const pickWorkbook = byId("pick-workbook");
  const progress = byId("batch-progress");
  const batchList = byId("batch-systems");
  const batchCurrentLayout = byId("batch-current-layout");
  const printSelected = byId("print-batch-selected");
  const printAll = byId("print-batch-all");
  let selectedCodes = new Set();

  function refreshBatchActions() {
    const total = batch?.length ?? 0;
    const updating = Boolean(workbookRequest) || !progress.hidden;
    const busy = updating || byId("batch-scheme-panel").getAttribute("aria-busy") === "true";
    pickWorkbook.disabled = updating;
    printSelected.disabled = !selectedCodes.size || busy;
    printAll.disabled = !total || busy;
    batchExport.disabled = !total || busy;
    batchReissue.disabled = batchExport.disabled;
    batchCurrentLayout.hidden = !total;
    printSelected.textContent = "Печать выбранных (" + selectedCodes.size + ")";
    printAll.textContent = "Печать всех (" + total + ")";
  }

  function refreshBatchLayoutLabel() {
    batchCurrentLayout.textContent = "Для перевыпуска всех: " + currentLayoutLabel();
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
    refreshBatchSchemes();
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
      ...layoutForPrint(item.layout),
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
  byId("layout").addEventListener("change", refreshBatchLayoutLabel);
  byId("batch-open").addEventListener("click", () => byId("batch-dialog").showModal());
  byId("download-workbook").addEventListener("click", () => {
    download("ventilation-quick.xlsx", assetBytes(assets.quickWorkbook), workbookType);
  });
  byId("download-workbook-full").addEventListener("click", () => {
    download("ventilation-batch.xlsx", assetBytes(assets.workbook), workbookType);
  });
  pickWorkbook.addEventListener("click", () => batchInput.click());
  batchInput.addEventListener("change", async event => {
    const file = event.target.files[0];
    event.target.value = "";
    if (!file || !progress.hidden) return;
    const request = {};
    workbookRequest = request;
    refreshBatchSchemes();
    feedback("batch-feedback", "Проверяю книгу…");
    try {
      const imported = await parseWorkbook(file, passport.object.trim());
      if (workbookRequest !== request) return;
      batch = imported;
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
      if (workbookRequest === request) {
        feedback("batch-feedback", error.message + (batch ? "\nОткрытая книга и схемы сохранены." : ""), true);
      }
    } finally {
      if (workbookRequest === request) {
        workbookRequest = null;
        refreshBatchSchemes();
      }
    }
  });

  async function exportBatch(useCurrentLayout) {
    if (!batch || batchExport.disabled) return;
    progress.hidden = false;
    refreshBatchSchemes();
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
      refreshBatchSchemes();
    }
  }

  batchExport.addEventListener("click", () => exportBatch(false));
  batchReissue.addEventListener("click", () => exportBatch(true));

  const refreshBatchSchemes = createBatchSchemes({
    getBatch: () => batch,
    isExporting: () => Boolean(workbookRequest) || !progress.hidden,
    refreshActions: refreshBatchActions,
    renderChecklist: renderBatchChecklist,
  });
  refreshBatchLayoutLabel();
  refreshBatchSchemes();
})();
