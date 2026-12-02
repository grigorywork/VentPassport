"use strict";

function createBatchSchemes({ getBatch, isExporting, refreshActions, renderChecklist }) {
  const panel = byId("batch-scheme-panel");
  const open = byId("batch-scheme-open");
  const input = byId("batch-scheme-file");
  const clear = byId("batch-scheme-clear");
  let visibleBatch;
  let pickerBatch;
  let pendingLoad = null;

  function report(message = "", error = false) {
    feedback("batch-scheme-feedback", message, error);
  }

  function refresh() {
    const batch = getBatch();
    if (visibleBatch !== batch) {
      visibleBatch = batch;
      pendingLoad?.abort();
      pendingLoad = null;
      report(batch?.length ? "Схемы не прикреплены." : "");
    }

    const available = Boolean(batch?.length);
    const loading = Boolean(pendingLoad);
    const exporting = isExporting();
    const attached = available && batch.some(item => item.draft.schemeAttachment);
    panel.hidden = !available;
    panel.setAttribute("aria-busy", String(loading));
    open.disabled = !available || loading || exporting;
    input.disabled = open.disabled;
    clear.hidden = !attached;
    clear.disabled = !attached || loading || exporting;
    refreshActions();
  }

  function matchingKey(value) {
    return value.normalize("NFC").toLowerCase().replace(/\s+/gu, "");
  }

  function indexSystems(items, getName) {
    const index = new Map();
    for (const item of items) {
      const key = matchingKey(getName(item));
      if (!key) continue;
      if (!index.has(key)) index.set(key, []);
      index.get(key).push(item);
    }
    return index;
  }

  function matchFiles(items, files, issues) {
    const codes = indexSystems(items, item => item.code);
    const designations = indexSystems(items, item => item.draft.system);
    const bySystem = new Map();

    for (const file of files) {
      const key = matchingKey(file.name.replace(/\.[^.]+$/, ""));
      const candidates = codes.get(key) ?? designations.get(key) ?? [];
      if (candidates.length === 0) {
        issues.push("«" + file.name + "». Система с таким кодом или обозначением не найдена.");
        continue;
      }
      if (candidates.length > 1) {
        issues.push("«" + file.name + "». Имя подходит нескольким системам. Укажите уникальный код системы.");
        continue;
      }

      const item = candidates[0];
      if (!bySystem.has(item)) bySystem.set(item, []);
      bySystem.get(item).push(file);
    }

    const tasks = [];
    for (const [item, matches] of bySystem) {
      if (matches.length > 1) {
        issues.push("Для системы «" + item.code + "» выбрано несколько файлов. Выберите один файл.");
      } else {
        tasks.push({ item, file: matches[0] });
      }
    }
    return tasks;
  }

  async function attachFiles(files, sourceBatch) {
    const load = new AbortController();
    const loader = createSchemeLoader(load.signal);
    pendingLoad = load;
    refresh();
    const isCurrent = () => pendingLoad === load && getBatch() === sourceBatch;

    try {
      const issues = [];
      const tasks = matchFiles(sourceBatch, files, issues);
      const loaded = [];
      for (const [index, { item, file }] of tasks.entries()) {
        if (!isCurrent()) return;
        report("Загружаю схемы: " + (index + 1) + " из " + tasks.length + "…");
        try {
          const attachment = await loader.load(file);
          loaded.push({ item, attachment });
        } catch (error) {
          const reason = error instanceof Error ? error.message : "Не удалось открыть файл.";
          issues.push("«" + file.name + "». " + reason);
        }
      }
      if (!isCurrent()) return;

      let replaced = 0;
      for (const { item, attachment } of loaded) {
        if (item.draft.schemeAttachment) replaced += 1;
        item.draft.schemeAttachment = attachment;
      }
      const attached = sourceBatch.filter(item => item.draft.schemeAttachment).length;
      const lines = [
        "Добавлено схем: " + (loaded.length - replaced) + ". Заменено: " + replaced + ".",
        "Схемы прикреплены к " + attached + " из " + sourceBatch.length + " систем.",
        ...issues.slice(0, 10)
      ];
      if (issues.length > 10) lines.push("Других сообщений: " + (issues.length - 10) + ".");
      report(lines.join("\n"), issues.length > 0);
      if (loaded.length) renderChecklist();
    } finally {
      loader.close();
      if (pendingLoad === load) pendingLoad = null;
      refresh();
    }
  }

  open.addEventListener("click", () => {
    if (open.disabled) return;
    pickerBatch = getBatch();
    input.click();
  });
  input.addEventListener("cancel", () => {
    pickerBatch = undefined;
  });
  input.addEventListener("change", async () => {
    const files = Array.from(input.files);
    const batch = getBatch();
    const sourceBatch = pickerBatch ?? batch;
    pickerBatch = undefined;
    input.value = "";
    refresh();
    if (!files.length || !sourceBatch?.length || sourceBatch !== batch || pendingLoad) return;
    await attachFiles(files, sourceBatch);
  });
  clear.addEventListener("click", () => {
    if (clear.disabled) return;
    for (const item of getBatch()) item.draft.schemeAttachment = null;
    report("Схемы сняты со всех систем.");
    renderChecklist();
  });

  return refresh;
}
