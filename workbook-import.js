(() => {
  "use strict";

  function createWorkbookParser({
    Workbook, Zip, sheets, quickSheet, layoutIds, fields, rowFields, equipmentFields, types,
    blankPassport, readFields, readFlow, deriveDesign, formatDecimal, defaultFlowType,
  }) {
    const validLayouts = new Set(layoutIds);
    const validLayoutNumbers = Array.from(validLayouts).join(", ");
    const measurementFields = Object.keys(rowFields);
    const equipmentFieldNames = Object.keys(equipmentFields);
    const identifierFields = new Set(["code", "system", "room", "section"]);
    const quickMeasurementFields = Object.keys(sheets.measurements.headers).filter(field => field !== "code");
    const quickDetailFields = Object.keys(sheets.systems.headers).filter(field => field !== "code" && field !== "system");

    function cellText(cell, rowNumber, sheetName, preserveLeadingZeros) {
      let value = cell?.value;
      if (value && typeof value === "object" && !(value instanceof Date)) {
        const hasFormula = "formula" in value || "sharedFormula" in value;
        if (value.error || (hasFormula && value.result == null)) {
          throw new Error(sheetName + ", строка " + rowNumber + ": ячейка " + cell.address + " содержит ошибку или формулу без сохранённого результата.");
        }
        value = Array.isArray(value.richText) ? value.richText.map(part => part.text).join("") : value.result ?? value.text;
        if (value?.error) throw new Error(sheetName + ", строка " + rowNumber + ": ошибка в ячейке " + cell.address + ".");
      }
      if (preserveLeadingZeros && Number.isSafeInteger(value)) {
        const format = cell.numFmt ?? "";
        if (/^0+$/.test(format)) {
          const padded = String(Math.abs(value)).padStart(format.length, "0");
          return value < 0 ? "-" + padded : padded;
        }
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
        field, label, index: header.get(label.toLowerCase()), preserveLeadingZeros: identifierFields.has(field),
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
          const entries = columns.map(({ field, index, preserveLeadingZeros }) => [
            field, index ? cellText(row.findCell(index), number, schema.name, preserveLeadingZeros) : "",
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
      return !layout || validLayouts.has(layout);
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
        system.draft.rows.push({ ...readFields(record, measurementFields), type, design });
      } catch (error) {
        errors.push(source + error.message);
      }
    }

    function readFullWorkbook(workbook, errors) {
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
        system.draft.equipment.push(readFields(record, equipmentFieldNames));
      }

      return Array.from(systems.values());
    }

    function readQuickWorkbook(workbook, errors, defaultObject) {
      const schema = quickSheet;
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
          for (const field of quickDetailFields) {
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

        if (quickMeasurementFields.some(field => record[field])) {
          importWorkbookMeasurement(system, record, source, errors, defaultFlowType(system.draft.system));
        }
      }
      if (!systems.size && !errors.length) errors.push("Добавьте хотя бы одну систему на лист «" + schema.name + "».");
      for (const { draft } of systems.values()) {
        if (!draft.object) draft.object = defaultObject;
      }
      return Array.from(systems.values());
    }

    async function loadWorkbook(file) {
      const data = await file.arrayBuffer();
      try {
        return await new Workbook().xlsx.load(data);
      } catch (error) {
        // ExcelJS can fail to resolve the worksheet notes written by other editors.
        if (!(error instanceof TypeError) || !/\bcomments\b/.test(error.message)) throw error;
        const copy = new Zip(data);
        let changed = false;
        for (const entry of copy.file(/^xl\/worksheets\/_rels\/sheet\d+\.xml\.rels$/)) {
          const xml = new DOMParser().parseFromString(entry.asText(), "application/xml");
          const notes = Array.from(xml.getElementsByTagNameNS("*", "Relationship"))
            .filter(relation => relation.getAttribute("Type")?.endsWith("/comments"));
          if (!notes.length) continue;
          notes.forEach(note => note.remove());
          copy.file(entry.name, new XMLSerializer().serializeToString(xml));
          changed = true;
        }
        if (!changed) throw error;
        return new Workbook().xlsx.load(copy.generate({ type: "uint8array", compression: "DEFLATE" }));
      }
    }

    async function parseWorkbook(file, defaultObject = "") {
      if (!/\.xlsx$/i.test(file.name)) throw new Error("Выберите книгу Excel .xlsx.");
      let workbook;
      try {
        workbook = await loadWorkbook(file);
      } catch {
        throw new Error("Книга Excel не читается. Сохраните её в формате .xlsx и повторите загрузку.");
      }
      const errors = [];
      const systems = workbook.getWorksheet(quickSheet.name)
        ? readQuickWorkbook(workbook, errors, defaultObject)
        : readFullWorkbook(workbook, errors);
      if (errors.length) {
        const shown = errors.slice(0, 12);
        const remaining = errors.length - shown.length;
        throw new Error(shown.join("\n") + (remaining ? "\nОсталось исправить ещё строк: " + remaining + "." : ""));
      }
      return systems;
    }

    return parseWorkbook;
  }

  globalThis.createWorkbookParser = createWorkbookParser;
})();
