"use strict";

const {
  fields, rowFields, equipmentFields, defaultFlowType, blankRow, blankPassport, readPassport, readFields
} = (() => {
  const fields = ["object", "system", "date", "operator", "address", "zone", "purpose", "location",
    "scheme", "remarks", "source", "customer", "designer", "installer"];
  const rowFields = { section: "Мерное сечение", room: "Помещение или решётка", type: "Поток", design: "Проект, м³/ч", actual: "Факт, м³/ч" };
  const equipmentFields = {
    name: ["Оборудование / обозначение", "Например, вентилятор В1"],
    model: ["Тип / модель", "Например, ВР 80-75 № 4"],
    design: ["По проекту", "Расход, давление, мощность и другие параметры"],
    actual: ["Фактически", "Характеристики и измеренные параметры"],
    note: ["Примечание", "Маркировка, отличия от проекта, ссылки"]
  };

  function defaultFlowType(system) {
    return /^(?:вытяж|(?:в(?:е)?|[vbe])(?:$|[\s._-]|\d))/iu.test(system.trim()) ? "exhaust" : "supply";
  }

  function blankRow(system = "") {
    return { section: "", room: "", type: defaultFlowType(system), design: "", actual: "", automaticType: true };
  }

  function blankPassport() {
    return { format: "pto-ventilation-passport", version: 2,
      ...Object.fromEntries(fields.map(field => [field, ""])), rows: [blankRow()], equipment: [], schemeAttachment: null };
  }

  function readPassport(json) {
    const passport = JSON.parse(json);
    if (passport?.format !== "pto-ventilation-passport" || ![1, 2].includes(passport.version) || !Array.isArray(passport.rows)) {
      throw new Error("Неизвестный формат файла");
    }

    const result = blankPassport();
    for (const field of fields) {
      const value = passport[field] ?? "";
      if (typeof value !== "string") throw new Error("Ошибка в данных системы");
      result[field] = value;
    }
    result.rows = passport.rows.map(row => {
      if (!row || !Object.hasOwn(types, row.type)) {
        throw new Error("Ошибка в строках замеров");
      }
      return { ...readFields(row, Object.keys(rowFields)), automaticType: row.automaticType === true };
    });
    if (passport.equipment !== undefined && !Array.isArray(passport.equipment)) throw new Error("Ошибка в оборудовании");
    result.equipment = (passport.equipment ?? []).map(item => readFields(item, Object.keys(equipmentFields)));
    result.schemeAttachment = readSchemeAttachment(passport.schemeAttachment);
    if (result.rows.length === 0) result.rows.push(blankRow(result.system));
    return result;
  }

  function readSchemeAttachment(attachment) {
    if (attachment == null) return null;
    if (typeof attachment.name !== "string" || !attachment.name.trim() ||
        !Array.isArray(attachment.pages) || !attachment.pages.length) {
      throw new Error("Ошибка в файле аксонометрии");
    }
    const pages = attachment.pages.map(page => {
      if (!page || typeof page.data !== "string" || !/^data:image\/(?:png|jpeg);base64,[A-Za-z0-9+/]+=*$/u.test(page.data) ||
          !Number.isSafeInteger(page.width) || page.width < 1 ||
          !Number.isSafeInteger(page.height) || page.height < 1) {
        throw new Error("Ошибка в изображении аксонометрии");
      }
      return { data: page.data, width: page.width, height: page.height };
    });
    return { name: attachment.name, pages };
  }

  function readFields(record, keys) {
    return Object.fromEntries(keys.map(key => {
      const value = record?.[key] ?? "";
      if (typeof value !== "string") throw new Error("Несовместимый тип данных");
      return [key, value];
    }));
  }

  return { fields, rowFields, equipmentFields, defaultFlowType, blankRow, blankPassport, readPassport, readFields };
})();
