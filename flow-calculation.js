"use strict";

const {
  dash, demoTitle, demoModes, demoOrders, types, statusLabels,
  isFilled, readFlow, formatDecimal, calculate, canSimulateRow, createDemoAssignments,
  flow, limits, difference, summarize, issueStatus, deriveDesign
} = (() => {
  const scale = 1000000n;
  const tolerance = 8n;
  const dash = "—";
  const demoTitle = "ДЕМО. Синтетические расходы для проверки работы программы.";
  const demoModes = {
    light: { label: "Малый разброс · ±2%", min: -200, max: 200 },
    medium: { label: "Умеренный · ±5%", min: -500, max: 500 },
    full: { label: "Полный диапазон · ±8%", min: -800, max: 800 },
    edge: { label: "У границы · от 6% до 8%", min: 600, max: 800 }
  };
  const demoOrders = { random: "Случайный", descending: "По убыванию", ascending: "По возрастанию" };

  const types = { supply: "Приток", exhaust: "Вытяжка" };
  const statusLabels = {
    empty: dash,
    good: "В допуске",
    bad: "Вне допуска",
    missing: "Введите расход",
    noActual: "Без факта",
    invalid: "Ошибка ввода",
    zero: "Проект = 0"
  };

  function isFilled(row) {
    return Boolean(row.section.trim() || row.room.trim() || row.design.trim() || row.actual.trim());
  }

  function readFlow(text) {
    const input = text.trim();
    if (!input) return { state: "missing", value: null };
    if (!/^(?:\d+|\d{1,3}(?:[ \u00a0\u202f]\d{3})+)(?:[,.]\d{1,6})?$/.test(input)) {
      return { state: "invalid", value: null };
    }
    const [whole, fraction = ""] = input.replace(/[ \u00a0\u202f]/g, "").split(/[,.]/);
    return { state: "valid", value: BigInt(whole) * scale + BigInt(fraction.padEnd(6, "0")) };
  }

  function abs(value) {
    return value < 0n ? -value : value;
  }

  function formatDecimal(value, places, { digits = 0, signed = false, grouped = true } = {}) {
    const sign = value < 0n ? "−" : value > 0n && signed ? "+" : "";
    const number = abs(value).toString().padStart(places + 1, "0");
    const whole = places ? number.slice(0, -places) : number;
    const fraction = places ? number.slice(-places).replace(/0+$/, "").padEnd(digits, "0") : "";
    const integer = grouped ? whole.replace(/\B(?=(\d{3})+(?!\d))/g, "\u202f") : whole;
    return sign + integer + (fraction ? "," + fraction : "");
  }

  function compare(design, actual) {
    if (design === null || actual === null || design === 0n) return null;
    const difference = actual - design;
    const inTolerance = abs(difference) * 100n <= design * tolerance;
    // Use whole millionths of m³/h so exact boundary values pass in both directions.
    const numerator = abs(difference) * 10000n;
    const rounded = (numerator * 2n + design) / (design * 2n);
    const signed = difference < 0n ? -rounded : rounded;
    const displayed = formatDecimal(signed, 2, { digits: 2, signed: true }) + "%";
    const roundedToBoundary = !inTolerance && rounded === tolerance * 100n;
    const relation = roundedToBoundary ? (difference < 0n ? "< " : "> ") : "";
    return {
      inTolerance,
      display: relation + displayed,
      csv: relation + formatDecimal(signed, 2, { digits: 2, grouped: false }).replace("−", "-")
    };
  }

  function calculate(row, demo = null) {
    const design = readFlow(row.design);
    let actual = readFlow(row.actual);
    let comparison = null;
    if (demo === null) {
      comparison = compare(design.value, actual.value);
    } else if (design.value > 0n) {
      const change = design.value * BigInt(demo);
      const basis = design.value * 10000n;
      actual = { state: "valid", value: design.value + change / 10000n };
      // Compare the simulated flows before rounding them for display.
      comparison = compare(basis, basis + change);
    } else {
      actual = readFlow("");
    }
    let status = "empty";
    if (comparison) status = comparison.inTolerance ? "good" : "bad";
    else if (isFilled(row)) {
      if (design.state === "invalid" || actual.state === "invalid") status = "invalid";
      else if (design.value === 0n) status = "zero";
      else if (design.value !== null) status = "noActual";
      else status = "missing";
    }
    return { row, design, actual, comparison, status };
  }

  function drawDemo(mode) {
    const { min, max } = demoModes[mode];
    const variation = min + Math.floor(Math.random() * (max - min + 1));
    return mode === "edge" && Math.random() < .5 ? -variation : variation;
  }

  function canSimulateRow(row) {
    return readFlow(row.design).value > 0n;
  }

  function createDemoAssignments(measurements, mode, order, draws = new WeakMap()) {
    const eligible = measurements.filter(canSimulateRow);
    const offsets = eligible.map(row => {
      if (!draws.has(row)) draws.set(row, drawDemo(mode));
      return draws.get(row);
    });
    if (order === "descending") offsets.sort((left, right) => right - left);
    if (order === "ascending") offsets.sort((left, right) => left - right);
    return new WeakMap(eligible.map((row, index) => [row, offsets[index]]));
  }

  function flow(value, options) {
    return value === null ? dash : formatDecimal(value, 6, options);
  }

  function limits(design) {
    if (design === null || design === 0n) return dash;
    const lower = formatDecimal(design * (100n - tolerance), 8);
    const upper = formatDecimal(design * (100n + tolerance), 8);
    return lower + " – " + upper;
  }

  function difference(result) {
    return result.design.value === null || result.actual.value === null ? null : result.actual.value - result.design.value;
  }

  function summarize(results) {
    const totals = {};
    for (const type of Object.keys(types)) {
      const group = results.filter(result => result.row.type === type);
      const sum = field => group.length && group.every(result => result[field].value !== null)
        ? group.reduce((total, result) => total + result[field].value, 0n)
        : null;
      const design = sum("design");
      const actual = sum("actual");
      totals[type] = { design, actual, comparison: compare(design, actual) };
    }
    return totals;
  }

  function issueStatus(results) {
    const actual = results.filter(result => result.actual.value !== null).length;
    if (!actual) return "Проектный черновик. Фактические расходы не внесены.";
    if (actual < results.length) return "Черновик. Фактические расходы внесены частично.";
    if (results.some(result => !result.comparison)) return "Черновик. Есть строки без расчёта отклонения.";
    return "";
  }

  function deriveDesign(input, method) {
    const required = (key, label) => {
      const { value } = readFlow(input[key] ?? "");
      if (value === null || value <= 0n) throw new Error("Укажите положительное значение. Поле «" + label + "».");
      return value;
    };
    if (method === "people") {
      const people = required("people", "Число людей");
      if (people % scale) throw new Error("Число людей должно быть целым.");
      const norm = required("norm", "Норма на человека");
      return (people * norm + scale / 2n) / scale;
    }

    const rate = required("rate", "Кратность");
    if (input.volume?.trim()) {
      const volume = required("volume", "Объём");
      return (volume * rate + scale / 2n) / scale;
    }
    const area = required("area", "Площадь");
    const height = required("height", "Высота");
    const divisor = scale * scale;
    return (area * height * rate + divisor / 2n) / divisor;
  }

  return {
    dash, demoTitle, demoModes, demoOrders, types, statusLabels,
    isFilled, readFlow, formatDecimal, calculate, canSimulateRow, createDemoAssignments,
    flow, limits, difference, summarize, issueStatus, deriveDesign
  };
})();
