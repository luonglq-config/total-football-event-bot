const fs = require("fs");
const path = require("path");

function normalizeText(value) {
  return String(value ?? "")
    .trim()
    .toLowerCase()
    .replace(/[\s_-]+/g, "");
}

function isBlank(value) {
  return (
    value === null ||
    value === undefined ||
    (typeof value === "string" && value.trim() === "")
  );
}

function getCellValue(cell) {
  const value = cell.value;

  if (
    value &&
    typeof value === "object" &&
    Object.prototype.hasOwnProperty.call(value, "result")
  ) {
    return value.result;
  }

  if (value && typeof value === "object" && value.richText) {
    return value.richText.map((item) => item.text).join("");
  }

  return value;
}

function cloneStyle(style) {
  return JSON.parse(JSON.stringify(style || {}));
}

function loadRule(projectRoot, templateId) {
  const safeTemplateId = String(templateId).replace(/[^a-z0-9_]/g, "");
  const rulePath = path.join(
    projectRoot,
    "rules",
    `${safeTemplateId}.logic.json`,
  );

  if (!fs.existsSync(rulePath)) {
    throw new Error(`Không tìm thấy rule: ${rulePath}`);
  }

  const rule = JSON.parse(fs.readFileSync(rulePath, "utf8"));

  if (rule.ruleId !== safeTemplateId) {
    throw new Error(
      `Rule ID không khớp: cần ${safeTemplateId}, nhận ${rule.ruleId}`,
    );
  }

  return rule;
}

function buildAliasLookup(rule) {
  const lookup = new Map();

  for (const [fieldName, aliases] of Object.entries(
    rule.source.headerAliases,
  )) {
    for (const alias of aliases) {
      lookup.set(normalizeText(alias), fieldName);
    }
  }

  return lookup;
}

function detectHeaderMap(row, aliasLookup) {
  const map = {};

  row.eachCell({ includeEmpty: false }, (cell, columnNumber) => {
    const fieldName = aliasLookup.get(normalizeText(getCellValue(cell)));
    if (fieldName) map[fieldName] = columnNumber;
  });

  const looksLikeHeader =
    map.startDate &&
    map.endDate &&
    map.giftName &&
    map.purchaseLimit &&
    Object.keys(map).length >= 5;

  return looksLikeHeader ? map : null;
}

function findSourceWorksheet(workbook, rule) {
  for (const sheetName of rule.source.sheet.preferredNames || []) {
    const worksheet = workbook.getWorksheet(sheetName);
    if (worksheet) return worksheet;
  }

  if (rule.source.sheet.fallback === "firstWorksheet") {
    return workbook.worksheets[0];
  }

  return null;
}

function collectMissingRequiredSources(records, rule) {
  const missingBySource = new Map();

  for (const definition of Object.values(rule.transform)) {
    if (definition.operation !== "copy" || !definition.required) continue;

    for (const record of records) {
      if (!isBlank(record.values[definition.source])) continue;

      if (!missingBySource.has(definition.source)) {
        missingBySource.set(definition.source, []);
      }
      missingBySource.get(definition.source).push(record.sourceRow);
    }
  }

  if (!missingBySource.size) return;

  const details = [...missingBySource.entries()]
    .map(([field, rows]) => `${field}: dòng ${rows.join(", ")}`)
    .join("; ");

  throw new Error(`File 数值 thiếu dữ liệu bắt buộc — ${details}.`);
}

async function parseSourceWorkbook(inputBuffer, rule) {
  const ExcelJS = require("exceljs");
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(inputBuffer);

  const worksheet = findSourceWorksheet(workbook, rule);
  if (!worksheet) {
    throw new Error("Không tìm thấy sheet 数值 phù hợp.");
  }

  const aliasLookup = buildAliasLookup(rule);
  const requiredForDataRow = rule.source.rowDetection.requiredNonBlank;
  const records = [];
  let currentHeaderMap = null;

  for (let rowNumber = 1; rowNumber <= worksheet.rowCount; rowNumber++) {
    const row = worksheet.getRow(rowNumber);
    const detectedHeader = detectHeaderMap(row, aliasLookup);

    if (detectedHeader) {
      currentHeaderMap = detectedHeader;
      continue;
    }

    if (!currentHeaderMap) continue;

    const values = {};
    for (const [fieldName, columnNumber] of Object.entries(currentHeaderMap)) {
      values[fieldName] = getCellValue(row.getCell(columnNumber));
    }

    const isDataRow = requiredForDataRow.every(
      (fieldName) => !isBlank(values[fieldName]),
    );

    if (!isDataRow) continue;

    records.push({ sourceRow: rowNumber, values });
  }

  if (!records.length) {
    throw new Error(
      "Không tìm thấy dòng gift. Kiểm tra các header 开始时间, 结束时间, 名称 và 限购次数.",
    );
  }

  collectMissingRequiredSources(records, rule);
  return { worksheetName: worksheet.name, records };
}

function toNumber(value, label, sourceRow, integer = false) {
  const number = Number(value);
  if (!Number.isFinite(number)) {
    throw new Error(`Dòng ${sourceRow}: ${label} phải là số.`);
  }
  if (integer && !Number.isInteger(number)) {
    throw new Error(`Dòng ${sourceRow}: ${label} phải là số nguyên.`);
  }
  return number;
}

function parseDateParts(value, label, sourceRow) {
  if (value instanceof Date && !Number.isNaN(value.getTime())) {
    return {
      year: value.getUTCFullYear(),
      month: value.getUTCMonth() + 1,
      day: value.getUTCDate(),
    };
  }

  if (typeof value === "number" && Number.isFinite(value)) {
    const utcMillis = Date.UTC(1899, 11, 30) + Math.floor(value) * 86400000;
    const date = new Date(utcMillis);
    return {
      year: date.getUTCFullYear(),
      month: date.getUTCMonth() + 1,
      day: date.getUTCDate(),
    };
  }

  const text = String(value ?? "").trim();
  let match = text.match(/^(\d{4})[-/]([01]?\d)[-/]([0-3]?\d)/);

  if (match) {
    return {
      year: Number(match[1]),
      month: Number(match[2]),
      day: Number(match[3]),
    };
  }

  match = text.match(/^([01]?\d)\/([0-3]?\d)\/(\d{2}|\d{4})/);
  if (match) {
    let year = Number(match[3]);
    if (year < 100) year += 2000;
    return {
      year,
      month: Number(match[1]),
      day: Number(match[2]),
    };
  }

  throw new Error(`Dòng ${sourceRow}: không đọc được ${label}: ${text}`);
}

function addDays(parts, offsetDays) {
  const date = new Date(
    Date.UTC(parts.year, parts.month - 1, parts.day + offsetDays),
  );
  return {
    year: date.getUTCFullYear(),
    month: date.getUTCMonth() + 1,
    day: date.getUTCDate(),
  };
}

function formatDateTime(parts, time) {
  const year = String(parts.year).padStart(4, "0");
  const month = String(parts.month).padStart(2, "0");
  const day = String(parts.day).padStart(2, "0");
  return `${year}-${month}-${day} ${time}`;
}

function coerceCopiedValue(value, definition, fieldName, sourceRow) {
  if (isBlank(value)) {
    if (Object.prototype.hasOwnProperty.call(definition, "default")) {
      return definition.default;
    }
    if (definition.required) {
      throw new Error(`Dòng ${sourceRow}: thiếu ${definition.source}.`);
    }
    return null;
  }

  if (definition.type === "integer") {
    return toNumber(value, fieldName, sourceRow, true);
  }
  if (definition.type === "number") {
    return toNumber(value, fieldName, sourceRow, false);
  }
  if (definition.type === "string") {
    return String(value).trim();
  }
  if (definition.type === "jsonString") {
    const text = String(value).trim();
    try {
      JSON.parse(text);
    } catch {
      throw new Error(`Dòng ${sourceRow}: ${fieldName} không phải JSON hợp lệ.`);
    }
    return text;
  }

  return value;
}

function evaluateDefinition(
  definition,
  fieldName,
  record,
  output,
  runtimeInputs,
  outputIndex,
) {
  const sourceRow = record.sourceRow;
  const source = record.values;

  switch (definition.operation) {
    case "sequence": {
      const startValue = toNumber(
        runtimeInputs[definition.startFromRuntimeInput],
        definition.startFromRuntimeInput,
        sourceRow,
        true,
      );
      return startValue + outputIndex * definition.increment;
    }

    case "copy":
      return coerceCopiedValue(
        source[definition.source],
        definition,
        fieldName,
        sourceRow,
      );

    case "constant":
      return definition.value;

    case "reference":
      return output[definition.field];

    case "map": {
      const normalized = String(source[definition.source] ?? "")
        .trim()
        .replace(/\s+/g, "");
      if (Object.prototype.hasOwnProperty.call(definition.values, normalized)) {
        return definition.values[normalized];
      }
      throw new Error(
        `Dòng ${sourceRow}: giá trị ${definition.source} chưa hỗ trợ: ${normalized}`,
      );
    }

    case "conditional": {
      const conditionValue = source[definition.condition.source];
      const conditionResult =
        definition.condition.operator === "isBlank" && isBlank(conditionValue);
      const selected = conditionResult
        ? definition.whenTrue
        : definition.whenFalse;

      if (selected && typeof selected === "object" && selected.operation) {
        return evaluateDefinition(
          selected,
          fieldName,
          record,
          output,
          runtimeInputs,
          outputIndex,
        );
      }
      return selected;
    }

    case "dateTime": {
      const initialParts = parseDateParts(
        source[definition.sourceDate],
        definition.sourceDate,
        sourceRow,
      );
      const finalParts = addDays(
        initialParts,
        definition.dateOffsetDays || 0,
      );
      return formatDateTime(finalParts, definition.time);
    }

    default:
      throw new Error(
        `Rule operation chưa được hỗ trợ: ${definition.operation}`,
      );
  }
}

function transformRecords(records, rule, runtimeInputs) {
  const transformed = records.map((record, outputIndex) => {
    const output = {};

    for (const fieldName of rule.output.columns) {
      const definition = rule.transform[fieldName];
      if (!definition) throw new Error(`Rule thiếu transform: ${fieldName}`);

      output[fieldName] = evaluateDefinition(
        definition,
        fieldName,
        record,
        output,
        runtimeInputs,
        outputIndex,
      );
    }

    return { sourceRow: record.sourceRow, values: output };
  });

  const ids = transformed.map((record) => record.values.id);
  const itemIds = transformed.map((record) => record.values.item_id);

  if (new Set(ids).size !== ids.length) {
    throw new Error("Output có id bị trùng.");
  }
  if (new Set(itemIds).size !== itemIds.length) {
    throw new Error("File 数值 có item_id bị trùng.");
  }

  for (const record of transformed) {
    const values = record.values;
    if (values.price < 0) {
      throw new Error(`Dòng ${record.sourceRow}: price không được âm.`);
    }
    if (values.start_time > values.end_time) {
      throw new Error(
        `Dòng ${record.sourceRow}: start_time phải trước end_time.`,
      );
    }
  }

  return transformed;
}

async function createOutputWorkbook(projectRoot, rule, transformed) {
  const ExcelJS = require("exceljs");
  const templatePath = path.join(projectRoot, rule.output.templatePath);
  if (!fs.existsSync(templatePath)) {
    throw new Error(`Không tìm thấy template: ${templatePath}`);
  }

  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.readFile(templatePath);

  const worksheet = workbook.getWorksheet(rule.output.sheetName);
  if (!worksheet) {
    throw new Error(`Template thiếu sheet ${rule.output.sheetName}.`);
  }

  const columnCount = rule.output.columns.length;
  const dataStartRow = rule.output.dataStartRow;
  const sampleStyles = [];
  for (let column = 1; column <= columnCount; column++) {
    sampleStyles.push(cloneStyle(worksheet.getCell(dataStartRow, column).style));
  }
  const sampleHeight = worksheet.getRow(dataStartRow).height;

  const clearThrough = Math.max(
    worksheet.rowCount,
    dataStartRow + transformed.length - 1,
  );
  for (let row = dataStartRow; row <= clearThrough; row++) {
    for (let column = 1; column <= columnCount; column++) {
      worksheet.getCell(row, column).value = null;
    }
  }

  transformed.forEach((record, index) => {
    const rowNumber = dataStartRow + index;
    const row = worksheet.getRow(rowNumber);
    if (sampleHeight) row.height = sampleHeight;

    rule.output.columns.forEach((fieldName, columnIndex) => {
      const cell = row.getCell(columnIndex + 1);
      cell.value = record.values[fieldName];
      cell.style = cloneStyle(sampleStyles[columnIndex]);
    });
  });

  return workbook.xlsx.writeBuffer();
}

function buildOutputFileName(rule, transformed) {
  const firstId = transformed[0].values.id;
  const lastId = transformed[transformed.length - 1].values.id;
  return rule.output.fileNamePattern
    .replace("{firstId}", String(firstId))
    .replace("{lastId}", String(lastId));
}

module.exports = {
  buildOutputFileName,
  createOutputWorkbook,
  loadRule,
  parseSourceWorkbook,
  transformRecords,
};
