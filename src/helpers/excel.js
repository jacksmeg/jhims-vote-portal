const fs = require("node:fs");
const path = require("node:path");
const ExcelJS = require("exceljs");

function normalizeHeader(value) {
  return String(value || "")
    .trim()
    .toLowerCase()
    .replace(/\s+/g, "_");
}

function getCellText(cell) {
  if (!cell) {
    return "";
  }

  if (typeof cell.text === "string" && cell.text.trim()) {
    return cell.text.trim();
  }

  if (cell.value === null || cell.value === undefined) {
    return "";
  }

  if (typeof cell.value === "object") {
    if ("text" in cell.value && cell.value.text) {
      return String(cell.value.text).trim();
    }

    if ("result" in cell.value && cell.value.result) {
      return String(cell.value.result).trim();
    }
  }

  return String(cell.value).trim();
}

function readWorksheetRows(worksheet) {
  const rows = [];

  worksheet.eachRow({ includeEmpty: false }, (row, rowNumber) => {
    rows.push({ row, rowNumber });
  });

  return rows;
}

async function parseVoterWorkbook(filePath, options = {}) {
  const workbook = new ExcelJS.Workbook();
  const extension = path.extname(filePath).toLowerCase();

  if (extension === ".csv") {
    await workbook.csv.readFile(filePath);
  } else {
    await workbook.xlsx.readFile(filePath);
  }

  const worksheet = workbook.getWorksheet("Voters") || workbook.worksheets[0];

  if (!worksheet) {
    throw new Error("The uploaded workbook does not contain any sheets.");
  }

  const worksheetRows = readWorksheetRows(worksheet);

  if (worksheetRows.length === 0) {
    throw new Error("The uploaded workbook is empty.");
  }

  const headerRow = worksheetRows[0].row;
  const headers = [];

  headerRow.eachCell({ includeEmpty: true }, (cell, columnNumber) => {
    headers[columnNumber - 1] = normalizeHeader(getCellText(cell));
  });

  const requiredHeaders = options.loginMethod === "username_staff_id"
    ? ["staff_id", "first_name", "full_name"]
    : ["staff_id", "phone_number"];
  const missingHeaders = requiredHeaders.filter((header) => !headers.includes(header));

  if (missingHeaders.length > 0) {
    throw new Error(
      `The upload is missing required columns: ${missingHeaders.join(", ")}.`,
    );
  }

  const parsedRows = [];

  for (const rowInfo of worksheetRows.slice(1)) {
    const rowValues = [];

    rowInfo.row.eachCell({ includeEmpty: true }, (cell, columnNumber) => {
      rowValues[columnNumber - 1] = getCellText(cell);
    });

    const record = {};
    let hasAnyValue = false;

    headers.forEach((header, index) => {
      const value = rowValues[index] ? String(rowValues[index]).trim() : "";
      record[header] = value;
      if (value) {
        hasAnyValue = true;
      }
    });

    if (!hasAnyValue) {
      continue;
    }

    record.__rowNumber = rowInfo.rowNumber;
    parsedRows.push(record);
  }

  return parsedRows;
}

async function buildVoterImportTemplate(loginMethod = "staff_id_phone") {
  const firstNameLogin = loginMethod === "username_staff_id";
  const workbook = new ExcelJS.Workbook();
  const instructions = workbook.addWorksheet("Instructions");
  const worksheet = workbook.addWorksheet("Voters");

  instructions.columns = [
    { header: "Step", key: "step", width: 18 },
    { header: "Guidance", key: "guidance", width: 76 },
  ];
  instructions.addRows(firstNameLogin ? [
    { step: "1", guidance: "Enter each staff member's unique staff_id." },
    { step: "2", guidance: "Enter first_name exactly as the staff member will type it when signing in." },
    { step: "3", guidance: "Enter full_name so the complete staff name is saved in the voter record." },
    { step: "4", guidance: "phone_number is optional in this login mode. Add it if available for future switching to phone login." },
    { step: "5", guidance: "Do not repeat the same staff_id in more than one row." },
  ] : [
    { step: "1", guidance: "Enter each staff member's unique staff_id." },
    { step: "2", guidance: "Enter the registered phone_number used for voter login." },
    { step: "3", guidance: "full_name is optional and will be saved in the voter record when supplied." },
    { step: "4", guidance: "Do not repeat the same staff_id in more than one row." },
  ]);
  instructions.getRow(1).font = { bold: true };
  instructions.views = [{ state: "frozen", ySplit: 1 }];

  const headers = firstNameLogin
    ? [
        { header: "staff_id", key: "staff_id", width: 18 },
        { header: "first_name", key: "first_name", width: 20 },
        { header: "full_name", key: "full_name", width: 28 },
        { header: "phone_number", key: "phone_number", width: 18 },
        { header: "department", key: "department", width: 22 },
      ]
    : [
        { header: "staff_id", key: "staff_id", width: 18 },
        { header: "phone_number", key: "phone_number", width: 18 },
        { header: "full_name", key: "full_name", width: 28 },
        { header: "first_name", key: "first_name", width: 20 },
        { header: "department", key: "department", width: 22 },
      ];
  worksheet.columns = headers;
  worksheet.addRow({
    staff_id: "STF0234",
    first_name: "Sample",
    full_name: "Sample Staff Member",
    phone_number: firstNameLogin ? "" : "0240000000",
    department: "Operations",
  });
  worksheet.getRow(1).font = { bold: true };
  worksheet.views = [{ state: "frozen", ySplit: 1 }];

  return workbook.xlsx.writeBuffer();
}

async function ensureVoterTemplate(templatePath) {
  if (fs.existsSync(templatePath)) {
    const existingWorkbook = new ExcelJS.Workbook();
    await existingWorkbook.xlsx.readFile(templatePath);
    const existingSheet = existingWorkbook.getWorksheet("Voters") || existingWorkbook.worksheets[0];
    const existingHeaders = [];
    existingSheet?.getRow(1).eachCell({ includeEmpty: true }, (cell) => {
      existingHeaders.push(normalizeHeader(getCellText(cell)));
    });
    if (existingHeaders.includes("first_name")) {
      return;
    }
  }

  fs.mkdirSync(path.dirname(templatePath), { recursive: true });

  const workbook = new ExcelJS.Workbook();
  const instructions = workbook.addWorksheet("Instructions");
  const worksheet = workbook.addWorksheet("Voters");

  instructions.columns = [
    { header: "Step", key: "step", width: 18 },
    { header: "Guidance", key: "guidance", width: 68 },
  ];
  instructions.addRows([
    {
      step: "1",
      guidance: "Enter each voter's unique staff_id in the exact format used by your organization.",
    },
    {
      step: "2",
      guidance: "Enter the staff member's registered phone_number. OTP codes are sent to this number if OTP verification is enabled.",
    },
    {
      step: "3",
      guidance: "Enter first_name as staff should type it when signing in. If first_name is missing, the first word of full_name is used.",
    },
    {
      step: "4",
      guidance: "Optional columns full_name and department can be filled to make admin records easier to review.",
    },
    {
      step: "5",
      guidance: "Do not repeat the same staff_id in more than one row.",
    },
  ]);
  instructions.getRow(1).font = { bold: true };
  instructions.views = [{ state: "frozen", ySplit: 1 }];

  worksheet.columns = [
    { header: "staff_id", key: "staff_id", width: 18 },
    { header: "phone_number", key: "phone_number", width: 18 },
    { header: "first_name", key: "first_name", width: 20 },
    { header: "full_name", key: "full_name", width: 28 },
    { header: "department", key: "department", width: 22 },
  ];

  worksheet.addRow({
    staff_id: "STF0234",
    phone_number: "0240000000",
    first_name: "Sample",
    full_name: "Sample Staff Member",
    department: "Operations",
  });

  worksheet.getRow(1).font = { bold: true };
  worksheet.views = [{ state: "frozen", ySplit: 1 }];

  await workbook.xlsx.writeFile(templatePath);
}

module.exports = {
  buildVoterImportTemplate,
  ensureVoterTemplate,
  parseVoterWorkbook,
};
