const ExcelJS = require("exceljs");
const fs = require("fs");
const path = require("path");

// Path to output Excel file
const FILE_PATH = path.join(__dirname, "sample_output.xlsx");

// Sample data to insert
const sampleData = [
  {
    project_id: "25326000000228949",
    item_id: "25326000000290323",
    date: "2017-07-05",
    bill_status: "Non Billable",
    hours: "0",
    notes: "Initial log",
    owner_zpuid: "25326000001130205",
    response: "Success",
  },
  {
    project_id: "25326000000228950",
    item_id: "25326000000290324",
    date: "2017-07-06",
    bill_status: "Billable",
    hours: "2",
    notes: "Second entry",
    owner_zpuid: "25326000001130206",
    response: "Success",
  },
];

async function writeSampleDataToExcel(filePath, data) {
  const workbook = new ExcelJS.Workbook();
  let worksheet;

  const fileExists = fs.existsSync(filePath);

  if (fileExists) {
    await workbook.xlsx.readFile(filePath);
    worksheet = workbook.getWorksheet("Results");

    // If sheet is missing (rare), create it
    if (!worksheet) {
      worksheet = workbook.addWorksheet("Results");
      worksheet.columns = getColumns();
    }
  } else {
    worksheet = workbook.addWorksheet("Results");
    worksheet.columns = getColumns();
  }

  // Add data rows
  for (const row of data) {
    worksheet.addRow(row);
  }

  // Write to file
  await workbook.xlsx.writeFile(filePath);
  console.log(`✅ Excel file written to: ${filePath}`);
}

function getColumns() {
  return [
    { header: "project_id", key: "project_id", width: 20 },
    { header: "item_id", key: "item_id", width: 20 },
    { header: "date", key: "date", width: 15 },
    { header: "bill_status", key: "bill_status", width: 15 },
    { header: "hours", key: "hours", width: 10 },
    { header: "notes", key: "notes", width: 30 },
    { header: "owner_zpuid", key: "owner_zpuid", width: 20 },
    { header: "response", key: "response", width: 20 },
  ];
}

// Run it
writeSampleDataToExcel(FILE_PATH, sampleData).catch(console.error);
