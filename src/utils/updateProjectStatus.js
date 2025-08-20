const fs = require("fs");
const path = require("path");
const axios = require("axios");
const FormData = require("form-data");
const ExcelJS = require("exceljs");
require("dotenv").config();
const INPUT_FILE = path.join(__dirname, "../xlsx_files/status.xlsx");
updateProjectStatus();
async function updateProjectStatus() {
  try {
    const records = await readXLSX(INPUT_FILE);

    const BATCH_SIZE = 99; // Adjust batch size as needed
    const batches = splitIntoBatches(records, BATCH_SIZE);

    for (let i = 0; i < batches.length; i++) {
      const batch = batches[i];
      for (let i = 0; i < batch.length; i++) {
        const row = batch[i];
        const result = await sendTimesheetBatch(
          row["PROJECT SYSTEM ID"],
          "1000.a61c3adc87698159ab6e7e500e06d798.b2d9a4f18c9768160e42c2149f99340f"
        );
        console.log("Result:", result);
      }
      await delay(2 * 60 * 1000);
    }
    console.log("Users upload process completed.");
  } catch (error) {
    console.error("❌ Error in uploadTimesheetProcess:", error);
  }
}

function splitIntoBatches(array, size) {
  const result = [];
  for (let i = 0; i < array.length; i += size) {
    result.push(array.slice(i, i + size));
  }
  return result;
}

function delay(ms) {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

async function sendTimesheetBatch(project_id, accessToken) {
  try {
    const url = `https://projectsapi.zoho.com.au/restapi/portal/7003806882/projects/${project_id}/`;
    const form = new FormData();
    form.append("status", "archived");
    const headers = {
      ...form.getHeaders(),
      Authorization: `Zoho-oauthtoken ${accessToken}`,
    };
    const response = await axios.post(url, form, { headers });
    return { success: true, data: response.data };
    // return { success: true };
  } catch (err) {
    console.error("❌ Error uploading timesheet batch:", err.message);
    console.error("❌ Response data:", err.response?.data);
    return {
      success: false,
      error: err.response?.data || err.message,
    };
  }
}
async function readXLSX(filePath) {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.readFile(filePath);
  const sheet = workbook.worksheets[0];
  const headers = sheet.getRow(1).values.slice(1); // Remove empty first cell

  const records = [];
  sheet.eachRow((row, rowNumber) => {
    if (rowNumber === 1) return;
    const data = {};
    row.eachCell((cell, colNumber) => {
      data[headers[colNumber - 1]] = String(cell.value).trim();
    });
    records.push(data);
  });

  return records;
}
