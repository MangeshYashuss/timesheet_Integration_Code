const fs = require("fs");
const path = require("path");
const axios = require("axios");
const FormData = require("form-data");
const ExcelJS = require("exceljs");
require("dotenv").config();

const { getToken } = require("../connection/getAccessToken");
const { response } = require("express");

const { CLIENT_ID, CLIENT_SECRET, REFRESH_TOKEN, PORTAL_ID } = process.env;

const INPUT_FILE = path.join(__dirname, "../xlsx_files/input.xlsx");
const SUCCESS_FILE = path.join(__dirname, `../xlsx_files/success.xlsx`);
const ERROR_FILE = path.join(__dirname, `../xlsx_files/error.xlsx`);

const BATCH_ERROR = path.join(__dirname, `batch_error.xlsx`);
const BATCH_SUCCESS = path.join(__dirname, `batch_success.xlsx`);

async function uploadTimesheetProcess() {
  const successRecords = [];
  const errorRecords = [];
  const batchError = [];
  const batchSuccess = [];
  try {
    const records = await readXLSX(INPUT_FILE);
    const BATCH_SIZE = 200; // Adjust batch size as needed
    const batches = splitIntoBatches(records, BATCH_SIZE);

    var accessToken = await getToken(CLIENT_ID, CLIENT_SECRET, REFRESH_TOKEN);
    let count = 0;
    for (let i = 0; i < batches.length; i++) {
      const SUCCESS_FILE1 = path.join(
        __dirname,
        `../xlsx_files/success${i}.xlsx`
      );
      const ERROR_FILE1 = path.join(__dirname, `../xlsx_files/error${i}.xlsx`);
      const BATCH_ERROR1 = path.join(__dirname, `batch_error${i}.xlsx`);
      const BATCH_SUCCESS1 = path.join(__dirname, `batch_success${i}.xlsx`);
      const batch = batches[i];
      const payload = batch.map((entry) => ({
        project_id: entry["project_id"],
        item_id: entry["item_id"],
        type: "task",
        date: formatDateToYMD(entry["date"]),
        bill_status: entry["bill_status"],
        cost_rate_per_hour: entry["cost_rate_per_hour"],
        hours: entry["hours"],
        notes: entry["notes"] ? entry["notes"] : "",
        owner_zpuid: entry["owner_zpuid"],
      }));

      const result = await sendTimesheetBatch(payload, accessToken);

      // const target = result.success ? SUCCESS_FILE : ERROR_FILE;
      // const responseNote = result.success
      //   ? "Success"
      //   : JSON.stringify(result.error);

      if (result.success) {
        successRecords.push(...payload);
      } else if (result.error) {
        errorRecords.push(...payload, result.error);
        // check for detailed row-level errors
        const details = result.error?.error?.details;
        if (Array.isArray(details) && details.length > 0) {
          const errorMap = {};
          details.forEach((err) => {
            const idx = parseInt(err.input_position) - 1; // Zoho positions are 1-based
            errorMap[idx] = err;
          });

          payload.forEach((row, idx) => {
            if (errorMap[idx]) {
              batchError.push({
                ...row,
                response: errorMap[idx].message,
              });
            } else {
              batchSuccess.push({
                ...row,
                response: "Success (partial batch)",
              });
            }
          });
          // if (batchSuccess.length > 0) {
          //   writeSuccessXLSX(SUCCESS_FILE1, batchSuccess);
          // }
        } else {
          // generic error, assign to all rows in this batch
          payload.forEach((row) => {
            errorRecords.push({
              ...row,
              response: JSON.stringify(result.error),
            });
          });
        }
      } else {
        errorRecords.push(...payload, "Unknown error occurred");
      }
      console.log(`✅ Processed batch ${i + 1}/${batches.length}`);
      count = count + 200;
      if (count >= 10000) {
        if (batchError.length > 0) {
          await writeBatchXLSX(BATCH_ERROR1, batchError);
        }
        if (batchSuccess.length > 0) {
          await writeBatchXLSX(BATCH_SUCCESS1, batchSuccess);
        }
        if (successRecords.length > 0) {
          await writeXLSX(SUCCESS_FILE1, successRecords, "Success");
        }
        if (errorRecords.length > 0) {
          await writeXLSX(ERROR_FILE1, errorRecords, "Error");
        }
        await sleep(60000);
        accessToken = await getToken(CLIENT_ID, CLIENT_SECRET, REFRESH_TOKEN);
        count = 0;
      }

      // await writeXLSX(target, payload, responseNote);
    }
    if (batchError.length > 0) {
      await writeBatchXLSX(BATCH_ERROR, batchError);
    }
    if (batchSuccess.length > 0) {
      await writeBatchXLSX(BATCH_SUCCESS, batchSuccess);
    }
    if (successRecords.length > 0) {
      await writeXLSX(SUCCESS_FILE, successRecords, "Success");
    }
    if (errorRecords.length > 0) {
      await writeXLSX(ERROR_FILE, errorRecords, "Error");
    }
    console.log("Timesheet upload process completed.");
  } catch (error) {
    console.error("❌ Error in uploadTimesheetProcess:", error);
    if (successRecords.length > 0) {
      await writeXLSX(SUCCESS_FILE, successRecords, "Success");
    }
    if (errorRecords.length > 0) {
      await writeXLSX(ERROR_FILE, errorRecords, "Error");
    }
  }
}

function sleep(ms) {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

// async function readXLSX(filePath) {
//   const workbook = new ExcelJS.Workbook();
//   await workbook.xlsx.readFile(filePath);
//   const sheet = workbook.worksheets[0];
//   const headers = sheet.getRow(1).values.slice(0);

//   const records = [];
//   sheet.eachRow((row, rowNumber) => {
//     if (rowNumber === 1) return;
//     const data = {};
//     row.eachCell((cell, colNumber) => {
//       data[headers[colNumber - 1]] = String(cell.value).trim();
//     });
//     records.push(data);
//   });

//   return records;
// }

async function readXLSX(filePath) {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.readFile(filePath);
  const sheet = workbook.worksheets[0];

  // remove the first empty element
  const headers = sheet.getRow(1).values.slice(1);

  const records = [];
  sheet.eachRow((row, rowNumber) => {
    if (rowNumber === 1) return;
    const data = {};
    row.eachCell((cell, colNumber) => {
      data[headers[colNumber - 1]] = String(cell.value ?? "").trim();
    });
    records.push(data);
  });

  return records;
}

async function writeXLSX(filePath, rows, responseMessage = "") {
  try {
    const workbook = new ExcelJS.Workbook();
    const fileExists = fs.existsSync(filePath);
    let worksheet;

    if (fileExists) {
      await workbook.xlsx.readFile(filePath);
      worksheet = workbook.getWorksheet("Results");

      if (!worksheet) {
        worksheet = workbook.addWorksheet("Results");
        worksheet.columns = getColumns();
      }
    } else {
      worksheet = workbook.addWorksheet("Results");
      worksheet.columns = getColumns();
    }

    const before = worksheet.rowCount;

    for (const row of rows) {
      worksheet.addRow({
        ...row,
        response: responseMessage,
      });
    }

    await workbook.xlsx.writeFile(filePath);

    const after = worksheet.rowCount;
    console.log(`✅ Wrote ${after - before} row(s) to ${filePath}`);
  } catch (err) {
    console.error("❌ Failed to write XLSX:", err.message);
  }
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
    { header: "response", key: "response", width: 30 },
  ];
}

function splitIntoBatches(array, size) {
  const result = [];
  for (let i = 0; i < array.length; i += size) {
    result.push(array.slice(i, i + size));
  }
  return result;
}

async function sendTimesheetBatch(entry, accessToken) {
  try {
    const url = `https://projectsapi.zoho.com.au/api/v3/portal/${PORTAL_ID}/addbulktimelogs`;
    const form = new FormData();
    form.append("log_object", JSON.stringify(entry));
    const headers = {
      ...form.getHeaders(),
      Authorization: `Zoho-oauthtoken ${accessToken}`,
    };
    const response = await axios.post(url, form, { headers });
    console.log("✅ Timesheet batch uploaded successfully:", response.data);
    return { success: true, data: response.data };
    // return { success: true };
  } catch (err) {
    console.error("❌ Error uploading timesheet batch:", err.message);
    console.error("❌ Response data:", err.response?.data);
    return {
      success: false,
      error: err.response?.data || err.message,
    };
    // return {
    //   success: false,
    // };
  }
}

function formatDateToYMD(dateStr) {
  try {
    const date = new Date(dateStr);
    if (isNaN(date)) return ""; // Invalid date
    return date.toISOString().slice(0, 10); // YYYY-MM-DD
  } catch (err) {
    return ""; // Fallback for unexpected errors
  }
}

uploadTimesheetProcess();

async function writeBatchXLSX(filename, data) {
  try {
    if (!Array.isArray(data) || data.length === 0) {
      throw new Error("Data must be a non-empty array of objects");
    }

    const workbook = new ExcelJS.Workbook();
    const worksheet = workbook.addWorksheet("Sheet1");

    // Collect all unique keys from data
    const allKeys = [...new Set(data.flatMap(Object.keys))];

    // Setup columns dynamically
    worksheet.columns = allKeys.map((key) => {
      // Find longest value length for column
      const maxLength = Math.max(
        key.length,
        ...data.map((row) => String(row[key] || "").length)
      );

      // For message-like fields, allow wider width
      let width = Math.min(100, maxLength + 2); // cap at 100 chars
      if (key.toLowerCase().includes("message")) {
        width = Math.min(120, maxLength + 2); // bigger for messages
      }

      return { header: key, key, width };
    });

    // Add rows
    data.forEach((row) => worksheet.addRow(row));

    // Apply wrapText for message/error columns
    allKeys.forEach((key, index) => {
      if (key.toLowerCase().includes("message")) {
        worksheet.getColumn(index + 1).alignment = { wrapText: true };
      }
    });

    // Save file
    await workbook.xlsx.writeFile(filename);
    console.log(`✅ File saved: ${filename}`);
  } catch (err) {
    console.error("❌ Failed to write batch XLSX:", err.message);
  }
}
