const fs = require("fs");
const path = require("path");
const axios = require("axios");
const FormData = require("form-data");
const ExcelJS = require("exceljs");
require("dotenv").config();

const { getToken } = require("../connection/getAccessToken");
const { del } = require("request");

const { CLIENT_ID, CLIENT_SECRET, REFRESH_TOKEN, PORTAL_ID } = process.env;

const INPUT_FILE = path.join(__dirname, "../xlsx_files/users.xlsx");
const SUCCESS_FILE = path.join(__dirname, `../xlsx_files/user_success.xlsx`);
const ERROR_FILE = path.join(__dirname, `../xlsx_files/user_error.xlsx`);

uploadTimesheetProcess();
let tokenIssuedAt = null;
const tokenTTL = 3600 * 1000;
async function uploadTimesheetProcess() {
  const successRecords = [];
  const errorRecords = [];
  try {
    const records = await readXLSX(INPUT_FILE);
    const groupedMap = {};

    // records.forEach((row) => {
    //   const userId = row["User_Id"];
    //   const projectId = row["Project_Id"];
    //   const rate = row["Rate"];

    //   const key = `${userId}||${rate}`;
    //   if (!groupedMap[key]) {
    //     groupedMap[key] = { User_Id: userId, Rate: rate, Project_Id: [] };
    //   }
    //   groupedMap[key]["Project_Id"].push(projectId);
    // });

    // Step 3: Convert map to array
    // const groupedArray = Object.values(groupedMap).map((item) => ({
    //   user_id: item["User_Id"],
    //   rate: item["Rate"],
    //   project_id: item["Project_Id"],
    // }));

    // console.log("Grouped Records:", groupedArray);

    const BATCH_SIZE = 99; // Adjust batch size as needed
    const batches = splitIntoBatches(records, BATCH_SIZE);
    tokenIssuedAt = Date.now();
    var accessToken = await getToken(CLIENT_ID, CLIENT_SECRET, REFRESH_TOKEN);

    for (let i = 0; i < batches.length; i++) {
      //   const SUCCESS_FILE1 = path.join(
      //     __dirname,
      //     `../xlsx_files/success${i}.xlsx`
      //   );
      //   const ERROR_FILE1 = path.join(__dirname, `../xlsx_files/error${i}.xlsx`);
      const batch = batches[i];
      //   const payload = batch.map((entry) => ({
      //     project_id: entry["Project ID"],
      //     item_id: entry["Task ID"],
      //     type: "task",
      //     date: formatDateToYMD(entry["[Time] Date"]),
      //     bill_status: entry["[Time] Billable"],
      //     hours: entry["[Time] Time"],
      //     notes: entry["[Time] Note"] ? entry["[Time] Note"] : "",
      //     owner_zpuid: entry["User ID"],
      //   }));
      for (let j = 0; j < batch.length; j++) {
        const row = batch[j];
        const result = await sendTimesheetBatch(
          row["Original"],
          row["Project"],
          row["User"],
          accessToken
        );
        if (result.success) {
          successRecords.push({
            user_id: row["User"],
            project_id: row["Project"],
            rate: row["Original"],
          });
        } else if (result.error) {
          errorRecords.push({
            user_id: row["User"],
            project_id: row["Project"],
            rate: row["Original"],
            error: result.error.error.details[0],
          });
        } else {
          errorRecords.push({
            user_id: row["User"],
            project_id: row["Project"],
            rate: row["Original"],
            error: result.error.error.details[0] || "Unknown error occurred",
          });
        }
        console.log(
          `Processed batch ${i + 1}/${batches.length}, row ${j + 1}/${
            batch.length
          }`
        );
      }
      var isToken = await isTokenExpired();
      await delay(2 * 60 * 1000);
      if (isToken) {
        tokenIssuedAt = Date.now();
        accessToken = await getToken(CLIENT_ID, CLIENT_SECRET, REFRESH_TOKEN);
      }
    }
    if (successRecords.length > 0) {
      await writeXLSX(SUCCESS_FILE, successRecords, "Success");
    }
    if (errorRecords.length > 0) {
      await writeXLSX(ERROR_FILE, errorRecords, "Error");
    }
    console.log("Users upload process completed.");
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

function isTokenExpired() {
  if (!tokenIssuedAt) return true; // No token yet
  const now = Date.now();
  return now - tokenIssuedAt >= tokenTTL;
}

function splitIntoBatches(array, size) {
  const result = [];
  for (let i = 0; i < array.length; i += size) {
    result.push(array.slice(i, i + size));
  }
  return result;
}

async function sendTimesheetBatch(rate, project_id, user_id, accessToken) {
  try {
    const url = `https://projectsapi.zoho.com.au/api/v3/portal/7003806882/projects/${project_id}/users/${user_id}`;
    // const form = new FormData();
    // form.append("invoice", JSON.stringify(rate));
    // const headers = {
    //   ...form.getHeaders(),
    //   Authorization: `Zoho-oauthtoken ${accessToken}`,
    // };
    // const response = await axios.post(url, form, { headers });
    // console.log("✅ Timesheet batch uploaded successfully:", response.data);
    const response = await axios.post(
      url,
      {
        invoice: rate,
      },
      {
        headers: {
          Authorization: `Zoho-oauthtoken ${accessToken}`,
          "Content-Type": "multipart/form-data",
        },
      }
    );
    // console.log("✅ Timesheet batch uploaded successfully:", data);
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

async function readXLSX(filePath) {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.readFile(filePath);
  const sheet = workbook.worksheets[3];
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

async function writeXLSX(filePath, rows, responseMessage) {
  try {
    const workbook = new ExcelJS.Workbook();
    const worksheet = workbook.addWorksheet("Results");

    worksheet.columns = [
      { header: "user_id", key: "user_id", width: 20 },
      { header: "project_id", key: "project_id", width: 20 },
      { header: "rate", key: "rate", width: 15 },
      { header: "error", key: "error", width: 30 },
    ];

    rows.forEach((row) => worksheet.addRow(row));

    await workbook.xlsx.writeFile(filePath);
    console.log(`✅ Wrote ${rows.length} row(s) to ${filePath}`);
  } catch (err) {
    console.error("❌ Failed to write XLSX:", err.message);
  }
}

function getColumns() {
  return [
    { header: "project_id", key: "project_id", width: 20 },
    { header: "user_id", key: "user_id", width: 20 },
    { header: "rate", key: "rate", width: 15 },
    { header: "error", key: "error" },
  ];
}

function delay(ms) {
  return new Promise((resolve) => setTimeout(resolve, ms));
}
