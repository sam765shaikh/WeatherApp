const express = require("express");
const xlsx = require("xlsx");
const fs = require("fs");
const path = require("path");

const app = express();
const PORT = 3000;

// ---------- In-memory data ----------
let sensorData = []; // [{id, value, timestamp}, ...]
let nextId = 1;

// ---------- Ensure data folder exists ----------
const dataDir = path.join(__dirname, "data");
if (!fs.existsSync(dataDir)) fs.mkdirSync(dataDir);

const excelFile = path.join(dataDir, "sensor_data.xlsx");
const sheetName = "Data";

// ---------- Append rows to Excel ----------
function appendRowsToExcel(rows) {
  let workbook, worksheet;

  if (fs.existsSync(excelFile)) {
    workbook = xlsx.readFile(excelFile);
    worksheet = workbook.Sheets[sheetName];
  } else {
    workbook = xlsx.utils.book_new();
    worksheet = xlsx.utils.aoa_to_sheet([["ID", "Value", "Timestamp"]]);
    xlsx.utils.book_append_sheet(workbook, worksheet, sheetName);
  }

  let startRow = 0;
  if (worksheet && worksheet['!ref']) {
    const range = xlsx.utils.decode_range(worksheet['!ref']);
    startRow = range.e.r + 1;
  }

  xlsx.utils.sheet_add_aoa(worksheet, rows, { origin: { r: startRow, c: 0 } });
  workbook.Sheets[sheetName] = worksheet;
  xlsx.writeFile(workbook, excelFile);
}

// ---------- API: fetch last 15 min data ----------
app.get("/fetch-data", (req, res) => {
  const now = new Date();
  const value = (Math.random() * 100).toFixed(2);
  const entry = { id: nextId++, value: Number(value), timestamp: now };
  sensorData.push(entry);

  const rows = [[entry.id, entry.value, entry.timestamp.toISOString().replace('T', ' ').slice(0, 19)]];
  appendRowsToExcel(rows);

  res.json({ message: "Data appended to Excel", rows: 1, entry });
});

// ---------- API: download Excel ----------
app.get("/download", (req, res) => {
  if (!fs.existsSync(excelFile)) {
    return res.status(404).send("Excel file not found. First fetch some data.");
  }
  res.download(excelFile, "sensor_data.xlsx");
});

// ---------- Serve frontend ----------
app.use(express.static(path.join(__dirname, "public")));

app.listen(PORT, () => {
  console.log(`Server running at http://localhost:${PORT}`);
});