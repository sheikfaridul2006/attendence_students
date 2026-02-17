const express = require("express");
const cors = require("cors");
const bodyParser = require("body-parser");
const XLSX = require("xlsx");
const fs = require("fs");

const app = express();   // ✅ THIS CREATES app
const PORT = 5000;

app.use(cors());
app.use(bodyParser.json());

const FILE_NAME = "attendance.xlsx";

app.post("/attendance", (req, res) => {
  const { date, period, students } = req.body;

  if (!date || !period || !students || students.length === 0) {
    return res.status(400).json({ message: "Missing Data" });
  }

  let data = [];

  if (fs.existsSync(FILE_NAME)) {
    const workbook = XLSX.readFile(FILE_NAME);
    const sheet = workbook.Sheets[workbook.SheetNames[0]];
    data = XLSX.utils.sheet_to_json(sheet);
  }

  students.forEach((student) => {
    if (student.status) {
      data.push({
        Date: date,
        Period: period,
        Name: student.name,
        RegisterNumber: student.registerNumber,
        Status: student.status,
      });
    }
  });

  const newWorkbook = XLSX.utils.book_new();
  const newSheet = XLSX.utils.json_to_sheet(data);
  XLSX.utils.book_append_sheet(newWorkbook, newSheet, "Attendance");

  XLSX.writeFile(newWorkbook, FILE_NAME);

  res.setHeader(
    "Content-Type",
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
  );
  res.setHeader(
    "Content-Disposition",
    "attachment; filename=attendance.xlsx"
  );

  const fileStream = fs.createReadStream(FILE_NAME);
  fileStream.pipe(res);
});

app.listen(PORT, () => {
  console.log(`Server running on port ${PORT}`);
});
