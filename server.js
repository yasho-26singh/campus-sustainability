const express = require("express");
const bodyParser = require("body-parser");
const ExcelJS = require("exceljs");
const path = require("path");

const app = express();
app.use(bodyParser.urlencoded({ extended: true }));
app.use(express.json()); // ✅ JSON parser

const FILE_NAME = path.join(__dirname, "EXCEL(LOG IN).xlsx");
const SHEET_NAME = "Sheet1";

// Appreciation message generator
function generateAppreciation(name, co2_percentage) {
  const messages = [
    `Great work, ${name}! You saved ${co2_percentage}% of CO2 today. 🌱`,
    `Thank you for your fantastic effort, ${name}! ${co2_percentage}% CO2 reduced.`,
    `Kudos, ${name}! Your dedication helped save ${co2_percentage}% of CO2.`,
    `Way to go, ${name}! Your ${co2_percentage}% CO2 reduction is commendable.`
  ];
  return messages[Math.floor(Math.random() * messages.length)];
}

// Save user to Excel
async function saveUser(name, srn, prn, password) {
  const workbook = new ExcelJS.Workbook();
  let sheet;

  try {
    await workbook.xlsx.readFile(FILE_NAME);
    sheet = workbook.getWorksheet(SHEET_NAME);
  } catch (err) {
    // file not found — create new workbook + sheet
    sheet = workbook.addWorksheet(SHEET_NAME);
    sheet.addRow(["Name", "SRN", "PRN", "Password", "Green Points"]);
  }

  if (!sheet) {
    sheet = workbook.addWorksheet(SHEET_NAME);
    sheet.addRow(["Name", "SRN", "PRN", "Password", "Green Points"]);
  }

  let exists = false;
  sheet.eachRow((row, rowNum) => {
    if (rowNum === 1) return; // skip header
    const existingSRN = String(row.getCell(2).value || "").trim();
    const existingPRN = String(row.getCell(3).value || "").trim();
    if (existingSRN === String(srn) || existingPRN === String(prn)) {
      exists = true;
    }
  });

  if (exists) return false;

  sheet.addRow([name, srn, prn, password, 0]);
  await workbook.xlsx.writeFile(FILE_NAME);
  return true;
}

// Signup
app.post("/signup", async (req, res) => {
  try {
    const { name, srn, prn, password } = req.body;
    if (!name || !srn || !prn || !password) {
      return res.status(400).json({ success: false, message: "Missing required fields." });
    }
    const success = await saveUser(name, srn, prn, password);
    if (success) {
      return res.json({ success: true, message: `✅ Signup successful for ${name}!` });
    } else {
      return res.status(409).json({ success: false, message: "❌ SRN or PRN already exists!" });
    }
  } catch (err) {
    console.error(err);
    res.status(500).json({ success: false, message: "Internal server error." });
  }
});

// Login
app.post("/login", async (req, res) => {
  try {
    const { srn, password } = req.body;
    if (!srn || !password) {
      return res.status(400).json({ success: false, message: "SRN and password required." });
    }

    const workbook = new ExcelJS.Workbook();
    try {
      await workbook.xlsx.readFile(FILE_NAME);
    } catch (err) {
      return res.status(404).json({ success: false, message: "❌ No Excel file found! Please sign up first." });
    }

    const sheet = workbook.getWorksheet(SHEET_NAME);
    if (!sheet) {
      return res.status(404).json({ success: false, message: `❌ Sheet '${SHEET_NAME}' not found in Excel.` });
    }

    let found = false;
    let userRow = null;
    sheet.eachRow((row, rowNumber) => {
      if (rowNumber === 1) return;
      const existingSRN = String(row.getCell(2).value || "").trim();
      const existingPassword = String(row.getCell(4).value || "").trim();
      if (existingSRN === String(srn) && existingPassword === String(password)) {
        found = true;
        userRow = row;
      }
    });

    if (!found) {
      return res.status(401).json({ success: false, message: "❌ Invalid SRN or password." });
    }

    // Example: increment green points by 1 on successful login
    const currentPoints = Number(userRow.getCell(5).value) || 0;
    const newPoints = currentPoints + 1;
    userRow.getCell(5).value = newPoints;
    await workbook.xlsx.writeFile(FILE_NAME);

    const randomCO2 = Math.floor(Math.random() * 6) + 15; // e.g., 15-20%
    const appreciation = generateAppreciation(userRow.getCell(1).value || "User", randomCO2);

    return res.json({
      success: true,
      message: `✅ Login successful. ${appreciation}`,
      greenPoints: newPoints
    });
  } catch (err) {
    console.error(err);
    return res.status(500).json({ success: false, message: "Internal server error." });
  }
});

const PORT = process.env.PORT || 3000;
app.listen(PORT, () => console.log(`Server listening on port ${PORT}`));
