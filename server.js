const express = require("express");
const bodyParser = require("body-parser");
const cors = require("cors");
const ExcelJS = require("exceljs");
const nodemailer = require("nodemailer");
const fs = require("fs");
const path = require("path");

const app = express();
const PORT = 3000;
const EXCEL_FILE = "registrations.xlsx";
const LOCK_FILE = "lock.json";
const ADMIN_PASSWORD = "santa123"; // change if needed

app.use(cors());
app.use(bodyParser.json());
app.use(express.static(path.join(__dirname, "public")));

/* FORCE HOME */
app.get("/", (req, res) => {
  res.sendFile(path.join(__dirname, "public", "index.html"));
});

/* CHECK LOCK */
function isLocked() {
  return fs.existsSync(LOCK_FILE);
}

/* REGISTER */
app.post("/register", async (req, res) => {
  if (isLocked()) {
    return res.status(403).send("Registrations are closed");
  }

  const { name, email, phone } = req.body;
  if (!name || !email || !phone) {
    return res.status(400).send("All fields required");
  }

  const wb = new ExcelJS.Workbook();
  let ws;

  if (fs.existsSync(EXCEL_FILE)) {
    await wb.xlsx.readFile(EXCEL_FILE);
    ws = wb.getWorksheet("Players");
  } else {
    ws = wb.addWorksheet("Players");
    ws.columns = [
      { header: "Name", key: "name", width: 25 },
      { header: "Email", key: "email", width: 30 },
      { header: "Phone", key: "phone", width: 15 },
      { header: "Date", key: "date", width: 15 },
      { header: "Time", key: "time", width: 15 }
    ];
  }

  const rows = ws.getRows(2, ws.rowCount - 1) || [];
  if (rows.find(r => r.getCell(2).value === email)) {
    return res.status(400).send("Already registered");
  }

  const now = new Date();
  ws.addRow({
    name,
    email,
    phone,
    date: now.toLocaleDateString(),
    time: now.toLocaleTimeString()
  });

  await wb.xlsx.writeFile(EXCEL_FILE);
  res.send("Registered");
});

/* FETCH NAMES */
app.get("/players", async (req, res) => {
  if (!fs.existsSync(EXCEL_FILE)) return res.json([]);
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(EXCEL_FILE);
  const ws = wb.getWorksheet("Players");
  res.json(ws.getRows(2, ws.rowCount - 1).map(r => r.getCell(1).value));
});

/* COUNT */
app.get("/count", async (req, res) => {
  if (!fs.existsSync(EXCEL_FILE)) return res.json({ count: 0 });
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(EXCEL_FILE);
  const ws = wb.getWorksheet("Players");
  res.json({ count: ws.rowCount - 1 });
});

/* GENERATE */
app.post("/generate", async (req, res) => {
  if (req.body.password !== ADMIN_PASSWORD) {
    return res.status(401).send("Wrong admin password");
  }

  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(EXCEL_FILE);
  const ws = wb.getWorksheet("Players");

  const players = ws.getRows(2, ws.rowCount - 1).map(r => ({
    name: r.getCell(1).value,
    email: r.getCell(2).value
  }));

  let shuffled = [...players];
  do { shuffled.sort(() => Math.random() - 0.5); }
  while (shuffled.some((p, i) => p.name === players[i].name));

  const transporter = nodemailer.createTransport({
    service: "gmail",
    auth: {
      user: "prakishivu05@gmail.com",
      pass: "praki@#05"
    }
  });

  for (let i = 0; i < players.length; i++) {
    await transporter.sendMail({
      to: players[i].email,
      subject: "🎅 Your Secret Santa",
      html: `
        <h2>Merry Christmas 🎄</h2>
        <p>Hello <b>${players[i].name}</b>,</p>
        <p>You are the Secret Santa for:</p>
        <h3>${shuffled[i].name}</h3>
        <p>Budget: ₹200+</p>
        <p>2nd Jan 2026 – Evening 🎁</p>
      `
    });
  }

  fs.writeFileSync(LOCK_FILE, JSON.stringify({ locked: true }));
  res.send("Generated & registrations locked");
});

app.listen(PORT, () => {
  console.log(`Server running on http://localhost:${PORT}`);
});
