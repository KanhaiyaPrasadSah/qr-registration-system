const express = require("express");
const bodyParser = require("body-parser");
const sqlite3 = require("sqlite3").verbose();
const path = require("path");
const fs = require("fs");
const XLSX = require("xlsx");

const app = express();
const PORT = 3000;
const DB_PATH = path.join(__dirname, "database.db");
const INDEX_HTML = path.join(__dirname, "index.html");
const EXCEL_PATH = path.join(__dirname, "registrations.xlsx");

// Initialize SQLite database
const db = new sqlite3.Database(DB_PATH, (err) => {
  if (err) console.error("❌ Failed to connect to database:", err.message);
  else console.log("✅ Connected to SQLite database");
});

// Middleware
app.use(bodyParser.urlencoded({ extended: true }));

// Serve index.html directly
app.get("/", (req, res) => {
  fs.access(INDEX_HTML, fs.constants.F_OK, (err) => {
    if (err) {
      res.status(404).send("index.html not found");
    } else {
      res.sendFile(INDEX_HTML);
    }
  });
});

// Create table if not exists
db.run(`CREATE TABLE IF NOT EXISTS registrations (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  name TEXT,
  age INTEGER,
  phone TEXT,
  email TEXT UNIQUE,
  address TEXT,
  confirmation TEXT
)`);

// Handle registration
app.post("/register", (req, res) => {
  const { name, age, phone, email, address, confirmation } = req.body;

  if (!email || !name || !confirmation) {
    return res.status(400).send("Missing required fields.");
  }

  const normalizedEmail = email.trim().toLowerCase();

  db.get("SELECT * FROM registrations WHERE email = ?", [normalizedEmail], (err, row) => {
    if (err) {
      console.error("❌ DB lookup error:", err.message);
      return res.status(500).send("Internal server error.");
    }

    if (row) {
      return res.send("⚠️ You have already registered.");
    }

    db.run(
      `INSERT INTO registrations (name, age, phone, email, address, confirmation)
       VALUES (?, ?, ?, ?, ?, ?)`,
      [name, age, phone, normalizedEmail, address, confirmation],
      (err) => {
        if (err) {
          console.error("❌ DB insert error:", err.message);
          return res.status(500).send("Error saving data.");
        }

        // Prepare Excel entry
        const newEntry = {
          Name: name,
          Age: age,
          Phone: phone,
          Email: normalizedEmail,
          Address: address,
          Confirmation: confirmation
        };

        let workbook, worksheet;

        if (fs.existsSync(EXCEL_PATH)) {
          workbook = XLSX.readFile(EXCEL_PATH);
          worksheet = workbook.Sheets["Registrations"];
          const data = XLSX.utils.sheet_to_json(worksheet);
          data.push(newEntry);
          worksheet = XLSX.utils.json_to_sheet(data);
        } else {
          worksheet = XLSX.utils.json_to_sheet([newEntry]);
          workbook = XLSX.utils.book_new();
        }

        XLSX.utils.book_append_sheet(workbook, worksheet, "Registrations");
        XLSX.writeFile(workbook, EXCEL_PATH);

        res.send("✅ Registration successful!");
      }
    );
  });
});

// Start server
app.listen(PORT, () => {
  console.log(`🚀 Server running at http://localhost:${PORT}`);
});
