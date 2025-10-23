// routes/auth.js
const express = require('express');
const ExcelJS = require('exceljs');
const path = require('path');
const fs = require('fs');

const router = express.Router();

const USERS_FILE = path.join(process.cwd(), 'users.xlsx');
const SHEET_NAME = 'Users';

// Ensure Excel workbook exists
async function ensureUserWorkbook() {
  fs.mkdirSync(path.dirname(USERS_FILE), { recursive: true });
  const wb = new ExcelJS.Workbook();

  if (fs.existsSync(USERS_FILE)) {
    await wb.xlsx.readFile(USERS_FILE);
  }

  let ws = wb.getWorksheet(SHEET_NAME);
  if (!ws) {
    ws = wb.addWorksheet(SHEET_NAME);
    ws.columns = [
      { header: 'User ID', key: 'userId', width: 20 },
      { header: 'Name', key: 'name', width: 25 },
      { header: 'Email', key: 'email', width: 30 },
      { header: 'Password', key: 'password', width: 20 }
    ];
  }

  return { wb, ws };
}

// Registration
router.post('/register', async (req, res) => {
  const { name, email, password } = req.body;
  if (!email || !password) return res.status(400).send('Missing fields');

  const { wb, ws } = await ensureUserWorkbook();

  const existing = ws.getColumn('email').values.find(v => v === email);
  if (existing) return res.status(400).send('Email already registered');

  const userId = 'U-' + Math.random().toString(36).slice(2, 10);
  ws.addRow({ userId, name, email, password });
  await wb.xlsx.writeFile(USERS_FILE);

  req.session.user = { userId, name, email };
  res.redirect('/index');
});

// Login
router.post('/login', async (req, res) => {
  const { email, password } = req.body;
  if (!email || !password) return res.status(400).send('Missing fields');

  if (!fs.existsSync(USERS_FILE)) return res.status(400).send('No users yet');

  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(USERS_FILE);
  const ws = wb.getWorksheet(SHEET_NAME);

  let found = null;
  ws.eachRow((row, i) => {
    if (i > 1 && row.getCell(3).value === email && row.getCell(4).value === password) {
      found = {
        userId: row.getCell(1).value,
        name: row.getCell(2).value,
        email: row.getCell(3).value
      };
    }
  });

  if (!found) return res.status(400).send('Invalid login');

  req.session.user = found;
  res.redirect('/index');
});

// Logout
router.get('/logout', (req, res) => {
  req.session.destroy(() => res.redirect('/'));
});

module.exports = router;
