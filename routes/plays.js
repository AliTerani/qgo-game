// routes/plays.js
// routes/plays.js// routes/plays.js
const express = require('express');
const ExcelJS = require('exceljs');
const path = require('path');
const fs = require('fs');

const router = express.Router();

const FILE_PATH = path.join(process.cwd(), 'playsGames.xlsx');
const SHEET_NAME = 'Games';

// Helper: ensure a header/column exists (safe for already-existing sheets)
function ensureHeaderColumn(ws, header, key, width = 18) {
  const headerRow = ws.getRow(1);
  // ExcelJS puts row.values as [empty, col1, col2, ...]
  const names = headerRow.values
    .map(v => (typeof v === 'string' ? v.trim() : (v?.richText ? v.richText.map(t => t.text).join('') : '')))
    .filter(Boolean);

  if (!names.includes(header)) {
    const colIndex = ws.columnCount + 1;
    const col = ws.getColumn(colIndex);
    col.header = header;
    col.key = key;
    col.width = width;
    // Write header cell explicitly (helps when ws.columns were not defined earlier)
    headerRow.getCell(colIndex).value = header;
    headerRow.commit?.();
  }
}

async function ensureWorkbook() {
  fs.mkdirSync(path.dirname(FILE_PATH), { recursive: true });
  const wb = new ExcelJS.Workbook();

  if (fs.existsSync(FILE_PATH)) {
    await wb.xlsx.readFile(FILE_PATH);
  }

  let ws = wb.getWorksheet(SHEET_NAME);
  if (!ws) {
    ws = wb.addWorksheet(SHEET_NAME);
    ws.columns = [
      { header: 'User ID', key: 'userId', width: 18 },
      { header: 'اسم اللعبة', key: 'gameName', width: 28 },
      { header: 'الفريق الأول', key: 'team1Name', width: 22 },
      { header: 'عدد لاعبي الفريق الأول', key: 'team1Count', width: 18 },
      { header: 'الفريق الثاني', key: 'team2Name', width: 22 },
      { header: 'عدد لاعبي الفريق الثاني', key: 'team2Count', width: 18 },

      // 🆕 Initial score columns (start at 0)
      { header: 'نقاط الفريق الأول', key: 'team1Score', width: 18 },
      { header: 'نقاط الفريق الثاني', key: 'team2Score', width: 18 },

      { header: 'التصنيف 1', key: 'sub1', width: 22 },
      { header: 'التصنيف 2', key: 'sub2', width: 22 },
      { header: 'التصنيف 3', key: 'sub3', width: 22 },
      { header: 'التصنيف 4', key: 'sub4', width: 22 },
      { header: 'التصنيف 5', key: 'sub5', width: 22 },
      { header: 'التصنيف 6', key: 'sub6', width: 22 },
      { header: 'التاريخ', key: 'date', width: 24 }
    ];
  } else {
    // Sheet already exists: ensure the two new score columns are present
    ensureHeaderColumn(ws, 'نقاط الفريق الأول', 'team1Score', 18);
    ensureHeaderColumn(ws, 'نقاط الفريق الثاني', 'team2Score', 18);
  }

  return { wb, ws };
}

router.post('/', async (req, res) => {
  try {
    if (!req.session.user) return res.status(401).send('Please login first');

    const { gameName, team1, team2, selections } = req.body;
    const { wb, ws } = await ensureWorkbook();

    // Build row with initial scores = 0
    const row = {
      userId: req.session.user.userId,
      gameName,
      team1Name: team1.name,
      team1Count: team1.players,
      team2Name: team2.name,
      team2Count: team2.players,
      team1Score: 0, // 🆕
      team2Score: 0, // 🆕
      sub1: selections?.[0],
      sub2: selections?.[1],
      sub3: selections?.[2],
      sub4: selections?.[3],
      sub5: selections?.[4],
      sub6: selections?.[5],
      date: new Date().toLocaleString('ar-KW')
    };

    ws.addRow(row);
    await wb.xlsx.writeFile(FILE_PATH);

    res.json({ ok: true, saved: row });
  } catch (err) {
    console.error(err);
    res.status(500).json({ ok: false, error: 'Server error' });
  }
});



module.exports = router;
