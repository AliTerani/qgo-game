// routes/game.js
const express = require('express');
const ExcelJS = require('exceljs');
const path = require('path');
const fs = require('fs');

const router = express.Router();

const FILE_PATH =
  process.env.PLAY_GAMES_XLSX || path.join(process.cwd(), 'playsGames.xlsx');
const SHEET_NAME = 'Games';

// Map each subcategory to a Font Awesome icon class (fallback to image icon)
const ICON_MAP = {
  'الكويت': 'fa-solid fa-flag',
  'مجلس الأمة': 'fa-solid fa-landmark',
  'مرور الكويت': 'fa-solid fa-id-card',
  'مجمعات الكويت': 'fa-solid fa-store',
  'دعايات': 'fa-solid fa-bullhorn',
  'شارع المطاعم': 'fa-solid fa-utensils',

  'كأس الخليج': 'fa-solid fa-trophy',
  'الكلاسيكو': 'fa-solid fa-shield-halved',
  'ملاعب': 'fa-solid fa-location-dot',
  'من هو اللاعب': 'fa-solid fa-user',
  'شامبيون ليج': 'fa-solid fa-medal',
  'من سجل الهدف': 'fa-solid fa-bullseye',

  'ألعاب إلكترونية': 'fa-solid fa-gamepad',
  'ألعاب رياضية': 'fa-solid fa-futbol',
  'ألعاب فكرية': 'fa-solid fa-chess',
  'موسيقى': 'fa-solid fa-music',
  'طبخ': 'fa-solid fa-utensils',
  'مغامرات': 'fa-solid fa-hiking',
};

// Load the latest row for a given userId from the Excel sheet
async function loadRowByUserId(userId) {
  if (!fs.existsSync(FILE_PATH)) return null;

  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(FILE_PATH);
  const ws = wb.getWorksheet(SHEET_NAME);
  if (!ws) return null;

  // Build header -> column index map
  const headerRow = ws.getRow(1);
  const H = {};
  headerRow.eachCell((cell, col) => {
    if (cell && cell.value) H[String(cell.value).trim()] = col;
  });

  // Required columns (from routes/plays.js)
  const REQUIRED = [
    'User ID', 'اسم اللعبة', 'الفريق الأول', 'عدد لاعبي الفريق الأول',
    'الفريق الثاني', 'عدد لاعبي الفريق الثاني',
    'التصنيف 1', 'التصنيف 2', 'التصنيف 3', 'التصنيف 4', 'التصنيف 5', 'التصنيف 6'
  ];
  for (const k of REQUIRED) if (!(k in H)) return null;

  // Find last matching row (search bottom-up)
  for (let r = ws.rowCount; r >= 2; r--) {
    const row = ws.getRow(r);
    const idCell = row.getCell(H['User ID']).text;
    if (idCell === userId) {
      const get = name => row.getCell(H[name]).text;
      const num = name => Number(row.getCell(H[name]).value || 0);

      return {
        userId,
        gameName: get('اسم اللعبة'),
        team1: { name: get('الفريق الأول'), players: num('عدد لاعبي الفريق الأول') },
        team2: { name: get('الفريق الثاني'), players: num('عدد لاعبي الفريق الثاني') },
        selections: [
          get('التصنيف 1'), get('التصنيف 2'), get('التصنيف 3'),
          get('التصنيف 4'), get('التصنيف 5'), get('التصنيف 6'),
        ].filter(Boolean),
      };
    }
  }
  return null;
}

router.get('/game/:userId', async (req, res) => {
  try {
    const { userId } = req.params;
    const row = await loadRowByUserId(userId);
    if (!row) return res.status(404).render('404', { url: req.originalUrl });

    // Attach icon classes for the six selections
    const categories = row.selections.map((name, i) => ({
      name,
      icon: ICON_MAP[name] || 'fa-regular fa-image',
      index: i + 1,
    }));

    res.render('game', {
      title: row.gameName || 'Game',
      game: row,
      categories,
    });
  } catch (e) {
    console.error(e);
    res.status(500).render('error', { status: 500, message: 'Server Error' });
  }
});

module.exports = router;
