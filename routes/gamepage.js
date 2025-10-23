// routes/gamepage.js
const express = require('express');
const ExcelJS = require('exceljs');
const path = require('path');
const fs = require('fs');

const router = express.Router();

// Simple slug map for Arabic categories -> file base name
const SLUG_MAP = new Map([
  ['ألعاب إلكترونية', 'electronic'],
  ['ألعاب رياضية',   'sports'],
  ['ألعاب فكرية',    'mind'],
  ['موسيقى',         'music'],
  ['طبخ',            'cooking'],
  ['مغامرات',        'adventure'],
]);

// Where the questions xlsx files live
const QUESTIONS_DIR = process.env.QUESTIONS_DIR
  ? path.resolve(process.env.QUESTIONS_DIR)
  : path.join(process.cwd(), 'data', 'questions');

async function loadQuestionsForSlug(slug) {
  const file = path.join(QUESTIONS_DIR, `${slug}.xlsx`);
  if (!fs.existsSync(file)) {
    throw new Error(`Questions file not found: ${file}`);
  }

  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(file);
  const ws = wb.worksheets[0];
  if (!ws) throw new Error('No worksheet found');

  const headerRow = ws.getRow(1);
  const H = {};
  headerRow.eachCell((cell, col) => {
    const key = String(cell.value || '').replace(/\s+/g, '').toLowerCase();
    if (key) H[key] = col;
  });

  const col = (aliases) => {
    for (const a of aliases) {
      const k = a.replace(/\s+/g, '').toLowerCase();
      if (H[k]) return H[k];
    }
    return null;
  };

  const cPoints  = col(['درجة', 'النقاط', 'price', 'points']);
  const cQ       = col(['السؤال', 'question']);
  const cA       = col(['الإجابة', 'الاجابة', 'answer']);
  const cImg     = col(['الصورة', 'image', 'img']);

  if (!cPoints || !cQ || !cA) {
    throw new Error('Missing required columns (درجة/السؤال/الإجابة)');
  }

  const out = [];
  for (let r = 2; r <= ws.rowCount; r++) {
    const row = ws.getRow(r);
    const points = Number(row.getCell(cPoints).value || 0);
    const question = String(row.getCell(cQ).value || '').trim();
    const answer = String(row.getCell(cA).value || '').trim();
    const image = cImg ? String(row.getCell(cImg).value || '').trim() : '';
    if (question && answer && points) out.push({ points, question, answer, image });
  }
  return out;
}

function pickOneByPoints(list, points) {
  const pool = list.filter(q => Number(q.points) === Number(points));
  const src = pool.length ? pool : list;
  return src.length ? src[Math.floor(Math.random() * src.length)] : null;
}

router.get('/gamepage', async (req, res) => {
  try {
    const cat = String(req.query.cat || '').trim();      // Arabic category name
    const points = Number(req.query.points || 0);        // 200/400/600
    const slug = SLUG_MAP.get(cat) || null;
    if (!cat || !points || !slug) {
      return res.status(400).render('error', { status: 400, message: 'طلب غير مكتمل' });
    }

    const questions = await loadQuestionsForSlug(slug);
    const q = pickOneByPoints(questions, points);
    if (!q) {
      return res.status(404).render('error', { status: 404, message: 'لا توجد أسئلة مطابقة' });
    }

    res.render('gamepage', {
      title: cat,
      cat,
      points,
      q,                 // {question, answer, image, points}
      timerStart: 3,     // default timer in MINUTES (starts at 03:00)
    });
  } catch (err) {
    console.error(err);
    res.status(500).render('error', { status: 500, message: 'خطأ في الخادم' });
  }
});

module.exports = router;
