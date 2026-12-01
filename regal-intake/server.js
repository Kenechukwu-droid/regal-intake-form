const path = require('path');
const fs = require('fs');
const express = require('express');
const ExcelJS = require('exceljs');

const app = express();
const PORT = process.env.PORT || 3000;
const ADMIN_KEY = process.env.ADMIN_KEY || 'change-me';

const DATA_DIR = path.join(__dirname, 'data');
const WORKBOOK_PATH = path.join(DATA_DIR, 'patient-intake.xlsx');

if (!fs.existsSync(DATA_DIR)) fs.mkdirSync(DATA_DIR, { recursive: true });

// Column order = the single source of truth for the sheet shape.
const COLUMNS = [
  { header: 'Submitted', key: 'submittedAt', width: 20 },
  { header: 'Name', key: 'fullName', width: 24 },
  { header: 'Sex', key: 'sex', width: 12 },
  { header: 'Age', key: 'age', width: 8 },
  { header: 'Weight', key: 'weight', width: 12 },
  { header: 'Address', key: 'address', width: 34 },
  { header: 'Phone Number', key: 'phone', width: 16 },
  { header: 'Email', key: 'email', width: 26 },
  { header: 'Procedure Interested In', key: 'procedure', width: 26 },
  { header: 'Timeline for Procedure', key: 'timeline', width: 22 },
];

// Tiny write queue so two near-simultaneous submissions can't corrupt the file.
let writeQueue = Promise.resolve();
function queueWrite(fn) {
  writeQueue = writeQueue.then(fn, fn);
  return writeQueue;
}

async function getOrCreateWorkbook() {
  const workbook = new ExcelJS.Workbook();
  if (fs.existsSync(WORKBOOK_PATH)) {
    await workbook.xlsx.readFile(WORKBOOK_PATH);
  }
  let sheet = workbook.getWorksheet('Submissions');
  if (!sheet) {
    sheet = workbook.addWorksheet('Submissions');
    sheet.columns = COLUMNS;
    sheet.getRow(1).font = { bold: true };
    sheet.getRow(1).alignment = { vertical: 'middle' };
  }
  return { workbook, sheet };
}

function sanitize(value) {
  if (value === undefined || value === null) return '';
  return String(value).trim().slice(0, 2000);
}

app.use(express.json({ limit: '200kb' }));
app.use(express.static(path.join(__dirname, 'public')));

app.post('/submit', (req, res) => {
  const body = req.body || {};

  if (!sanitize(body.fullName) || !sanitize(body.phone)) {
    return res.status(400).json({ ok: false, error: 'Full name and phone number are required.' });
  }

  const row = {
    submittedAt: new Date().toISOString().replace('T', ' ').slice(0, 16),
    fullName: sanitize(body.fullName),
    sex: sanitize(body.sex),
    age: sanitize(body.age),
    weight: sanitize(body.weight),
    address: sanitize(body.address),
    phone: sanitize(body.phone),
    email: sanitize(body.email),
    procedure: sanitize(body.procedure),
    timeline: sanitize(body.timeline),
  };

  queueWrite(async () => {
    const { workbook, sheet } = await getOrCreateWorkbook();
    sheet.addRow(row);
    await workbook.xlsx.writeFile(WORKBOOK_PATH);
  })
    .then(() => res.json({ ok: true }))
    .catch((err) => {
      console.error('Failed to save submission:', err);
      res.status(500).json({ ok: false, error: 'Could not save submission. Please try again.' });
    });
});

function requireAdminKey(req, res, next) {
  if (req.query.key !== ADMIN_KEY) {
    return res.status(401).send('Unauthorized. Append ?key=YOUR_ADMIN_KEY to the URL.');
  }
  next();
}

app.get('/admin', requireAdminKey, async (req, res) => {
  try {
    const { sheet } = await getOrCreateWorkbook();
    const rows = [];
    sheet.eachRow((r, rowNumber) => {
      if (rowNumber === 1) return;
      rows.push(r.values.slice(1));
    });

    const headers = COLUMNS.map((c) => c.header);
    const tableRows = rows
      .reverse()
      .map((r) => `<tr>${headers.map((_, i) => `<td>${(r[i] ?? '').toString()}</td>`).join('')}</tr>`)
      .join('');

    res.send(`<!DOCTYPE html>
<html><head><meta charset="utf-8"><title>Regal Intake Submissions</title>
<style>
  body{font-family:Arial,Helvetica,sans-serif;margin:24px;background:#faf7f2;color:#2b2620}
  h1{margin-bottom:4px}
  a.download{display:inline-block;margin:8px 0 20px;padding:8px 14px;background:#1f3d2b;color:#fff;text-decoration:none;border-radius:4px}
  table{border-collapse:collapse;width:100%;background:#fff;font-size:13px}
  th,td{border:1px solid #ddd;padding:6px 8px;text-align:left;white-space:nowrap}
  th{background:#1f3d2b;color:#fff;position:sticky;top:0}
  tr:nth-child(even){background:#f5f2ec}
</style></head>
<body>
  <h1>Patient intake submissions</h1>
  <p>${rows.length} submission(s) on file.</p>
  <a class="download" href="/admin/download?key=${encodeURIComponent(req.query.key)}">Download Excel workbook</a>
  <div style="overflow:auto">
    <table><thead><tr>${headers.map((h) => `<th>${h}</th>`).join('')}</tr></thead>
    <tbody>${tableRows}</tbody></table>
  </div>
</body></html>`);
  } catch (err) {
    console.error(err);
    res.status(500).send('Could not load submissions.');
  }
});

app.get('/admin/download', requireAdminKey, (req, res) => {
  if (!fs.existsSync(WORKBOOK_PATH)) {
    return res.status(404).send('No submissions yet.');
  }
  res.download(WORKBOOK_PATH, 'regal-patient-intake.xlsx');
});

app.listen(PORT, () => {
  console.log(`Regal intake form running at http://localhost:${PORT}`);
  console.log(`Admin view: http://localhost:${PORT}/admin?key=${ADMIN_KEY}`);
});
