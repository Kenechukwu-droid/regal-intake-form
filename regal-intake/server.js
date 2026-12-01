const path = require('path');
const fs = require('fs');
const express = require('express');
const ExcelJS = require('exceljs');
const nodemailer = require('nodemailer');

const app = express();
const PORT = process.env.PORT || 3000;
const ADMIN_KEY = process.env.ADMIN_KEY || 'change-me';

// DATA_DIR can point at a persistent disk on your host so the master workbook survives restarts/redeploys.
const DATA_DIR = process.env.DATA_DIR || path.join(__dirname, 'data');
const WORKBOOK_PATH = path.join(DATA_DIR, 'patient-intake.xlsx');

if (!fs.existsSync(DATA_DIR)) fs.mkdirSync(DATA_DIR, { recursive: true });

// --- Email alerts -------------------------------------------------------
// Each new submission sends ONE email with the full master workbook attached
// (every patient so far, one row each) — not a separate one-entry spreadsheet.
const MAIL_TO = process.env.MAIL_TO || 'clientcare@regalplasticsurgerycentre.com';
const MAIL_FROM = process.env.MAIL_FROM || process.env.SMTP_USER;
const mailer = process.env.SMTP_HOST
  ? nodemailer.createTransport({
      host: process.env.SMTP_HOST,
      port: Number(process.env.SMTP_PORT || 465),
      secure: String(process.env.SMTP_SECURE || (Number(process.env.SMTP_PORT || 465) === 465)) === 'true',
      auth: process.env.SMTP_USER ? { user: process.env.SMTP_USER, pass: process.env.SMTP_PASS } : undefined,
    })
  : null;
if (!mailer) console.warn('SMTP_HOST not set — submissions will be saved but no email alerts will be sent.');

function escapeHtml(v) {
  return String(v ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
}

async function sendSubmissionEmail(row, totalEntries) {
  if (!mailer) return;
  const lines = COLUMNS.map((c) => [c.header, row[c.key]]);
  await mailer.sendMail({
    from: MAIL_FROM,
    to: MAIL_TO,
    subject: `New consultation intake: ${row.fullName}`,
    text:
      lines.map(([h, v]) => `${h}: ${v || '-'}`).join('\n') +
      `\n\nThe attached spreadsheet is the master list with all ${totalEntries} submission(s) so far, newest at the bottom.`,
    html:
      `<p>A new patient intake form was submitted:</p><table cellpadding="6" style="border-collapse:collapse;font-family:Arial,sans-serif;font-size:14px">` +
      lines.map(([h, v]) => `<tr><td style="border:1px solid #ddd;background:#f5f2ec"><b>${escapeHtml(h)}</b></td><td style="border:1px solid #ddd">${escapeHtml(v || '-')}</td></tr>`).join('') +
      `</table><p>The attached spreadsheet is the <b>master list</b> with all ${totalEntries} submission(s) so far, newest at the bottom. You only need the latest attachment.</p>`,
    attachments: [{ filename: 'regal-patient-intake.xlsx', path: WORKBOOK_PATH }],
  });
}

// Column order = the single source of truth for the sheet shape.
const COLUMNS = [
  { header: 'Submitted', key: 'submittedAt', width: 18 },
  { header: 'Full Name', key: 'fullName', width: 24 },
  { header: 'Date of Birth', key: 'dob', width: 14 },
  { header: 'Sex', key: 'sex', width: 9 },
  { header: 'Phone', key: 'phone', width: 16 },
  { header: 'Other Phone', key: 'otherPhone', width: 16 },
  { header: 'Email', key: 'email', width: 26 },
  { header: 'Skype / Video-call Name', key: 'videoCall', width: 22 },
  { header: 'Address', key: 'address', width: 34 },
  { header: 'Occupation', key: 'occupation', width: 18 },
  { header: 'Marital Status', key: 'maritalStatus', width: 14 },
  { header: 'Race', key: 'race', width: 12 },
  { header: 'How They Heard About Us', key: 'heardAbout', width: 22 },
  { header: 'Emergency Contact Name', key: 'emergencyName', width: 24 },
  { header: 'Emergency Contact Relation', key: 'emergencyRelation', width: 16 },
  { header: 'Emergency Contact Phone', key: 'emergencyPhone', width: 16 },
  { header: 'Emergency Contact Address', key: 'emergencyAddress', width: 30 },
  { header: 'Procedure of Interest', key: 'procedure', width: 26 },
  { header: 'Surgeon', key: 'surgeon', width: 18 },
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

  const REQUIRED = { fullName: 'full name', dob: 'date of birth', sex: 'sex', phone: 'phone number' };
  const missing = Object.keys(REQUIRED).filter((k) => !sanitize(body[k]));
  if (missing.length) {
    return res.status(400).json({ ok: false, error: `Please add your ${missing.map((k) => REQUIRED[k]).join(', ')}.` });
  }

  const row = { submittedAt: new Date().toISOString().replace('T', ' ').slice(0, 16) };
  for (const c of COLUMNS) if (c.key !== 'submittedAt') row[c.key] = sanitize(body[c.key]);

  queueWrite(async () => {
    const { workbook, sheet } = await getOrCreateWorkbook();
    // Add as an array in COLUMNS order: column keys aren't stored in the .xlsx, so adding an
    // object would write a blank row once the workbook has been reopened from disk.
    sheet.addRow(COLUMNS.map((c) => row[c.key]));
    await workbook.xlsx.writeFile(WORKBOOK_PATH);
    const totalEntries = sheet.rowCount - 1;
    // Email inside the queue so the attachment is exactly the workbook just saved.
    // The entry is already saved, so a mail failure is logged but doesn't fail the patient's submission.
    try {
      await sendSubmissionEmail(row, totalEntries);
    } catch (mailErr) {
      console.error('Submission saved, but the email alert failed:', mailErr);
    }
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
