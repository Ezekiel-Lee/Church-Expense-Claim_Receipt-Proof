// ============================================================
//  Church Expense Tracker — Node.js + Express Backend
//
//  Routes:
//    POST /api/analyse-receipt   — Anthropic Vision (receipt OCR)
//    POST /api/save-items        — Save to Google Sheets
//    GET  /api/get-items         — Load history from Google Sheets
//    POST /api/generate-excel    — Build xlsx, return as download
//    POST /api/send-email        — Send email via Nodemailer
//
//  Setup:
//    npm install
//    cp .env.example .env   →  fill in your keys
//    node server.js
// ============================================================

require('dotenv').config();
const express    = require('express');
const cors       = require('cors');
const multer     = require('multer');
const XLSX       = require('xlsx');
const nodemailer = require('nodemailer');
const { google } = require('googleapis');
const Anthropic  = require('@anthropic-ai/sdk');

const app    = express();
const upload = multer({ storage: multer.memoryStorage(), limits: { fileSize: 10 * 1024 * 1024 } });

app.use(cors());
app.use(express.json({ limit: '15mb' }));

// ── Clients ──────────────────────────────────────────────────
const anthropic = new Anthropic({ apiKey: process.env.ANTHROPIC_API_KEY });

// Google Sheets auth (service account)
const sheetsAuth = new google.auth.GoogleAuth({
  credentials: {
    client_email: process.env.GOOGLE_SERVICE_ACCOUNT_EMAIL,
    private_key:  (process.env.GOOGLE_PRIVATE_KEY || '').replace(/\\n/g, '\n'),
  },
  scopes: [
    'https://www.googleapis.com/auth/spreadsheets',
    'https://www.googleapis.com/auth/drive',
  ],
});
const sheets = google.sheets({ version: 'v4', auth: sheetsAuth });
const drive  = google.drive({ version: 'v3',  auth: sheetsAuth });

const SHEET_ID   = process.env.SHEET_ID;
const SHEET_NAME = 'Expenses';

// ── Health check ─────────────────────────────────────────────
app.get('/api/health', (req, res) => {
  res.json({ status: 'ok', timestamp: new Date().toISOString() });
});

// ── 1. ANALYSE RECEIPT ───────────────────────────────────────
// Accepts multipart/form-data with field "receipt" (image file)
// OR JSON body with { imageBase64, mediaType }
app.post('/api/analyse-receipt', upload.single('receipt'), async (req, res) => {
  try {
    let imageBase64, mediaType;

    if (req.file) {
      // multipart upload
      imageBase64 = req.file.buffer.toString('base64');
      mediaType   = req.file.mimetype;
    } else {
      // JSON base64
      imageBase64 = req.body.imageBase64;
      mediaType   = req.body.mediaType || 'image/jpeg';
    }

    if (!imageBase64) return res.status(400).json({ success: false, error: 'No image provided' });

    const message = await anthropic.messages.create({
      model:      'claude-sonnet-4-20250514',
      max_tokens: 1024,
      messages: [{
        role: 'user',
        content: [
          {
            type:   'image',
            source: { type: 'base64', media_type: mediaType, data: imageBase64 }
          },
          {
            type: 'text',
            text: `Analyse this receipt and return ONLY a valid JSON object — no markdown fences, no explanation.

Required format:
{
  "date": "YYYY-MM-DD",
  "amount": <number, AUD, no currency symbol>,
  "description": "<merchant name or item summary, max 60 chars>",
  "category": "<exactly one of: Food & Drinks | Transport | Supplies | Other>",
  "memo": "<useful detail such as GST amount, number of items, store address>"
}

Rules:
- Currency is Australian dollars (AUD). If you see a $ sign, treat it as AUD.
- If the date is unreadable, use today's date in YYYY-MM-DD format.
- If the amount is unreadable, use 0.
- Keep description concise and in English.`
          }
        ]
      }]
    });

    const raw   = message.content.map(b => b.text || '').join('');
    const clean = raw.replace(/```json|```/g, '').trim();
    const data  = JSON.parse(clean);

    res.json({ success: true, data });
  } catch (err) {
    console.error('analyseReceipt error:', err);
    res.status(500).json({ success: false, error: err.message });
  }
});

// ── 2. SAVE ITEMS ─────────────────────────────────────────────
// Body: { items[], title, submittedBy }
app.post('/api/save-items', async (req, res) => {
  try {
    const { items = [], title = '', submittedBy = '' } = req.body;

    // Ensure header row exists
    const existing = await sheets.spreadsheets.values.get({
      spreadsheetId: SHEET_ID,
      range:         `${SHEET_NAME}!A1:J1`,
    }).catch(() => null);

    const hasHeader = existing?.data?.values?.[0]?.length > 0;
    if (!hasHeader) {
      await sheets.spreadsheets.values.update({
        spreadsheetId:     SHEET_ID,
        range:             `${SHEET_NAME}!A1`,
        valueInputOption:  'RAW',
        requestBody: { values: [[
          'Submission ID', 'Submitted At', 'Claim Title', 'Submitted By',
          'Date', 'Description', 'Category', 'Person', 'Amount (AUD)', 'Memo'
        ]]},
      });
    }

    const submissionId = 'EXP-' + Date.now();
    const submittedAt  = new Date().toISOString();

    const rows = items.map(item => [
      submissionId, submittedAt, title, submittedBy,
      item.date, item.desc, item.cat, item.person || '',
      Number(item.amount), item.memo || ''
    ]);

    if (rows.length > 0) {
      await sheets.spreadsheets.values.append({
        spreadsheetId:     SHEET_ID,
        range:             `${SHEET_NAME}!A1`,
        valueInputOption:  'USER_ENTERED',
        insertDataOption:  'INSERT_ROWS',
        requestBody:       { values: rows },
      });
    }

    res.json({ success: true, submissionId, savedCount: rows.length });
  } catch (err) {
    console.error('saveItems error:', err);
    res.status(500).json({ success: false, error: err.message });
  }
});

// ── 3. GET ITEMS ──────────────────────────────────────────────
// Query: ?submissionId=EXP-xxx&limit=100
app.get('/api/get-items', async (req, res) => {
  try {
    const result = await sheets.spreadsheets.values.get({
      spreadsheetId: SHEET_ID,
      range:         `${SHEET_NAME}!A:J`,
    });

    const rows = result.data.values || [];
    if (rows.length <= 1) return res.json({ success: true, items: [] });

    const headers = rows[0];
    let items = rows.slice(1).map(row => {
      const obj = {};
      headers.forEach((h, i) => { obj[h] = row[i] || ''; });
      return obj;
    });

    if (req.query.submissionId) {
      items = items.filter(i => i['Submission ID'] === req.query.submissionId);
    }

    const limit = parseInt(req.query.limit) || 100;
    res.json({ success: true, items: items.slice(-limit) });
  } catch (err) {
    console.error('getItems error:', err);
    res.status(500).json({ success: false, error: err.message });
  }
});

// ── 4. GENERATE EXCEL ─────────────────────────────────────────
// Body: { items[], title, dept }
// Returns the .xlsx file as a download
app.post('/api/generate-excel', (req, res) => {
  try {
    const { items = [], title = 'Church Expense Claim', dept = '' } = req.body;
    const sorted = [...items].sort((a, b) => String(a.date).localeCompare(String(b.date)));
    const total  = items.reduce((s, i) => s + Number(i.amount), 0);

    const wb = XLSX.utils.book_new();

    // Build rows
    const wsData = [
      [title],
      ...(dept ? [[dept]] : []),
      [`Generated: ${new Date().toLocaleDateString('en-AU', { dateStyle: 'long' })}`],
      [],
      ['Date', 'Description', 'Category', 'Person', 'Amount (AUD)', 'Notes'],
      ...sorted.map(i => [
        i.date, i.desc, i.cat, i.person || '',
        Number(i.amount), i.memo || ''
      ]),
      [],
      ['', '', '', 'Total (AUD)', total, '']
    ];

    const ws = XLSX.utils.aoa_to_sheet(wsData);

    // Column widths
    ws['!cols'] = [
      { wch: 12 }, { wch: 28 }, { wch: 16 }, { wch: 12 }, { wch: 14 }, { wch: 24 }
    ];

    XLSX.utils.book_append_sheet(wb, ws, 'Expense Claim');

    const buffer = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
    const fileName = (title + '.xlsx').replace(/[^a-zA-Z0-9\s\-_.]/g, '_');

    res.setHeader('Content-Disposition', `attachment; filename="${fileName}"`);
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.send(buffer);
  } catch (err) {
    console.error('generateExcel error:', err);
    res.status(500).json({ success: false, error: err.message });
  }
});

// ── 5. SEND EMAIL ─────────────────────────────────────────────
// Body: { to, toName, fromName, title, items[], downloadUrl }
app.post('/api/send-email', async (req, res) => {
  try {
    const { to, toName = 'Finance Team', fromName = '', title = 'Expense Claim', items = [], downloadUrl = '' } = req.body;

    if (!to) return res.status(400).json({ success: false, error: 'Recipient email (to) is required' });

    const sorted = [...items].sort((a, b) => String(a.date).localeCompare(String(b.date)));
    const total  = items.reduce((s, i) => s + Number(i.amount), 0);

    const itemRows = sorted.map(i => `
      <tr>
        <td style="padding:6px 12px;border-bottom:1px solid #eee">${i.date}</td>
        <td style="padding:6px 12px;border-bottom:1px solid #eee">${i.desc}</td>
        <td style="padding:6px 12px;border-bottom:1px solid #eee">${i.cat}</td>
        <td style="padding:6px 12px;border-bottom:1px solid #eee;text-align:right">$${Number(i.amount).toFixed(2)}</td>
      </tr>`).join('');

    const html = `
<!DOCTYPE html>
<html>
<body style="margin:0;padding:0;background:#f5f5f5;font-family:Arial,sans-serif">
<div style="max-width:600px;margin:32px auto">
  <div style="background:#4a4a8a;padding:24px 28px;border-radius:8px 8px 0 0">
    <h2 style="color:#fff;margin:0;font-size:20px">⛪ Church Expense Claim</h2>
    <p style="color:#c8c8e8;margin:6px 0 0;font-size:13px">${title}</p>
  </div>
  <div style="background:#fff;padding:28px;border:1px solid #e0e0e0;border-top:none">
    <p>Dear ${toName},</p>
    <p style="color:#555">
      ${fromName ? `<strong>${fromName}</strong> has` : 'An expense claim has'}
      submitted the following expenses for your review and approval.
    </p>
    <table style="width:100%;border-collapse:collapse;font-size:13px">
      <thead>
        <tr style="background:#f0f0f8">
          <th style="padding:8px 12px;text-align:left;border-bottom:2px solid #d0d0e8">Date</th>
          <th style="padding:8px 12px;text-align:left;border-bottom:2px solid #d0d0e8">Description</th>
          <th style="padding:8px 12px;text-align:left;border-bottom:2px solid #d0d0e8">Category</th>
          <th style="padding:8px 12px;text-align:right;border-bottom:2px solid #d0d0e8">Amount (AUD)</th>
        </tr>
      </thead>
      <tbody>${itemRows}</tbody>
      <tfoot>
        <tr style="background:#e8e8f4">
          <td colspan="3" style="padding:8px 12px;font-weight:bold;text-align:right">Total</td>
          <td style="padding:8px 12px;font-weight:bold;text-align:right">$${total.toFixed(2)} AUD</td>
        </tr>
      </tfoot>
    </table>
    ${downloadUrl ? `
    <div style="margin:20px 0 0;padding:14px 16px;background:#f5f5fc;border-left:3px solid #4a4a8a;border-radius:4px">
      <p style="margin:0;font-size:13px">📎 <strong>Excel spreadsheet:</strong>
        <a href="${downloadUrl}" style="color:#4a4a8a">${title}.xlsx</a>
      </p>
    </div>` : ''}
    <p style="margin:24px 0 4px;color:#555">
      Please review at your earliest convenience.<br>
      Feel free to reply with any questions.
    </p>
    <p>Kind regards,<br><strong>${fromName || 'Church Expense Tracker'}</strong></p>
  </div>
  <p style="text-align:center;font-size:11px;color:#bbb;margin:12px 0">Sent via Church Expense Tracker</p>
</div>
</body>
</html>`;

    const transporter = nodemailer.createTransport({
      service: process.env.EMAIL_SERVICE || 'gmail',
      auth: {
        user: process.env.EMAIL_USER,
        pass: process.env.EMAIL_PASSWORD,   // Gmail App Password recommended
      },
    });

    await transporter.sendMail({
      from:    `"${fromName || 'Church Expense Tracker'}" <${process.env.EMAIL_USER}>`,
      to,
      subject: `[Expense Claim] ${title}`,
      html,
    });

    res.json({ success: true, message: `Email sent to ${to}` });
  } catch (err) {
    console.error('sendEmail error:', err);
    res.status(500).json({ success: false, error: err.message });
  }
});

// ── Start ─────────────────────────────────────────────────────
const PORT = process.env.PORT || 3000;
app.listen(PORT, () => {
  console.log(`Church Expense Tracker API running on http://localhost:${PORT}`);
});

module.exports = app;
