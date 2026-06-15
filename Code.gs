// ============================================================
//  Church Expense Tracker — Google Apps Script Backend
//
//  Endpoints (all via Web App URL):
//    POST  action=analyseReceipt  — Anthropic Vision (receipt OCR)
//    POST  action=saveItems       — Save items to Google Sheets
//    GET   action=getItems        — Load history from Google Sheets
//    POST  action=generateExcel   — Build xlsx, return Drive link
//    POST  action=sendEmail       — Send email via Gmail
//
//  Setup:
//    1. Extensions → Apps Script → paste this file
//    2. Project Settings → Script Properties → add:
//         ANTHROPIC_API_KEY  =  sk-ant-...
//         SHEET_ID           =  (Google Sheet ID to store history)
//    3. Deploy → New deployment → Web app
//         Execute as: Me  |  Who has access: Anyone
//    4. Copy the Web App URL into your frontend config
// ============================================================

const CONFIG = {
  ANTHROPIC_API_KEY: PropertiesService.getScriptProperties().getProperty('ANTHROPIC_API_KEY'),
  SHEET_ID:          PropertiesService.getScriptProperties().getProperty('SHEET_ID'),
  SHEET_NAME:        'Expenses',
};

// ── CORS helper ──────────────────────────────────────────────
function respond(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

// ── ROUTER ───────────────────────────────────────────────────
function doPost(e) {
  try {
    const body   = JSON.parse(e.postData.contents);
    const action = body.action;

    if (action === 'analyseReceipt') return respond(analyseReceipt(body));
    if (action === 'saveItems')      return respond(saveItems(body));
    if (action === 'generateExcel')  return respond(generateExcel(body));
    if (action === 'sendEmail')      return respond(sendEmail(body));

    return respond({ success: false, error: 'Unknown action: ' + action });
  } catch (err) {
    return respond({ success: false, error: err.message });
  }
}

function doGet(e) {
  try {
    const action = e.parameter.action;
    if (action === 'getItems') return respond(getItems(e.parameter));
    return respond({ success: false, error: 'Unknown action: ' + action });
  } catch (err) {
    return respond({ success: false, error: err.message });
  }
}

// ── 1. ANALYSE RECEIPT ───────────────────────────────────────
// Sends receipt image (base64) to Anthropic Claude Vision
// and returns structured JSON with date, amount, description etc.
function analyseReceipt(body) {
  if (!CONFIG.ANTHROPIC_API_KEY) throw new Error('ANTHROPIC_API_KEY not set in Script Properties');

  const payload = {
    model:      'claude-sonnet-4-20250514',
    max_tokens: 1024,
    messages: [{
      role: 'user',
      content: [
        {
          type: 'image',
          source: {
            type:       'base64',
            media_type: body.mediaType || 'image/jpeg',
            data:       body.imageBase64
          }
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
  };

  const res = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', {
    method:  'post',
    headers: {
      'Content-Type':      'application/json',
      'x-api-key':         CONFIG.ANTHROPIC_API_KEY,
      'anthropic-version': '2023-06-01'
    },
    payload:            JSON.stringify(payload),
    muteHttpExceptions: true
  });

  const result = JSON.parse(res.getContentText());
  if (result.error) throw new Error(result.error.message || 'Anthropic API error');

  const raw   = (result.content || []).map(b => b.text || '').join('');
  const clean = raw.replace(/```json|```/g, '').trim();
  const data  = JSON.parse(clean);

  return { success: true, data };
}

// ── 2. SAVE ITEMS ─────────────────────────────────────────────
// Appends expense items to Google Sheets and returns a submission ID
function saveItems(body) {
  if (!CONFIG.SHEET_ID) throw new Error('SHEET_ID not set in Script Properties');

  const ss    = SpreadsheetApp.openById(CONFIG.SHEET_ID);
  let   sheet = ss.getSheetByName(CONFIG.SHEET_NAME);

  if (!sheet) {
    sheet = ss.insertSheet(CONFIG.SHEET_NAME);
    const headerRange = sheet.getRange(1, 1, 1, 10);
    headerRange.setValues([[
      'Submission ID', 'Submitted At', 'Claim Title', 'Submitted By',
      'Date', 'Description', 'Category', 'Person', 'Amount (AUD)', 'Memo'
    ]]);
    headerRange.setFontWeight('bold').setBackground('#4a4a8a').setFontColor('#ffffff');
    sheet.setFrozenRows(1);
    sheet.setColumnWidths(1, 10, 120);
  }

  const submissionId = 'EXP-' + new Date().getTime();
  const submittedAt  = new Date().toISOString();
  const claimTitle   = body.title       || '';
  const submittedBy  = body.submittedBy || '';

  const rows = (body.items || []).map(item => [
    submissionId,
    submittedAt,
    claimTitle,
    submittedBy,
    item.date,
    item.desc,
    item.cat,
    item.person || '',
    Number(item.amount),
    item.memo   || ''
  ]);

  if (rows.length > 0) {
    sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, 10).setValues(rows);
    // Format amount column as AUD currency
    const amountCol = sheet.getRange(sheet.getLastRow() - rows.length + 1, 9, rows.length, 1);
    amountCol.setNumberFormat('"$"#,##0.00');
  }

  return { success: true, submissionId, savedCount: rows.length };
}

// ── 3. GET ITEMS ──────────────────────────────────────────────
// Returns expense history from Google Sheets
// Optional query params: submissionId, limit (default 100)
function getItems(params) {
  if (!CONFIG.SHEET_ID) throw new Error('SHEET_ID not set in Script Properties');

  const ss    = SpreadsheetApp.openById(CONFIG.SHEET_ID);
  const sheet = ss.getSheetByName(CONFIG.SHEET_NAME);
  if (!sheet || sheet.getLastRow() <= 1) return { success: true, items: [] };

  const data    = sheet.getDataRange().getValues();
  const headers = data[0];
  const rows    = data.slice(1);

  let items = rows.map(row => {
    const obj = {};
    headers.forEach((h, i) => { obj[h] = row[i]; });
    return obj;
  });

  if (params.submissionId) {
    items = items.filter(i => i['Submission ID'] === params.submissionId);
  }

  const limit = parseInt(params.limit) || 100;
  return { success: true, items: items.slice(-limit) };
}

// ── 4. GENERATE EXCEL ─────────────────────────────────────────
// Creates a formatted .xlsx file in Drive and returns a download link
function generateExcel(body) {
  const title  = body.title || 'Church Expense Claim';
  const dept   = body.dept  || '';
  const items  = body.items || [];
  const total  = items.reduce((s, i) => s + Number(i.amount), 0);
  const sorted = [...items].sort((a, b) => String(a.date).localeCompare(String(b.date)));

  // Create a temporary Spreadsheet to use as xlsx source
  const tmpSS = SpreadsheetApp.create('__TEMP_EXPENSE_' + Date.now());
  const sheet = tmpSS.getActiveSheet();
  sheet.setName('Expense Claim');

  // ── Title block
  sheet.getRange('A1').setValue(title).setFontSize(15).setFontWeight('bold');
  if (dept) sheet.getRange('A2').setValue(dept).setFontSize(11).setFontColor('#666666');
  sheet.getRange('A3')
    .setValue('Generated: ' + new Date().toLocaleDateString('en-AU', { dateStyle: 'long' }))
    .setFontColor('#999999');

  // ── Table
  const headerRow = 5;
  sheet.getRange(headerRow, 1, 1, 6).setValues([['Date', 'Description', 'Category', 'Person', 'Amount (AUD)', 'Notes']])
    .setFontWeight('bold').setBackground('#4a4a8a').setFontColor('#ffffff');

  sorted.forEach((item, idx) => {
    const row = headerRow + 1 + idx;
    sheet.getRange(row, 1, 1, 6).setValues([[
      item.date,
      item.desc,
      item.cat,
      item.person || '',
      Number(item.amount),
      item.memo   || ''
    ]]);
    if (idx % 2 === 0) sheet.getRange(row, 1, 1, 6).setBackground('#f0f0f8');
    sheet.getRange(row, 5).setNumberFormat('"$"#,##0.00');
  });

  // ── Total row
  const totalRow = headerRow + sorted.length + 2;
  sheet.getRange(totalRow, 4).setValue('TOTAL').setFontWeight('bold');
  sheet.getRange(totalRow, 5).setValue(total).setFontWeight('bold').setNumberFormat('"$"#,##0.00');
  sheet.getRange(totalRow, 1, 1, 6).setBackground('#e8e8f4');

  // ── Column widths
  [90, 220, 130, 100, 110, 180].forEach((w, i) => sheet.setColumnWidth(i + 1, w));

  SpreadsheetApp.flush();

  // Export as xlsx blob
  const fileId = tmpSS.getId();
  const token  = ScriptApp.getOAuthToken();
  const blob   = UrlFetchApp.fetch(
    `https://docs.google.com/spreadsheets/d/${fileId}/export?format=xlsx`,
    { headers: { Authorization: 'Bearer ' + token } }
  ).getBlob().setName(title + '.xlsx');

  // Save to Drive with public read access
  const file = DriveApp.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  const downloadUrl = file.getDownloadUrl();

  // Delete the temp spreadsheet
  DriveApp.getFileById(fileId).setTrashed(true);

  return { success: true, downloadUrl, fileName: title + '.xlsx' };
}

// ── 5. SEND EMAIL ─────────────────────────────────────────────
// Sends a formatted HTML email via GmailApp
function sendEmail(body) {
  const to          = body.to          || '';
  const toName      = body.toName      || 'Finance Team';
  const fromName    = body.fromName    || '';
  const title       = body.title       || 'Expense Claim';
  const items       = body.items       || [];
  const downloadUrl = body.downloadUrl || '';
  const total       = items.reduce((s, i) => s + Number(i.amount), 0);

  if (!to) throw new Error('Recipient email address (to) is required');

  const sorted   = [...items].sort((a, b) => String(a.date).localeCompare(String(b.date)));
  const itemRows = sorted.map(i => `
    <tr>
      <td style="padding:6px 12px;border-bottom:1px solid #eee">${i.date}</td>
      <td style="padding:6px 12px;border-bottom:1px solid #eee">${i.desc}</td>
      <td style="padding:6px 12px;border-bottom:1px solid #eee">${i.cat}</td>
      <td style="padding:6px 12px;border-bottom:1px solid #eee;text-align:right">$${Number(i.amount).toFixed(2)}</td>
    </tr>`).join('');

  const htmlBody = `
<!DOCTYPE html>
<html>
<body style="margin:0;padding:0;background:#f5f5f5;font-family:Arial,sans-serif">
<div style="max-width:600px;margin:32px auto">

  <div style="background:#4a4a8a;padding:24px 28px;border-radius:8px 8px 0 0">
    <h2 style="color:#fff;margin:0;font-size:20px">⛪ Church Expense Claim</h2>
    <p style="color:#c8c8e8;margin:6px 0 0;font-size:13px">${title}</p>
  </div>

  <div style="background:#fff;padding:28px;border:1px solid #e0e0e0;border-top:none">
    <p style="margin:0 0 12px">Dear ${toName},</p>
    <p style="margin:0 0 20px;color:#555">
      ${fromName ? '<strong>' + fromName + '</strong> has' : 'An expense claim has'}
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
      <p style="margin:0;font-size:13px">
        📎 <strong>Excel spreadsheet:</strong>&nbsp;
        <a href="${downloadUrl}" style="color:#4a4a8a">${title}.xlsx</a>
      </p>
    </div>` : ''}

    <p style="margin:24px 0 4px;color:#555">
      Please review at your earliest convenience.<br>
      Feel free to reply to this email with any questions.
    </p>
    <p style="margin:0">
      Kind regards,<br>
      <strong>${fromName || 'Church Expense Tracker'}</strong>
    </p>
  </div>

  <p style="text-align:center;font-size:11px;color:#bbb;margin:12px 0">
    Sent via Church Expense Tracker
  </p>
</div>
</body>
</html>`;

  GmailApp.sendEmail(to, '[Expense Claim] ' + title, '', {
    htmlBody,
    name: fromName || 'Church Expense Tracker'
  });

  return { success: true, message: 'Email sent to ' + to };
}
