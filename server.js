const express = require('express');
const multer = require('multer');
const xlsx = require('xlsx');
const tls = require('tls');
const path = require('path');
const { URL } = require('url');

const app = express();
const upload = multer({ storage: multer.memoryStorage() });

app.use(express.static(path.join(__dirname, 'public')));

const DATA_START_COL = 1;  // Column B (index 1)
const DATA_END_COL   = 10; // Column K (index 10)
const URL_COL        = 8;  // Column I — Test URL
const EXPIRY_COL     = 10; // Column K — Expires On
const URL_CELL_IDX   = URL_COL - DATA_START_COL; // index within cells[] array

// Parse Excel buffer, return { headers: string[], rows: { cells, url, expiresOn }[] }
function parseExcel(buffer) {
  const workbook = xlsx.read(buffer, { type: 'buffer', cellHyperlinks: true, cellDates: false });
  const sheet = workbook.Sheets[workbook.SheetNames[0]];
  const range = xlsx.utils.decode_range(sheet['!ref']);

  // Headers from row 2 (0-indexed row 1), columns B–K
  const headers = [];
  for (let c = DATA_START_COL; c <= DATA_END_COL; c++) {
    const cell = sheet[xlsx.utils.encode_cell({ r: 1, c })];
    headers.push(cell ? String(cell.v) : '');
  }

  const rows = [];
  for (let r = 2; r <= range.e.r; r++) {
    const urlCell = sheet[xlsx.utils.encode_cell({ r, c: URL_COL })];
    if (!urlCell) continue;

    let url = (urlCell.l && urlCell.l.Target) ? urlCell.l.Target : String(urlCell.v || '');
    url = url.trim();
    if (!url) continue;
    if (!/^https?:\/\//i.test(url)) url = 'https://' + url;

    const cells = [];
    for (let c = DATA_START_COL; c <= DATA_END_COL; c++) {
      const cell = sheet[xlsx.utils.encode_cell({ r, c })];
      cells.push(cell ? String(cell.v || '') : '');
    }

    const expiryCell = sheet[xlsx.utils.encode_cell({ r, c: EXPIRY_COL })];
    const expiresOn = expiryCell ? String(expiryCell.v || '').trim() : '';

    rows.push({ cells, url, expiresOn });
  }

  return { headers, rows };
}

// Connect via TLS and return cert valid_to string
function getCertExpiry(hostname, port) {
  return new Promise((resolve, reject) => {
    const socket = tls.connect(
      { host: hostname, port, servername: hostname, rejectUnauthorized: false },
      () => {
        const cert = socket.getPeerCertificate();
        socket.destroy();
        cert && cert.valid_to ? resolve(cert.valid_to) : reject(new Error('No certificate returned'));
      }
    );
    socket.setTimeout(10000, () => { socket.destroy(); reject(new Error('Connection timed out')); });
    socket.on('error', reject);
  });
}

// YYYY-MM-DD in UTC (for date-only comparison)
function toDateStr(d) {
  if (!d || isNaN(d.getTime())) return null;
  return [
    d.getUTCFullYear(),
    String(d.getUTCMonth() + 1).padStart(2, '0'),
    String(d.getUTCDate()).padStart(2, '0'),
  ].join('-');
}

// "YYYY-MM-DD HH:MM:SS UTC" for display
function toDateTimeStr(d) {
  if (!d || isNaN(d.getTime())) return null;
  return `${toDateStr(d)} ${[
    String(d.getUTCHours()).padStart(2, '0'),
    String(d.getUTCMinutes()).padStart(2, '0'),
    String(d.getUTCSeconds()).padStart(2, '0'),
  ].join(':')} UTC`;
}

// Parse Excel date strings like "Sunday, October 25, 2026 at 6:59:59 PM"
function parseExcelDate(str) {
  if (!str) return null;
  const cleaned = str.replace(/^[A-Za-z]+,\s*/, '').replace(/\s+at\s+/i, ' ');
  const d = new Date(cleaned);
  return isNaN(d.getTime()) ? null : d;
}

// Run promise-returning tasks with bounded concurrency
async function runWithConcurrency(tasks, limit) {
  const results = [];
  let index = 0;
  async function worker() {
    while (index < tasks.length) {
      const i = index++;
      try { results[i] = { status: 'fulfilled', value: await tasks[i]() }; }
      catch (e) { results[i] = { status: 'rejected', reason: e }; }
    }
  }
  await Promise.all(Array.from({ length: Math.min(limit, tasks.length) }, worker));
  return results;
}

function escapeHtml(str) {
  return String(str || '')
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

// Generate standalone HTML report that mirrors the Excel layout
function generateHTMLReport(headers, results) {
  const now = new Date().toLocaleString();
  const total = results.length;
  const matches    = results.filter(r => r.status === 'Match').length;
  const mismatches = results.filter(r => r.status === 'Mismatch').length;
  const errors     = results.filter(r => r.status === 'Error').length;

  const thHtml = ['#', ...headers, 'Live Cert Expiry', 'Status']
    .map(h => `<th>${escapeHtml(h)}</th>`).join('');

  const tbodyHtml = results.map((r, i) => {
    const rc = r.status === 'Match' ? 'match' : r.status === 'Mismatch' ? 'mismatch' : 'error';

    const cellsHtml = r.cells.map((val, ci) => {
      if (ci === URL_CELL_IDX) {
        return `<td class="url-cell"><a href="${escapeHtml(r.url)}" target="_blank">${escapeHtml(val || r.url)}</a></td>`;
      }
      return `<td>${escapeHtml(val)}</td>`;
    }).join('');

    const certExpiry = r.liveCertExpiry || '—';
    const errNote = r.errorMessage
      ? `<div class="err-note">${escapeHtml(r.errorMessage)}</div>` : '';

    return `<tr class="${rc}">
      <td class="idx">${i + 1}</td>
      ${cellsHtml}
      <td>${escapeHtml(certExpiry)}${errNote}</td>
      <td><span class="badge ${rc}">${escapeHtml(r.status)}</span></td>
    </tr>`;
  }).join('');

  return `<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>SSL Certificate Report — ${escapeHtml(now)}</title>
<style>
  * { box-sizing: border-box; margin: 0; padding: 0; }
  body { font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif; background: #f5f6fa; color: #333; padding: 24px; }
  h1 { font-size: 1.5rem; margin-bottom: 4px; color: #1a1a2e; }
  .meta { color: #777; font-size: 0.82rem; margin-bottom: 18px; }
  .summary { display: flex; gap: 14px; margin-bottom: 20px; flex-wrap: wrap; }
  .stat { background: #fff; border-radius: 8px; padding: 12px 18px; box-shadow: 0 1px 4px rgba(0,0,0,.08); min-width: 110px; }
  .stat .num { font-size: 1.8rem; font-weight: 700; }
  .stat .lbl { font-size: 0.72rem; color: #888; text-transform: uppercase; letter-spacing: .05em; }
  .stat.tot .num { color: #2980b9; } .stat.m .num { color: #27ae60; }
  .stat.mm .num { color: #e74c3c; } .stat.er .num { color: #f39c12; }
  .tbl-wrap { overflow-x: auto; }
  table { border-collapse: collapse; background: #fff; font-size: 0.8rem; min-width: 100%; box-shadow: 0 2px 8px rgba(0,0,0,.07); }
  th { background: #1a1a2e; color: #fff; text-align: left; padding: 10px 10px; white-space: nowrap; position: sticky; top: 0; }
  td { padding: 8px 10px; border-bottom: 1px solid #eef0f4; vertical-align: top; word-break: break-word; max-width: 300px; }
  td.idx { white-space: nowrap; color: #999; font-size: 0.75rem; max-width: none; }
  td.url-cell { max-width: 260px; } td.url-cell a { color: #2980b9; text-decoration: none; word-break: break-all; }
  td.url-cell a:hover { text-decoration: underline; }
  tr:last-child td { border-bottom: none; }
  tr.match   { background: #f0fff4; } tr.match   td:first-child { border-left: 3px solid #27ae60; }
  tr.mismatch{ background: #fff5f5; } tr.mismatch td:first-child { border-left: 3px solid #e74c3c; }
  tr.error   { background: #fffbf0; } tr.error   td:first-child { border-left: 3px solid #f39c12; }
  .badge { display: inline-block; padding: 2px 9px; border-radius: 10px; font-size: 0.74rem; font-weight: 600; white-space: nowrap; }
  .badge.match    { background: #d4edda; color: #155724; }
  .badge.mismatch { background: #f8d7da; color: #721c24; }
  .badge.error    { background: #fff3cd; color: #856404; }
  .err-note { font-size: 0.72rem; color: #b08000; margin-top: 3px; }
</style>
</head>
<body>
<h1>SSL Certificate Expiry Report</h1>
<p class="meta">Generated: ${escapeHtml(now)}</p>
<div class="summary">
  <div class="stat tot"><div class="num">${total}</div><div class="lbl">Total</div></div>
  <div class="stat m"><div class="num">${matches}</div><div class="lbl">Match</div></div>
  <div class="stat mm"><div class="num">${mismatches}</div><div class="lbl">Mismatch</div></div>
  <div class="stat er"><div class="num">${errors}</div><div class="lbl">Error</div></div>
</div>
<div class="tbl-wrap">
<table>
  <thead><tr>${thHtml}</tr></thead>
  <tbody>${tbodyHtml}</tbody>
</table>
</div>
</body>
</html>`;
}

app.post('/check', upload.single('excel'), async (req, res) => {
  try {
    if (!req.file) return res.status(400).json({ error: 'No file uploaded' });

    const { headers, rows } = parseExcel(req.file.buffer);
    if (rows.length === 0) return res.status(400).json({ error: 'No URL rows found in the Excel file' });

    const tasks = rows.map(row => async () => {
      let parsedUrl;
      try { parsedUrl = new URL(row.url); }
      catch {
        return { cells: row.cells, url: row.url, liveCertExpiry: null,
          excelExpiresOn: row.expiresOn, status: 'Error', errorMessage: 'Invalid URL' };
      }

      const hostname = parsedUrl.hostname;
      const port = parsedUrl.port ? parseInt(parsedUrl.port) : 443;

      try {
        const validTo = await getCertExpiry(hostname, port);
        const certDate = new Date(validTo);
        const excelDate = parseExcelDate(row.expiresOn);
        const matched = toDateStr(certDate) && toDateStr(excelDate) && toDateStr(certDate) === toDateStr(excelDate);
        return {
          cells: row.cells, url: row.url,
          liveCertExpiry: toDateTimeStr(certDate) || validTo,
          excelExpiresOn: row.expiresOn,
          status: matched ? 'Match' : 'Mismatch',
          errorMessage: ''
        };
      } catch (err) {
        return { cells: row.cells, url: row.url, liveCertExpiry: null,
          excelExpiresOn: row.expiresOn, status: 'Error', errorMessage: err.message };
      }
    });

    const settled = await runWithConcurrency(tasks, 10);
    const results = settled.map(s => s.status === 'fulfilled' ? s.value : {
      cells: [], url: '', liveCertExpiry: null, excelExpiresOn: '',
      status: 'Error', errorMessage: s.reason ? s.reason.message : 'Unknown error'
    });

    const reportHtml = generateHTMLReport(headers, results);
    res.json({ results, reportHtml });
  } catch (err) {
    console.error(err);
    res.status(500).json({ error: err.message });
  }
});

const PORT = process.env.PORT || 3000;
app.listen(PORT, () => {
  console.log(`SSL Cert Checker running at http://localhost:${PORT}`);
});
