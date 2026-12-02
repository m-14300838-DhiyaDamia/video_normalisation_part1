// Normalisation Detective + Video Platform (Topic 6 Part 1) — Google Apps Script (Web App)
// Deploy: Extensions > Apps Script > paste this > Deploy > Manage deployments > Edit (pencil) > Version: New version > Deploy
// (Gunakan URL /exec yang SAMA. Tidak perlu tukar URL dalam laman web.)
//   Execute as: Me    Who has access: Anyone

// ---------- A. Game (Normalisation Detective) ----------
const TAB = 'Students T6P1';
const HEAD = ['Time', 'Matric', 'Name', 'Section', 'Avatar', 'XP', 'FirstTryOK', 'FirstTryTotal', 'Solved', 'Of', 'Rank'];

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(TAB);
  if (!sh) { sh = ss.insertSheet(TAB); sh.appendRow(HEAD); sh.setFrozenRows(1); }
  return sh;
}

// ---------- B. Video platform (rekod tontonan + kuiz) ----------
const VTAB = 'Video T6P1';
const VHEAD = ['Time', 'Matric', 'Name', 'Section', 'Content /6', 'Codes /4', 'Total /10', 'Watched %', 'Attempts', 'Verification code'];

function vsheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(VTAB);
  if (!sh) { sh = ss.insertSheet(VTAB); sh.appendRow(VHEAD); sh.setFrozenRows(1); }
  return sh;
}

function doPost(e) {
  const d = JSON.parse(e.postData.contents);
  if (d.action === 'video') return saveVideo_(d);
  if (d.action !== 'save') return ContentService.createTextOutput('ignored');
  const sh = sheet_(), data = sh.getDataRange().getValues();
  const row = [d.time, d.matric, d.name, d.section, d.avatar, d.xp, d.ok, d.total, d.solved, d.of, d.rank];
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][1]).toUpperCase() === String(d.matric).toUpperCase()) {
      sh.getRange(i + 1, 1, 1, row.length).setValues([row]);   // update the same student
      return ContentService.createTextOutput('updated');
    }
  }
  sh.appendRow(row);
  return ContentService.createTextOutput('saved');
}

function saveVideo_(d) {
  const sh = vsheet_(), data = sh.getDataRange().getValues();
  const row = [d.time, d.matric, d.name, d.section, d.k, d.r, d.total, d.w, d.att, d.code];
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][1]).toUpperCase() === String(d.matric).toUpperCase()) {
      sh.getRange(i + 1, 1, 1, row.length).setValues([row]);   // satu baris setiap pelajar (rekod terkini)
      return ContentService.createTextOutput('updated');
    }
  }
  sh.appendRow(row);
  return ContentService.createTextOutput('saved');
}

function doGet(e) {
  const a = e.parameter && e.parameter.action;
  if (a === 'vcheck') {   // laman web menyemak rekod sudah diterima
    const data = vsheet_().getDataRange().getValues().slice(1);
    const m = String(e.parameter.matric || '').toUpperCase(), c = String(e.parameter.code || '');
    const hit = data.some(r => String(r[1]).toUpperCase() === m && String(r[9]).slice(-c.length) === c);
    return ContentService.createTextOutput(JSON.stringify({ found: hit })).setMimeType(ContentService.MimeType.JSON);
  }
  if (a !== 'board') return ContentService.createTextOutput('ok');
  const data = sheet_().getDataRange().getValues().slice(1);
  const rows = data.map(r => ({ matric: r[1], name: r[2], section: r[3], avatar: r[4], xp: r[5], solved: r[8], of: r[9] }))
    .sort((a, b) => b.xp - a.xp);   // semua pelajar (tiada had 20)
  return ContentService.createTextOutput(JSON.stringify({ rows: rows })).setMimeType(ContentService.MimeType.JSON);
}
