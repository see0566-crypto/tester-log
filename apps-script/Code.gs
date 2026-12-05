/**
 * Game Tester Log — Google Sheets back end.
 *
 * Paste this whole file into Extensions > Apps Script of your Google Sheet,
 * run setup() once, then Deploy > New deployment > Web app
 * (Execute as: Me, Who has access: Anyone). Copy the web app URL into
 * SCRIPT_URL at the top of the script in index.html.
 */
const KEY = 'wild-trails-testers'; // must match KEY in index.html
const HEAD = ['Timestamp', 'Tester', 'Game', 'Type', 'Date', 'Month', 'Minutes', 'Hours', 'Description'];
const DEFAULT_GAMES = ['Wild Trails: Search & Rescue', 'Wild Rescue Vet & Zoo', 'Mine Your Business',
  'Wild Trails', 'The Grimsby Hotel', 'Game Night Vol. 1'];

/** Run once from the Apps Script editor: makes the Log, Games and Summary tabs. */
function setup() {
  const ss = SpreadsheetApp.getActive();
  const log = ss.getSheetByName('Log') || ss.insertSheet('Log');
  if (log.getLastRow() === 0) {
    log.appendRow(HEAD);
    log.setFrozenRows(1);
    log.getRange('1:1').setFontWeight('bold');
    log.getRange('F:F').setNumberFormat('@');
  }
  const games = ss.getSheetByName('Games') || ss.insertSheet('Games');
  if (games.getLastRow() === 0) {
    games.getRange(1, 1).setValue('Games (edit this list; testers pick from it)').setFontWeight('bold');
    games.getRange(2, 1, DEFAULT_GAMES.length, 1).setValues(DEFAULT_GAMES.map(g => [g]));
  }
  const sum = ss.getSheetByName('Summary') || ss.insertSheet('Summary');
  sum.clear();
  sum.getRange('A1').setValue('Hours by tester and month').setFontWeight('bold');
  sum.getRange('A2').setFormula("=IFERROR(QUERY(Log!A1:I,\"select B, sum(H) where D = 'Time' group by B pivot F\",1),\"No time logged yet\")");
  sum.getRange('A20').setValue('Defects and enhancements by tester').setFontWeight('bold');
  sum.getRange('A21').setFormula("=IFERROR(QUERY(Log!A1:I,\"select B, count(A) where D <> 'Time' and D <> '' group by B pivot D\",1),\"Nothing reported yet\")");
}

function doPost(e) {
  let d;
  try { d = JSON.parse(e.postData.contents); } catch (err) { return out({ ok: false }); }
  if (d.key !== KEY) return out({ ok: false });
  const clip = (v, n) => String(v == null ? '' : v).slice(0, n);
  const type = ['Time', 'Defect', 'Enhancement'].indexOf(d.type) >= 0 ? d.type : 'Defect';
  const date = /^\d{4}-\d{2}-\d{2}$/.test(d.date) ? d.date : Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const mins = type === 'Time' ? Math.max(0, Math.min(1440, Math.round(Number(d.minutes) || 0))) : '';
  // a leading = + - @ would make Sheets treat text as a formula
  const safe = v => /^[=+\-@]/.test(v) ? "'" + v : v;
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    SpreadsheetApp.getActive().getSheetByName('Log').appendRow([
      new Date(), safe(clip(d.tester, 40)), safe(clip(d.game, 80)), type, date, date.slice(0, 7),
      mins, mins === '' ? '' : Math.round(mins / 60 * 100) / 100, safe(clip(d.description, 4000))
    ]);
  } finally { lock.releaseLock(); }
  return out({ ok: true });
}

function doGet(e) {
  const p = e.parameter || {};
  if (p.key !== KEY) return out({ ok: false });
  const ss = SpreadsheetApp.getActive();
  if (p.action === 'games') {
    const sh = ss.getSheetByName('Games');
    const list = sh && sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().map(r => String(r[0]).trim()).filter(Boolean) : [];
    return out({ games: list.length ? list : DEFAULT_GAMES });
  }
  if (p.action === 'recent' && p.tester) {
    const sh = ss.getSheetByName('Log'), n = sh.getLastRow();
    if (n < 2) return out({ rows: [] });
    const want = String(p.tester).trim().toLowerCase();
    const start = Math.max(2, n - 500);
    const rows = sh.getRange(start, 1, n - start + 1, 9).getValues()
      .filter(r => String(r[1]).trim().toLowerCase() === want).reverse().slice(0, 10)
      .map(r => ({ game: r[2], type: r[3], date: r[4] instanceof Date ? Utilities.formatDate(r[4], Session.getScriptTimeZone(), 'yyyy-MM-dd') : String(r[4]), minutes: r[6], description: r[8] }));
    return out({ rows: rows });
  }
  return out({ ok: true });
}

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
