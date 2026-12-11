/**
 * Game Tester Log — Google Sheets back end.
 *
 * Paste this whole file into Extensions > Apps Script of your Google Sheet,
 * run setup() once, then Deploy > New deployment > Web app
 * (Execute as: Me, Who has access: Anyone). Copy the web app URL into
 * SCRIPT_URL at the top of the script in index.html.
 */
const KEY = 'wild-trails-testers'; // must match KEY in index.html
const HEAD = ['Timestamp', 'Tester', 'Game', 'Type', 'Date', 'Month', 'Minutes', 'Hours', 'Description', 'Files'];
const FOLDER = 'Tester Log uploads';   // the Google Drive folder that attached files go in (made the first time)
const MAX_BYTES = 30 * 1024 * 1024;   // per report, all files together
const DEFAULT_GAMES = ['Wild Trails: Search & Rescue', 'Wild Rescue Vet & Zoo', 'Mine Your Business',
  'Wild Trails', 'The Grimsby Hotel', 'Game Night Vol. 1'];

/**
 * Run once from the Apps Script editor: makes the Log, Games and Summary tabs and the Drive folder for attached
 * files. Run it again after updating this code: it adds the Files column and asks for the Google Drive permission.
 */
function setup() {
  const ss = SpreadsheetApp.getActive();
  const log = ss.getSheetByName('Log') || ss.insertSheet('Log');
  if (log.getLastRow() === 0) {
    log.appendRow(HEAD);
    log.setFrozenRows(1);
    log.getRange('1:1').setFontWeight('bold');
    log.getRange('F:F').setNumberFormat('@');
  }
  filesHeader(log);
  uploadFolder();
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
  const links = saveFiles(d.files, clip(d.tester, 40), clip(d.game, 80), type);
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const log = SpreadsheetApp.getActive().getSheetByName('Log');
    filesHeader(log);
    log.appendRow([
      new Date(), safe(clip(d.tester, 40)), safe(clip(d.game, 80)), type, date, date.slice(0, 7),
      mins, mins === '' ? '' : Math.round(mins / 60 * 100) / 100, safe(clip(d.description, 4000)), links.join('\n')
    ]);
  } finally { lock.releaseLock(); }
  return out({ ok: true, files: links.length });
}

/** The Files column's heading (sheets made before files could be attached don't have it). */
function filesHeader(log) {
  const cell = log.getRange(1, HEAD.length);
  if (!cell.getValue()) cell.setValue(HEAD[HEAD.length - 1]).setFontWeight('bold');
}

/** The Drive folder for attached files (only Shawn can open it; the links in the sheet work for him). */
function uploadFolder() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('folderId');
  if (id) { try { return DriveApp.getFolderById(id); } catch (err) { /* deleted: make a new one */ } }
  const found = DriveApp.getFoldersByName(FOLDER);
  const folder = found.hasNext() ? found.next() : DriveApp.createFolder(FOLDER);
  props.setProperty('folderId', folder.getId());
  return folder;
}

/** Save the attached files ({name, type, data: base64}) in Drive; returns their links. */
function saveFiles(files, tester, game, type) {
  if (!Array.isArray(files) || !files.length) return [];
  const folder = uploadFolder();
  const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH-mm');
  const clean = v => String(v || '').replace(/[\\/:*?"<>|]+/g, ' ').trim();
  const links = [];
  let total = 0;
  for (const f of files.slice(0, 10)) {
    if (!f || typeof f.data !== 'string') continue;
    const bytes = Utilities.base64Decode(f.data);
    total += bytes.length;
    if (total > MAX_BYTES) break;
    const name = [stamp, clean(tester), clean(game), type, clean(f.name).slice(0, 120) || 'file'].filter(Boolean).join(' - ');
    const blob = Utilities.newBlob(bytes, String(f.type || 'application/octet-stream').slice(0, 100), name);
    links.push(folder.createFile(blob).getUrl());
  }
  return links;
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
    const rows = sh.getRange(start, 1, n - start + 1, 10).getValues()
      .filter(r => String(r[1]).trim().toLowerCase() === want).reverse().slice(0, 10)
      .map(r => ({ game: r[2], type: r[3], date: r[4] instanceof Date ? Utilities.formatDate(r[4], Session.getScriptTimeZone(), 'yyyy-MM-dd') : String(r[4]), minutes: r[6], description: r[8],
        files: String(r[9] || '').split('\n').filter(Boolean).length }));
    return out({ rows: rows });
  }
  return out({ ok: true });
}

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
