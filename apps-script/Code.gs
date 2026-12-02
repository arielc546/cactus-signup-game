/**
 * Cactus Capital · משחק המשקיעים הגדול
 * Google Sheet receiver. Bound script: in the sheet, Extensions → Apps Script.
 * @OnlyCurrentDoc  (limits access to this one sheet)
 * Deploy → New deployment → Web app → Execute as: Me, Who has access: Anyone.
 *
 * POST (from the game): one JSON object per event (signup / result / abandoned / test).
 *   Rows are keyed by play_id: signup creates the row, result fills in score + interests.
 * GET ?top=1 : shared leaderboard (first name + last initial, score). No phones or emails.
 */

const HEADERS = ['זמן', 'שם', 'טלפון', 'אימייל', 'שנה', 'ניקוד', 'אנליסט', 'רעיון', 'עדכונים', 'לא ליצור קשר', 'סטטוס', 'מכשיר', 'play_id'];
const COL = Object.fromEntries(HEADERS.map((h, i) => [h, i + 1]));

function sheet_() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
  const first = sh.getRange(1, 1, 1, HEADERS.length).getValues()[0];
  if (first.join('|') !== HEADERS.join('|')) {
    sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.setRightToLeft(true);
  }
  return sh;
}

function findRow_(sh, playId) {
  if (!playId || sh.getLastRow() < 2) return 0;
  const ids = sh.getRange(2, COL.play_id, sh.getLastRow() - 1, 1).getValues();
  for (let i = ids.length - 1; i >= 0; i--) if (String(ids[i][0]) === String(playId)) return i + 2;
  return 0;
}

const yes = v => (v === true || v === 'true') ? '✓' : '';

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    let p = {};
    try { p = JSON.parse(e.postData.contents); } catch (_) { p = e.parameter || {}; }
    const sh = sheet_();
    let row = findRow_(sh, p.play_id);
    if (!row) {
      row = sh.getLastRow() + 1;
      sh.getRange(row, COL['זמן']).setValue(new Date(p.played_at || p.finished_at || Date.now()));
      sh.getRange(row, COL.play_id).setValue(p.play_id || '');
    }
    const set = (h, v) => { if (v !== undefined && v !== null && v !== '') sh.getRange(row, COL[h]).setValue(v); };
    set('שם', p.full_name);
    if (p.phone) sh.getRange(row, COL['טלפון']).setNumberFormat('@').setValue(String(p.phone));
    set('אימייל', p.email);
    set('שנה', p.year);
    set('מכשיר', p.device);
    if (p.event === 'signup') set('סטטוס', 'נרשם');
    if (p.event === 'test') set('סטטוס', 'בדיקה');
    if (p.event === 'result' || p.event === 'abandoned') {
      const best = Number(p.best_score != null ? p.best_score : p.score) || 0;
      const prev = Number(sh.getRange(row, COL['ניקוד']).getValue()) || 0;
      sh.getRange(row, COL['ניקוד']).setValue(Math.max(best, prev));
      sh.getRange(row, COL['סטטוס']).setValue(p.event === 'result' ? 'סיים' : 'עזב באמצע');
      if (p.event === 'result') {
        sh.getRange(row, COL['אנליסט']).setValue(yes(p.interest_analyst));
        sh.getRange(row, COL['רעיון']).setValue(yes(p.interest_idea));
        sh.getRange(row, COL['עדכונים']).setValue(yes(p.interest_updates));
        sh.getRange(row, COL['לא ליצור קשר']).setValue(yes(p.no_contact));
      }
    }
    return json_({ ok: true });
  } finally {
    lock.releaseLock();
  }
}

function doGet(e) {
  const sh = sheet_();
  const n = sh.getLastRow() - 1;
  if (n < 1) return json_({ top: [], plays: 0 });
  const rows = sh.getRange(2, 1, n, HEADERS.length).getValues();
  const top = rows
    .filter(r => r[COL['סטטוס'] - 1] !== 'בדיקה' && Number(r[COL['ניקוד'] - 1]) > 0)
    .map(r => {
      const parts = String(r[COL['שם'] - 1]).trim().split(/\s+/);
      const name = parts[0] + (parts[1] ? ' ' + parts[1][0] + '.' : '');
      return { play_id: String(r[COL.play_id - 1]), name, score: Number(r[COL['ניקוד'] - 1]) };
    })
    .sort((a, b) => b.score - a.score)
    .slice(0, 50);
  return json_({ top, plays: rows.filter(r => r[COL['סטטוס'] - 1] !== 'בדיקה').length });
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
