/**
 * Grade 7 TLE-ICT Term 2 Quiz - Google Sheet backend
 * Calinan National High School
 *
 * Setup:
 * 1. Open your Google Sheet > Extensions > Apps Script.
 * 2. Paste this whole file as Code.gs (replace what is there) and save.
 * 3. Deploy > Manage deployments > edit your existing deployment > Version: New version > Deploy.
 *    (Execute as: Me. Who has access: Anyone.) The /exec URL stays the same.
 */

var SHEET_NAME = 'TLE_ICT_T2_Responses';
var HEADERS = ['Timestamp', 'Name', 'Section', 'Score', 'Total', 'Seconds', 'Answers', 'Key', 'LRN', 'Status'];

// Only needed if this script was created at script.google.com (not from Extensions > Apps Script inside the Sheet).
// Paste the ID from your Sheet URL: https://docs.google.com/spreadsheets/d/<149ShWudyvc5SGdpAGXCX0TKJJd7HIDJA_XZyGCahAQw>/edit
var SPREADSHEET_ID = '';

// Teacher passcode for the item analysis. CHANGE THIS before deploying.
var TEACHER_PASSCODE = 'ict-teacher-2026';

function getSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet() ||
    (SPREADSHEET_ID ? SpreadsheetApp.openById(SPREADSHEET_ID) : null);
  if (!ss) throw new Error('Script is not linked to a Sheet. Set SPREADSHEET_ID in Code.gs.');
  var sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
  } else {
    if (!sh.getRange(1, 9).getValue()) sh.getRange(1, 9).setValue('LRN');
    if (!sh.getRange(1, 10).getValue()) sh.getRange(1, 10).setValue('Status');
  }
  return sh;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// Finds the sheet row (1-based) holding this LRN, or 0
function findLrnRow_(sh, lrn) {
  var last = sh.getLastRow();
  if (last < 2) return 0;
  var vals = sh.getRange(2, 9, last - 1, 2).getValues(); // LRN, Status
  for (var i = 0; i < vals.length; i++) {
    if (String(vals[i][0]).replace(/\D/g, '') === lrn) return i + 2;
  }
  return 0;
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    var p = JSON.parse(e.postData.contents);
    var lrn = String(p.lrn || '').replace(/\D/g, '');
    if (lrn.length !== 12) return json_({ ok: false, error: 'A 12-digit LRN is required' });
    var sh = getSheet_();
    var row = findLrnRow_(sh, lrn);

    // One attempt per LRN: the attempt is reserved when the learner presses Start
    if (p.action === 'start') {
      if (row) return json_({ ok: false, error: 'ALREADY_TAKEN' });
      var name = String(p.name || '').trim().substring(0, 60);
      if (!name) return json_({ ok: false, error: 'Name required' });
      sh.appendRow([new Date(), name, String(p.section || '-').substring(0, 40), '', 20, '', '', '', "'" + lrn, 'In progress']);
      return json_({ ok: true });
    }

    if (p.action === 'submit') {
      if (!row) return json_({ ok: false, error: 'No started attempt for this LRN' });
      if (String(sh.getRange(row, 10).getValue()) === 'Completed') return json_({ ok: false, error: 'ALREADY_COMPLETED' });
      sh.getRange(row, 1).setValue(new Date());
      sh.getRange(row, 4, 1, 5).setValues([[
        Number(p.score) || 0,
        Number(p.total) || 20,
        Number(p.seconds) || 0,
        String(p.answers || '').toUpperCase().substring(0, 40),
        String(p.key || '').toUpperCase().substring(0, 40)
      ]]);
      sh.getRange(row, 10).setValue('Completed');
      return json_({ ok: true });
    }
    return json_({ ok: false, error: 'Unknown action' });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

function doGet(e) {
  var action = (e && e.parameter && e.parameter.action) || '';
  try {
    var sh = getSheet_();
    if (action === 'check') {
      var lrn = String((e.parameter.lrn || '')).replace(/\D/g, '');
      return json_({ ok: true, taken: lrn.length === 12 && findLrnRow_(sh, lrn) > 0 });
    }
    var data = sh.getDataRange().getValues();
    data.shift(); // headers
    // Only completed attempts count (rows without a Status are older completed rows)
    data = data.filter(function (r) { return String(r[9] || '') !== 'In progress'; });
    if (action === 'leaderboard') return json_(leaderboard_(data));
    if (action === 'items') {
      if (String(e.parameter.key || '') !== TEACHER_PASSCODE) return json_({ ok: false, error: 'UNAUTHORIZED' });
      return json_(items_(data));
    }
    return json_({ ok: true, message: 'TLE-ICT Term 2 Quiz API' });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  }
}

// Best attempt per learner (same LRN; older rows without LRN use name + section), highest score then shortest time
function leaderboard_(rows) {
  var best = {};
  rows.forEach(function (r) {
    var lrn = String(r[8] || '').replace(/\D/g, '');
    var key = lrn || (String(r[1]).toLowerCase() + '|' + String(r[2]).toLowerCase());
    var cur = { name: r[1], lrn: lrn, section: r[2], score: r[3], total: r[4], seconds: r[5] };
    var b = best[key];
    if (!b || cur.score > b.score || (cur.score === b.score && cur.seconds < b.seconds)) best[key] = cur;
  });
  var list = Object.keys(best).map(function (k) { return best[k]; });
  list.sort(function (a, b) { return b.score - a.score || a.seconds - b.seconds; });
  return { ok: true, rows: list };
}

// Per-item correct count and answer-choice distribution (first attempt of each learner is NOT filtered; all attempts count)
function items_(rows) {
  var n = 20, items = [], sumScore = 0;
  for (var i = 0; i < n; i++) items.push({ item: i + 1, correct: 0, counts: { A: 0, B: 0, C: 0, D: 0 } });
  rows.forEach(function (r) {
    var ans = String(r[6] || ''), key = String(r[7] || '');
    sumScore += Number(r[3]) || 0;
    for (var i = 0; i < n; i++) {
      var a = ans.charAt(i);
      if (!a) continue;
      if (items[i].counts[a] !== undefined) items[i].counts[a]++;
      if (a === key.charAt(i)) items[i].correct++;
    }
  });
  return { ok: true, takers: rows.length, avgScore: rows.length ? sumScore / rows.length : 0, items: items };
}
