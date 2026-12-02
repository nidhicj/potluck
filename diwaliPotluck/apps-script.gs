/**
 * Potluck backend — paste this into the Google Sheet's Apps Script editor
 * (Extensions → Apps Script), then Deploy → New deployment → Web app:
 *   Execute as: Me      Who has access: Anyone
 * Copy the web app URL into SCRIPT_URL in index.html.
 *
 * Entries live in a tab called "Dishes" (created automatically).
 * You can edit or delete rows in the Sheet directly; the page picks it up on refresh.
 */

const SHEET_NAME = 'Dishes';
const HEADERS = ['id', 'course', 'dish', 'couple', 'updated'];
const COURSES = ['Starters', 'Mains', 'Sides', 'Dessert', 'Drinks'];

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
  }
  return sh;
}

function readAll_() {
  const values = sheet_().getDataRange().getValues();
  return values.slice(1)
    .filter(r => r[0] && r[2])
    .map(r => ({ id: String(r[0]), course: r[1], dish: r[2], couple: r[3] }));
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function clean_(s, max) {
  return String(s || '').replace(/\s+/g, ' ').trim().slice(0, max);
}

function doGet() {
  return json_({ ok: true, dishes: readAll_() });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const body = JSON.parse(e.postData.contents || '{}');
    const sh = sheet_();
    const action = body.action;

    if (action === 'add' || action === 'edit') {
      const course = COURSES.includes(body.course) ? body.course : 'Mains';
      const dish = clean_(body.dish, 80);
      const couple = clean_(body.couple, 60);
      if (!dish || !couple) return json_({ ok: false, error: 'Dish and names are required.' });

      if (action === 'add') {
        const id = Utilities.getUuid().slice(0, 8);
        sh.appendRow([id, course, dish, couple, new Date()]);
      } else {
        const row = findRow_(sh, body.id);
        if (!row) return json_({ ok: false, error: 'That dish was already removed.' });
        sh.getRange(row, 2, 1, 4).setValues([[course, dish, couple, new Date()]]);
      }
    } else if (action === 'delete') {
      const row = findRow_(sh, body.id);
      if (row) sh.deleteRow(row);
    } else {
      return json_({ ok: false, error: 'Unknown action.' });
    }
    return json_({ ok: true, dishes: readAll_() });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function findRow_(sh, id) {
  const ids = sh.getRange(1, 1, sh.getLastRow(), 1).getValues();
  for (let i = 1; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return i + 1;
  return 0;
}
