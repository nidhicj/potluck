/**
 * Baby shower backend (potluck + guest list).
 *
 * Uses TWO NEW tabs in your existing Potluck spreadsheet (created automatically):
 *   "BabyShower_Dishes"  and  "BabyShower_Guests".
 * The Diwali tab ("Dishes") is never touched.
 *
 * Setup: go to https://script.new (a separate, standalone script so the Diwali one keeps working),
 * paste this file, set SPREADSHEET_ID below (the long id in your sheet's URL between /d/ and /edit),
 * then Deploy → New deployment → Web app: Execute as Me, Who has access: Anyone.
 * Copy the /exec URL into SCRIPT_URL in index.html.
 *
 * Guest list: type the invited names into column B of "BabyShower_Guests" (leave the rest blank)
 * or let guests add themselves from the page. Blank status = "not responded".
 * Rules are the same as Diwali: no login, everyone can edit, it's on good faith.

 * D_id=AKfycbwKp0F0M5fKPfSc5Gx3k7-OBQ5pRjrSWkWYjbo7u6wrV0O7pEjvFw1EH3mO48iEaAan
 * SCRIPT_URL=https://script.google.com/macros/s/AKfycbwKp0F0M5fKPfSc5Gx3k7-OBQ5pRjrSWkWYjbo7u6wrV0O7pEjvFw1EH3mO48iEaAan/exec

 */

const SPREADSHEET_ID = '';   // paste your sheet id here (if this script is bound to the sheet, you can leave it empty)

const DISH_TAB = 'BabyShower_Dishes';
const GUEST_TAB = 'BabyShower_Guests';
const DISH_HEADERS = ['id', 'course', 'dish', 'couple', 'updated'];
const GUEST_HEADERS = ['id', 'name', 'status', 'updated'];
const COURSES = ['Starters', 'Mains', 'Sides', 'Dessert', 'Drinks'];
const STATUSES = ['confirmed', 'not possible', 'not responded'];

function ss_() {
  return SPREADSHEET_ID ? SpreadsheetApp.openById(SPREADSHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
}

function tab_(name, headers) {
  const ss = ss_();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(headers);
    sh.setFrozenRows(1);
  }
  return sh;
}

function dishes_() {
  const values = tab_(DISH_TAB, DISH_HEADERS).getDataRange().getValues();
  return values.slice(1)
    .filter(r => r[0] && r[2])
    .map(r => ({ id: String(r[0]), course: r[1], dish: r[2], couple: r[3] }));
}

function guests_() {
  const sh = tab_(GUEST_TAB, GUEST_HEADERS);
  const values = sh.getDataRange().getValues();
  const out = [];
  for (let i = 1; i < values.length; i++) {
    const r = values[i];
    if (!r[1]) continue;
    let id = String(r[0] || '');
    if (!id) {                                   // name typed straight into the sheet: give it an id
      id = Utilities.getUuid().slice(0, 8);
      sh.getRange(i + 1, 1).setValue(id);
    }
    const status = STATUSES.includes(r[2]) ? r[2] : 'not responded';
    out.push({ id: id, name: String(r[1]), status: status });
  }
  return out;
}

function all_() {
  return { ok: true, dishes: dishes_(), guests: guests_() };
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function clean_(s, max) {
  return String(s || '').replace(/\s+/g, ' ').trim().slice(0, max);
}

function doGet() {
  return json_(all_());
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const body = JSON.parse(e.postData.contents || '{}');
    const action = body.action;

    if (action === 'add' || action === 'edit') {
      const sh = tab_(DISH_TAB, DISH_HEADERS);
      const course = COURSES.includes(body.course) ? body.course : 'Mains';
      const dish = clean_(body.dish, 80);
      const couple = clean_(body.couple, 60);
      if (!dish || !couple) return json_({ ok: false, error: 'Dish and names are required.' });
      if (action === 'add') {
        sh.appendRow([Utilities.getUuid().slice(0, 8), course, dish, couple, new Date()]);
      } else {
        const row = findRow_(sh, body.id);
        if (!row) return json_({ ok: false, error: 'That dish was already removed.' });
        sh.getRange(row, 2, 1, 4).setValues([[course, dish, couple, new Date()]]);
      }
    } else if (action === 'delete') {
      const sh = tab_(DISH_TAB, DISH_HEADERS);
      const row = findRow_(sh, body.id);
      if (row) sh.deleteRow(row);

    } else if (action === 'guestStatus') {
      const sh = tab_(GUEST_TAB, GUEST_HEADERS);
      guests_();                                 // makes sure sheet-typed names have ids
      const row = findRow_(sh, body.id);
      if (!row) return json_({ ok: false, error: 'That guest was removed.' });
      const status = STATUSES.includes(body.status) ? body.status : 'not responded';
      sh.getRange(row, 3, 1, 2).setValues([[status, new Date()]]);
    } else if (action === 'guestAdd') {
      const sh = tab_(GUEST_TAB, GUEST_HEADERS);
      const name = clean_(body.name, 60);
      if (!name) return json_({ ok: false, error: 'Name is required.' });
      const status = STATUSES.includes(body.status) ? body.status : 'not responded';
      sh.appendRow([Utilities.getUuid().slice(0, 8), name, status, new Date()]);
    } else if (action === 'guestDelete') {
      const sh = tab_(GUEST_TAB, GUEST_HEADERS);
      guests_();
      const row = findRow_(sh, body.id);
      if (row) sh.deleteRow(row);
    } else {
      return json_({ ok: false, error: 'Unknown action.' });
    }
    return json_(all_());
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
