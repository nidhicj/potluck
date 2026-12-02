/**
 * Potluck backend: Diwali + Baby shower in ONE script (one Apps Script project can only have one doGet/doPost).
 *
 * Paste this as the ONLY file in the sheet's Apps Script project (Extensions → Apps Script),
 * i.e. replace Code.gs and delete the separate "babyshower.gs" file. Then
 * Deploy → Manage deployments → ✏️ → Version: New version → Deploy (do this for the Diwali AND baby shower deployments).
 *
 * Routing:
 *   - Diwali page sends nothing extra  → tab "Dishes"      (exactly as before)
 *   - Baby shower page sends event=babyshower → tabs "BabyShower_Dishes" and "BabyShower_Guests" (auto-created)
 *
 * Baby shower guest list: type invited names into column B of "BabyShower_Guests" (rest blank), or add from the page.
 * Blank status = "not responded". No login; everyone can edit, on good faith.
 */

const COURSES = ['Starters', 'Mains', 'Sides', 'Dessert', 'Drinks'];
const STATUSES = ['confirmed', 'not possible', 'not responded'];

const DIWALI = { tab: 'Dishes', headers: ['id', 'course', 'dish', 'couple', 'updated'] };
const BS_DISHES = { tab: 'BabyShower_Dishes', headers: ['id', 'course', 'dish', 'couple', 'updated'] };
const BS_GUESTS = { tab: 'BabyShower_Guests', headers: ['id', 'name', 'status', 'updated'] };

function tab_(def) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(def.tab);
  if (!sh) {
    sh = ss.insertSheet(def.tab);
    sh.appendRow(def.headers);
    sh.setFrozenRows(1);
  }
  return sh;
}

function dishes_(def) {
  return tab_(def).getDataRange().getValues().slice(1)
    .filter(r => r[0] && r[2])
    .map(r => ({ id: String(r[0]), course: r[1], dish: r[2], couple: r[3] }));
}

function guests_() {
  const sh = tab_(BS_GUESTS);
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
    out.push({ id: id, name: String(r[1]), status: STATUSES.includes(r[2]) ? r[2] : 'not responded' });
  }
  return out;
}

function state_(event) {
  return event === 'babyshower'
    ? { ok: true, dishes: dishes_(BS_DISHES), guests: guests_() }
    : { ok: true, dishes: dishes_(DIWALI) };
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function clean_(s, max) {
  return String(s || '').replace(/\s+/g, ' ').trim().slice(0, max);
}

function findRow_(sh, id) {
  const ids = sh.getRange(1, 1, sh.getLastRow(), 1).getValues();
  for (let i = 1; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return i + 1;
  return 0;
}

function doGet(e) {
  return json_(state_(e && e.parameter && e.parameter.event));
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const body = JSON.parse(e.postData.contents || '{}');
    const event = body.event === 'babyshower' ? 'babyshower' : 'diwali';
    const action = body.action;
    const dishDef = event === 'babyshower' ? BS_DISHES : DIWALI;

    if (action === 'add' || action === 'edit') {
      const sh = tab_(dishDef);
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
      const sh = tab_(dishDef);
      const row = findRow_(sh, body.id);
      if (row) sh.deleteRow(row);

    } else if (event === 'babyshower' && action === 'guestAdd') {
      const name = clean_(body.name, 60);
      if (!name) return json_({ ok: false, error: 'Name is required.' });
      const status = STATUSES.includes(body.status) ? body.status : 'not responded';
      tab_(BS_GUESTS).appendRow([Utilities.getUuid().slice(0, 8), name, status, new Date()]);
    } else if (event === 'babyshower' && action === 'guestStatus') {
      const sh = tab_(BS_GUESTS);
      guests_();                                 // make sure sheet-typed names have ids
      const row = findRow_(sh, body.id);
      if (!row) return json_({ ok: false, error: 'That guest was removed.' });
      const status = STATUSES.includes(body.status) ? body.status : 'not responded';
      sh.getRange(row, 3, 1, 2).setValues([[status, new Date()]]);
    } else if (event === 'babyshower' && action === 'guestDelete') {
      const sh = tab_(BS_GUESTS);
      guests_();
      const row = findRow_(sh, body.id);
      if (row) sh.deleteRow(row);
    } else {
      return json_({ ok: false, error: 'Unknown action.' });
    }
    return json_(state_(event));
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}
