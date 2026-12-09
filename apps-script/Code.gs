/**
 * Secret Santa Roulette – Google Sheet backend (aihub08famrepo@gmail.com)
 * Run "setup" once, then Deploy → New deployment → Web app
 * (Execute as: Me, Who has access: Anyone).
 * To start a new draw: run "resetDraw", or clear rows 2+ of the Draws tab.
 */

const SHEET_PARTICIPANTS = 'Participants';
const SHEET_SETTINGS = 'Settings';
const SHEET_DRAWS = 'Draws';

const SHEET_ID = '1DB7lljIzSHqIZuRFxptPEs9oQzDOVADz01xJhkQZvJU'; // "Secret Santa 2026" Google Sheet
function ss_() { return SpreadsheetApp.openById(SHEET_ID); }

/** Creates the three tabs if they don't exist yet. Safe to run again. */
function setup() {
  const ss = ss_();
  let p = ss.getSheetByName(SHEET_PARTICIPANTS);
  if (!p) {
    p = ss.insertSheet(SHEET_PARTICIPANTS);
    p.getRange('A1').setValue('Name').setFontWeight('bold');
    p.getRange('B1').setValue('← Type one participant per row in column A, starting at A2').setFontColor('#888888');
  }
  let s = ss.getSheetByName(SHEET_SETTINGS);
  if (!s) {
    s = ss.insertSheet(SHEET_SETTINGS);
    s.getRange('A1:B3').setValues([['Setting', 'Value'], ['Budget', ''], ['Exchange date', '']]);
    s.getRange('A1:B1').setFontWeight('bold');
    s.getRange('B3').setNumberFormat('yyyy-mm-dd');
  }
  let d = ss.getSheetByName(SHEET_DRAWS);
  if (!d) {
    d = ss.insertSheet(SHEET_DRAWS);
    d.getRange('A1:D1').setValues([['Giver', 'Recipient', 'Device (hashed)', 'Time']]).setFontWeight('bold');
  }
  const blank = ss.getSheetByName('Sheet1');
  if (blank && blank.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(blank);
  ss.setActiveSheet(p);
}

function resetDraw() {
  const d = ss_().getSheetByName(SHEET_DRAWS);
  if (d && d.getLastRow() > 1) d.getRange(2, 1, d.getLastRow() - 1, 4).clearContent();
}

/* ---------- data helpers ---------- */
function key_(name) { return String(name).trim().toLowerCase(); }

function participants_() {
  const p = ss_().getSheetByName(SHEET_PARTICIPANTS);
  if (!p || p.getLastRow() < 2) return [];
  return p.getRange(2, 1, p.getLastRow() - 1, 1).getValues()
    .map(r => String(r[0]).trim()).filter(Boolean);
}

function settings_() {
  const s = ss_().getSheetByName(SHEET_SETTINGS);
  const out = {budget: '', date: ''};
  if (!s) return out;
  s.getDataRange().getValues().forEach(([k, v]) => {
    const label = String(k).trim().toLowerCase();
    if (label === 'budget') out.budget = String(v || '');
    if (label === 'exchange date') {
      out.date = v instanceof Date
        ? Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd')
        : String(v || '');
    }
  });
  return out;
}

function draws_() {
  const d = ss_().getSheetByName(SHEET_DRAWS);
  if (!d || d.getLastRow() < 2) return [];
  return d.getRange(2, 1, d.getLastRow() - 1, 3).getValues()
    .filter(r => r[0])
    .map(r => ({giver: String(r[0]), recipient: String(r[1]), pin: String(r[2])}));
}

function hash_(pin) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, 'santa:' + pin);
  return bytes.map(b => ('0' + (b & 255).toString(16)).slice(-2)).join('');
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/* ---------- public status: who is done (never who got whom) ---------- */
function status_() {
  const names = participants_();
  const done = draws_().map(r => r.giver);
  return {ok: true, participants: names, done: done, settings: settings_()};
}

function doGet() {
  return json_(status_());
}

function doPost(e) {
  let body = {};
  try { body = JSON.parse(e.postData.contents); } catch (err) {}
  if (body.action === 'spin') return json_(spin_(body.name, body.pin));
  if (body.action === 'view') return json_(view_(body.name, body.pin));
  return json_(status_());
}

/* ---------- draw a recipient (locked so two people can't get the same name) ---------- */
function spin_(name, pin) {
  pin = String(pin || '').trim();
  if (pin.length < 8) return {ok: false, error: 'Please refresh the page and try again.'};
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return {ok: false, error: 'Lots of people are spinning right now. Please try again.'};
  try {
    const names = participants_();
    const me = names.find(n => key_(n) === key_(name));
    if (!me) return {ok: false, error: 'That name is not on the list.'};
    const draws = draws_();
    const mine = draws.find(r => key_(r.giver) === key_(me));
    if (mine) {
      if (mine.pin === hash_(pin)) return {ok: true, giver: me, recipient: mine.recipient, already: true};
      return {ok: false, error: me + ' has already spun. Only the phone that spun can see the match.'};
    }
    const givenTo = new Set(draws.map(r => key_(r.recipient)));
    const doneGivers = new Set(draws.map(r => key_(r.giver)));
    const givers = names.filter(n => !doneGivers.has(key_(n)));
    const pool = names.filter(n => !givenTo.has(key_(n)));
    let candidates = pool.filter(n => key_(n) !== key_(me));
    // With two people left, make sure the last person isn't left with only themself.
    if (givers.length === 2) {
      const other = givers.find(n => key_(n) !== key_(me));
      if (candidates.some(n => key_(n) === key_(other))) candidates = [other];
    }
    if (!candidates.length) return {ok: false, error: 'No names left to draw. Ask the organiser to reset the draw.'};
    const recipient = candidates[Math.floor(Math.random() * candidates.length)];
    ss_().getSheetByName(SHEET_DRAWS)
      .appendRow([me, recipient, hash_(pin), new Date()]);
    SpreadsheetApp.flush();
    return {ok: true, giver: me, recipient: recipient};
  } finally {
    lock.releaseLock();
  }
}

function view_(name, pin) {
  const mine = draws_().find(r => key_(r.giver) === key_(name));
  if (!mine) return {ok: false, error: 'You haven’t spun yet.'};
  if (mine.pin !== hash_(String(pin || '').trim())) return {ok: false, error: 'Only the phone that spun for this name can see the match.'};
  return {ok: true, giver: mine.giver, recipient: mine.recipient};
}
