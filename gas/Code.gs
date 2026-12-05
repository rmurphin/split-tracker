/**
 * Gains Gang: the script behind the app.
 *
 * The app sends a person's link code; this script answers with everyone's lifts and weigh-ins,
 * and saves new entries for that person only. Each person can delete only their own entries.
 *
 * Tabs:  People (Key, Name, Code) · Lifts · Weigh-ins · Plan (the edited workout plan, made by the app)
 * Menu:  Gains Gang → Set up tabs / Make link codes for anyone missing one / Show personal links
 */

const APP_URL = 'https://rmurphin.github.io/split-tracker/';
const TAB = { people: 'People', logs: 'Lifts', weighins: 'Weigh-ins' };
const HEAD = {
  people: ['Key', 'Name', 'Code', 'Personal link'],
  logs: ['ID', 'Person', 'Date', 'Day', 'Exercise', 'Weight (lb)', 'Reps', 'Saved at'],
  weighins: ['ID', 'Person', 'Date', 'Weight (lb)', 'Saved at'],
};
const PEOPLE = [['riley', 'Riley'], ['trey', 'Trey'], ['camden', 'Camden']];
const DAYS = ['Mon', 'Tue', 'Wed', 'Thu', 'Fri'];
// Who can change the workout plan from the app. Take a key out to stop that person editing.
const PLAN_EDITORS = ['riley', 'trey', 'camden'];

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Gains Gang')
    .addItem('Set up tabs', 'setup')
    .addItem('Make link codes for anyone missing one', 'makeCodes')
    .addToUi();
}

// ---------- setup ----------
function setup() {
  const ss = SpreadsheetApp.getActive();
  Object.keys(TAB).forEach(k => {
    let sh = ss.getSheetByName(TAB[k]);
    if (!sh) sh = ss.insertSheet(TAB[k]);
    sh.getRange(1, 1, 1, HEAD[k].length).setValues([HEAD[k]]).setFontWeight('bold').setBackground('#151A20').setFontColor('#FFFFFF');
    sh.setFrozenRows(1);
    if (k !== 'people') sh.getRange('C:C').setNumberFormat('@'); // dates stay as plain text, e.g. 2026-11-24
  });
  const ppl = ss.getSheetByName(TAB.people);
  const have = ppl.getLastRow() > 1 ? ppl.getRange(2, 1, ppl.getLastRow() - 1, 1).getValues().map(r => r[0]) : [];
  PEOPLE.forEach(p => { if (have.indexOf(p[0]) < 0) ppl.appendRow([p[0], p[1], '', '']); });
  const first = ss.getSheets()[0];
  if (first.getName() === 'Sheet1' && first.getLastRow() === 0) ss.deleteSheet(first);
  makeCodes();
}

function makeCodes() {
  const sh = SpreadsheetApp.getActive().getSheetByName(TAB.people);
  const n = sh.getLastRow() - 1;
  if (n < 1) return;
  const rows = sh.getRange(2, 1, n, 4).getValues();
  rows.forEach(r => {
    if (!r[0]) return;
    if (!String(r[2]).trim()) r[2] = Utilities.getUuid().replace(/-/g, '').slice(0, 10);
    r[3] = APP_URL + '?u=' + r[2];
  });
  sh.getRange(2, 1, n, 4).setValues(rows);
}

// ---------- reading ----------
function sheet_(k) { return SpreadsheetApp.getActive().getSheetByName(TAB[k]); }

function whoIs_(code) {
  code = String(code || '').trim();
  if (code.length < 6) return null;
  const sh = sheet_('people');
  const n = sh.getLastRow() - 1;
  if (n < 1) return null;
  const hit = sh.getRange(2, 1, n, 3).getValues().find(r => r[0] && String(r[2]).trim() === code);
  return hit ? String(hit[0]).trim() : null;
}

function dateText_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  return String(v).trim();
}

function readAll_(k) {
  const sh = sheet_(k);
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  const w = HEAD[k].length;
  return sh.getRange(2, 1, n, w).getValues().filter(r => r[0] && r[1]).map(r => k === 'logs'
    ? { id: String(r[0]), person: String(r[1]), date: dateText_(r[2]), day: String(r[3]), ex: String(r[4]), weight: Number(r[5]), reps: r[6] === '' ? null : Number(r[6]), at: Number(r[7]) || 0 }
    : { id: String(r[0]), person: String(r[1]), date: dateText_(r[2]), weight: Number(r[3]), at: Number(r[4]) || 0 });
}

// ---------- web app ----------
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function doGet(e) {
  const me = whoIs_(e && e.parameter && e.parameter.u);
  if (!me) return out_({ error: 'bad_code' });
  return out_({ me: me, logs: readAll_('logs'), weighins: readAll_('weighins'), plan: readPlan_(), planEditor: PLAN_EDITORS.indexOf(me) >= 0 });
}

function doPost(e) {
  let body;
  try { body = JSON.parse(e.postData.contents); } catch (err) { return out_({ error: 'bad_request' }); }
  const me = whoIs_(body.u);
  if (!me) return out_({ error: 'bad_code' });
  const k = body.kind;
  if (body.action === 'plan') return out_(savePlan_(me, body.plan));
  if (k !== 'logs' && k !== 'weighins') return out_({ error: 'bad_request' });
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    if (body.action === 'add') return out_(add_(k, me, body.rows));
    if (body.action === 'delete') return out_(del_(k, me, String(body.id || '')));
    return out_({ error: 'bad_request' });
  } finally { lock.releaseLock(); }
}

function clean_(k, me, r) {
  if (!r || typeof r !== 'object') return null;
  const date = String(r.date || '');
  const weight = Number(r.weight);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date) || !isFinite(weight) || weight < 0 || weight > 1000) return null;
  const id = Utilities.getUuid().replace(/-/g, '').slice(0, 16);
  const at = Date.now();
  if (k === 'weighins') {
    if (weight < 50 || weight > 600) return null;
    return { id: id, person: me, date: date, weight: Math.round(weight * 10) / 10, at: at };
  }
  const ex = String(r.ex || '').trim().slice(0, 80);
  const day = DAYS.indexOf(r.day) >= 0 ? r.day : '';
  const reps = r.reps === null || r.reps === undefined || r.reps === '' ? null : Number(r.reps);
  if (!ex || (reps !== null && (!isFinite(reps) || reps < 0 || reps > 200 || Math.round(reps) !== reps))) return null;
  return { id: id, person: me, date: date, day: day, ex: ex, weight: weight, reps: reps, at: at };
}

function add_(k, me, rows) {
  if (!Array.isArray(rows) || !rows.length || rows.length > 30) return { error: 'bad_request' };
  const clean = rows.map(r => clean_(k, me, r));
  if (clean.some(r => !r)) return { error: 'bad_request', message: 'Check the numbers and try again.' };
  const vals = clean.map(r => k === 'logs'
    ? [r.id, r.person, r.date, r.day, r.ex, r.weight, r.reps === null ? '' : r.reps, r.at]
    : [r.id, r.person, r.date, r.weight, r.at]);
  const sh = sheet_(k);
  sh.getRange(sh.getLastRow() + 1, 1, vals.length, vals[0].length).setValues(vals);
  return { rows: clean };
}

function del_(k, me, id) {
  const sh = sheet_(k);
  const n = sh.getLastRow() - 1;
  if (!id || n < 1) return { error: 'not_found' };
  const ids = sh.getRange(2, 1, n, 2).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === id) {
      if (String(ids[i][1]) !== me) return { error: 'not_allowed' };
      sh.deleteRow(i + 2);
      return { ok: true };
    }
  }
  return { error: 'not_found' };
}

// ---------- workout plan ----------
// The whole plan is kept as JSON in cell A2 of the Plan tab. Empty means the app uses its built-in plan.
function planSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName('Plan');
  if (!sh) {
    sh = ss.insertSheet('Plan');
    sh.getRange(1, 1, 1, 3).setValues([['Plan (made by the app, don\'t edit by hand)', 'Changed by', 'Changed at']]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

function readPlan_() {
  const sh = SpreadsheetApp.getActive().getSheetByName('Plan');
  if (!sh || sh.getLastRow() < 2) return null;
  try { return JSON.parse(String(sh.getRange(2, 1, 1, 1).getValues()[0][0] || 'null')); } catch (err) { return null; }
}

function str_(v, n) { return String(v == null ? '' : v).trim().slice(0, n); }

function cleanPlan_(p) {
  if (!p || typeof p !== 'object' || !p.days) return null;
  const out = { v: 1, days: {} };
  for (let i = 0; i < DAYS.length; i++) {
    const d = p.days[DAYS[i]];
    if (!d || !Array.isArray(d.lifts) || !Array.isArray(d.core) || !d.lifts.length || d.lifts.length > 12 || d.core.length > 8) return null;
    const item = (x, nameKey) => {
      const sets = Number(x && x.sets);
      const name = str_(x && x[nameKey], 80);
      if (!name || !(sets >= 1 && sets <= 10) || Math.round(sets) !== sets || !str_(x.reps, 20)) return null;
      const o = { sets: sets, reps: str_(x.reps, 20), how: str_(x.how, 400) };
      o[nameKey] = name;
      return o;
    };
    const lifts = d.lifts.map(x => item(x, 'ex')), core = d.core.map(x => item(x, 'name'));
    if (lifts.some(x => !x) || core.some(x => !x) || !str_(d.focus, 40)) return null;
    out.days[DAYS[i]] = { kind: d.kind === 'lo' ? 'lo' : 'up', side: str_(d.side, 20), focus: str_(d.focus, 40), note: str_(d.note, 80),
      coreMin: Math.min(30, Math.max(1, Number(d.coreMin) || 6)), lifts: lifts, core: core };
  }
  return out;
}

function savePlan_(me, plan) {
  if (PLAN_EDITORS.indexOf(me) < 0) return { error: 'not_allowed' };
  const clean = cleanPlan_(plan);
  if (!clean) return { error: 'bad_request', message: 'Check the plan and try again.' };
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try { planSheet_().getRange(2, 1, 1, 3).setValues([[JSON.stringify(clean), me, new Date()]]); }
  finally { lock.releaseLock(); }
  return { plan: clean };
}
