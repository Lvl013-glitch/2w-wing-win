/**
 * SALE CHART & KPI back end (Google Apps Script, bound to the Google Sheet "MCS Chart DB").
 * Deploy: Deploy > Manage deployments > edit > New version (Execute as: Me · Who has access: Anyone).
 * Sign-in: Username + 6-digit PIN (sheet "Users", PINs stored as salted SHA-256 only).
 * Roles: member (view), admin (edit plan, KPI key-in, scoring rules), owner (everything + back office + users).
 */

const LOG_H = ['VisitId','Name','IP','DeviceId','Device','OS','Browser','Screen','TimeZone','Language','SignedIn','LastActive','Edits','LastPage','Username','Role','ActiveSec'];
const SNAP_H = ['Key','Name','IP','DeviceId','Device','OS','Browser','At','Page','Summary','ImageFileId','PlanFileId'];
const PLAN_H = ['SavedAt','By','IP'];
const ACT_H = ['At','Name','IP','DeviceId','Page','Mode','Action'];
const KPI_H = ['Key','Value','SavedAt','By'];
const USERS_H = ['Username','EmpId','Nickname','Name','Role','Salt','PinHash','Active','LastLogin','PinChangedAt','Pin'];
const SESS_H = ['Token','Username','Created','LastSeen'];
const SESSION_DAYS = 60;

function sheet_(name, head) {
  const ss = SpreadsheetApp.getActive();
  let s = ss.getSheetByName(name);
  if (!s) { s = ss.insertSheet(name); s.appendRow(head); s.setFrozenRows(1); }
  return s;
}
function folder_() {
  const p = PropertiesService.getScriptProperties();
  const id = p.getProperty('FOLDER');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  const f = DriveApp.createFolder('MCS Chart data');
  p.setProperty('FOLDER', f.getId());
  return f;
}
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function findRow_(s, key) {
  const f = s.getRange('A:A').createTextFinder(String(key)).matchEntireCell(true).findNext();
  return f ? f.getRow() : 0;
}
function str_(v, n) { return String(v == null ? '' : v).slice(0, n || 200); }

function doGet(e) {
  return out_({ ok: true, service: 'MCS Chart' });
}

function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, error: 'json' }); }
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (b.action === 'login') return out_(login_(b));
    const u = auth_(b);
    if (!u) return out_({ ok: false, error: 'auth' });
    b.name = u.nk; b.by = u.nk;
    const adm = u.role === 'admin' || u.role === 'owner', own = u.role === 'owner';
    switch (b.action) {
      case 'whoami': return out_({ ok: true, user: pub_(u) });
      case 'logout': endSession_(b.token); return out_({ ok: true });
      case 'setPin': return out_(setPin_(u, b));
      case 'visit': b.user = u.user; b.role = u.role; return out_(visit_(b));
      case 'snap': return out_(snap_(b));
      case 'act': sheet_('Activity', ACT_H).appendRow([Number(b.at) || Date.now(), str_(u.nk, 60), str_(b.ip, 60), str_(b.devId, 40), str_(b.page), str_(b.mode, 10), str_(b.msg, 300)]); return out_({ ok: true });
      case 'getPlan': return out_(getPlan_());
      case 'kpiGet': return out_(kpiGet_());
      case 'savePlan': if (!adm) return out_({ ok: false, error: 'role' }); return out_(savePlan_(b));
      case 'kpiSave': if (!adm) return out_({ ok: false, error: 'role' }); return out_(kpiSave_(b));
      case 'admin': if (!own) return out_({ ok: false, error: 'role' }); return out_(admin_());
      case 'snapPlan': if (!own) return out_({ ok: false, error: 'role' }); return out_(snapPlan_(b.key));
      case 'users': if (!own) return out_({ ok: false, error: 'role' }); return out_(users_());
      case 'setRole': if (!own) return out_({ ok: false, error: 'role' }); return out_(setRole_(u, b));
      case 'resetPin': if (!own) return out_({ ok: false, error: 'role' }); return out_(resetPin_(b));
    }
    return out_({ ok: false, error: 'action' });
  } finally { lock.releaseLock(); }
}

// ---------- accounts ----------
function hash_(salt, pin) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(salt) + String(pin), Utilities.Charset.UTF_8)
    .map(function (x) { return ('0' + ((x + 256) % 256).toString(16)).slice(-2); }).join('');
}
function userRows_() { const s = sheet_('Users', USERS_H); if (s.getRange(1, 11).getValue() !== 'Pin') s.getRange(1, 1, 1, USERS_H.length).setValues([USERS_H]); return { s: s, v: s.getDataRange().getValues() }; }
function rowUser_(r, i) { return { row: i + 1, user: String(r[0]), emp: String(r[1]), nk: String(r[2]), name: String(r[3]), role: String(r[4]), salt: String(r[5]), hash: String(r[6]), active: r[7] !== false && String(r[7]).toUpperCase() !== 'FALSE', last: r[8] }; }
function findUser_(id) {
  id = String(id || '').trim().toLowerCase(); if (!id) return null;
  const d = userRows_().v;
  for (let i = 1; i < d.length; i++) { if (String(d[i][0]).toLowerCase() === id || String(d[i][1]).toLowerCase() === id) return rowUser_(d[i], i); }
  return null;
}
function pub_(u) { return { user: u.user, emp: u.emp, nk: u.nk, name: u.name, role: u.role }; }
function newPin_() { let p; do { p = String(Math.floor(100000 + Math.random() * 900000)); } while (/^(\d)\1+$/.test(p) || '0123456789'.indexOf(p) >= 0 || '9876543210'.indexOf(p) >= 0); return p; }
function login_(b) {
  const id = String(b.user || '').trim().toLowerCase(), pin = String(b.pin || '').trim();
  const c = CacheService.getScriptCache(), fk = 'fail_' + id, fails = Number(c.get(fk) || 0);
  if (fails >= 5) return { ok: false, error: 'locked' };
  const u = findUser_(id);
  if (!u || !u.active || !/^\d{6}$/.test(pin) || hash_(u.salt, pin) !== u.hash) { c.put(fk, String(fails + 1), 900); return { ok: false, error: 'bad' }; }
  c.remove(fk);
  const token = Utilities.getUuid() + Utilities.getUuid().slice(0, 8);
  sheet_('Sessions', SESS_H).appendRow([token, u.user, Date.now(), Date.now()]);
  sheet_('Users', USERS_H).getRange(u.row, 9).setValue(Date.now());
  return { ok: true, token: token, user: pub_(u) };
}
function auth_(b) {
  const tk = String(b.token || ''); if (tk.length < 30) return null;
  const s = sheet_('Sessions', SESS_H), r = findRow_(s, tk); if (!r) return null;
  const v = s.getRange(r, 1, 1, 4).getValues()[0];
  if (Date.now() - Number(v[2]) > SESSION_DAYS * 864e5) { s.deleteRow(r); return null; }
  const u = findUser_(v[1]); if (!u || !u.active) return null;
  if (Date.now() - Number(v[3]) > 36e5) s.getRange(r, 4).setValue(Date.now());
  return u;
}
function endSession_(tk) { const s = sheet_('Sessions', SESS_H), r = findRow_(s, String(tk || '')); if (r) s.deleteRow(r); }
function setPin_(u, b) {
  const o = String(b.old || ''), n = String(b.neu || '');
  if (hash_(u.salt, o) !== u.hash) return { ok: false, error: 'bad' };
  if (!/^\d{6}$/.test(n)) return { ok: false, error: 'format' };
  const salt = Utilities.getUuid().slice(0, 12);
  sheet_('Users', USERS_H).getRange(u.row, 6, 1, 2).setValues([[salt, hash_(salt, n)]]);
  sheet_('Users', USERS_H).getRange(u.row, 10, 1, 2).setValues([[Date.now(), "'" + n]]);
  return { ok: true };
}
function users_() {
  const d = userRows_().v.slice(1);
  return { ok: true, users: d.filter(r => r[0]).map(r => ({ user: r[0], emp: r[1], nk: r[2], name: r[3], role: r[4], active: r[7] !== false && String(r[7]).toUpperCase() !== 'FALSE', last: r[8], pinAt: r[9], pin: String(r[10] || '') })) };
}
function setRole_(me, b) {
  const u = findUser_(b.user); if (!u) return { ok: false, error: 'not-found' };
  if (u.user === me.user) return { ok: false, error: 'self' };
  const role = String(b.role); if (['member', 'admin', 'owner'].indexOf(role) < 0) return { ok: false, error: 'role' };
  sheet_('Users', USERS_H).getRange(u.row, 5).setValue(role);
  return { ok: true };
}
function resetPin_(b) {
  const u = findUser_(b.user); if (!u) return { ok: false, error: 'not-found' };
  const pin = newPin_(), salt = Utilities.getUuid().slice(0, 12);
  sheet_('Users', USERS_H).getRange(u.row, 6, 1, 2).setValues([[salt, hash_(salt, pin)]]);
  sheet_('Users', USERS_H).getRange(u.row, 10, 1, 2).setValues([[Date.now(), "'" + pin]]);
  const s = sheet_('Sessions', SESS_H), d = s.getDataRange().getValues();
  for (let i = d.length - 1; i >= 1; i--) if (String(d[i][1]) === u.user) s.deleteRow(i + 1);
  return { ok: true, pin: pin, user: u.user };
}

function visit_(b) {
  const s = sheet_('Log', LOG_H);
  const row = [str_(b.vid, 40), str_(b.name, 60), str_(b.ip, 60), str_(b.devId, 40), str_(b.device), str_(b.os), str_(b.browser), str_(b.screen), str_(b.tz), str_(b.lang),
    Number(b.at) || Date.now(), Number(b.lastAt) || Date.now(), Number(b.edits) || 0, str_(b.lastPage), str_(b.user, 60), str_(b.role, 20), Math.max(0, Math.round(Number(b.activeSec) || 0))];
  if (s.getRange(1, 15).getValue() !== 'Username') s.getRange(1, 1, 1, LOG_H.length).setValues([LOG_H]);
  const r = findRow_(s, row[0]);
  if (r) { const old = s.getRange(r, 1, 1, 17).getValues()[0]; if (String(old[14]) && String(old[14]) !== row[14]) return { ok: false, error: 'owner' }; row[10] = Number(old[10]) || row[10]; }
  if (r) s.getRange(r, 1, 1, row.length).setValues([row]); else s.appendRow(row);
  return { ok: true };
}

function putFile_(oldId, blob) {
  if (oldId) { try { DriveApp.getFileById(oldId).setTrashed(true); } catch (e) {} }
  return folder_().createFile(blob).getId();
}

function snap_(b) {
  const s = sheet_('Snapshots', SNAP_H);
  const key = str_(b.key, 60);
  const r = findRow_(s, key);
  const old = r ? s.getRange(r, 1, 1, SNAP_H.length).getValues()[0] : null;
  const imgB64 = String(b.img || '').split(',')[1] || '';
  const imgId = imgB64 ? putFile_(old && old[10], Utilities.newBlob(Utilities.base64Decode(imgB64), 'image/jpeg', 'snap_' + key + '.jpg')) : (old ? old[10] : '');
  const planId = putFile_(old && old[11], Utilities.newBlob(String(b.plan || ''), 'application/json', 'plan_' + key + '.json'));
  const row = [key, str_(b.name, 60), str_(b.ip, 60), str_(b.devId, 40), str_(b.device), str_(b.os), str_(b.browser), Number(b.at) || Date.now(), str_(b.page), JSON.stringify(b.sum || {}), imgId, planId];
  if (r) s.getRange(r, 1, 1, row.length).setValues([row]); else s.appendRow(row);
  return { ok: true };
}

function savePlan_(b) {
  const p = PropertiesService.getScriptProperties();
  const id = putFile_(p.getProperty('PLAN'), Utilities.newBlob(JSON.stringify(b.plan || null), 'application/json', 'mcs_plan.json'));
  p.setProperty('PLAN', id);
  sheet_('Plans', PLAN_H).appendRow([Date.now(), str_(b.by, 60), str_(b.ip, 60)]);
  return { ok: true };
}

function getPlan_() {
  const id = PropertiesService.getScriptProperties().getProperty('PLAN');
  if (!id) return { ok: true, plan: null };
  try { return { ok: true, plan: JSON.parse(DriveApp.getFileById(id).getBlob().getDataAsString()) }; }
  catch (e) { return { ok: true, plan: null }; }
}

function admin_() {
  const ls = sheet_('Log', LOG_H).getDataRange().getValues().slice(1).slice(-3000);
  const log = ls.map(r => ({ vid: r[0], name: r[1], ip: r[2], devId: r[3], device: r[4], os: r[5], browser: r[6], screen: r[7], tz: r[8], lang: r[9], at: r[10], lastAt: r[11], edits: r[12], lastPage: r[13], user: r[14], role: r[15], activeSec: r[16] }));
  const ss = sheet_('Snapshots', SNAP_H).getDataRange().getValues().slice(1);
  const snaps = ss.map(r => {
    let img = '';
    try { if (r[10]) img = 'data:image/jpeg;base64,' + Utilities.base64Encode(DriveApp.getFileById(r[10]).getBlob().getBytes()); } catch (e) {}
    let sum = {}; try { sum = JSON.parse(r[9] || '{}'); } catch (e) {}
    return { key: r[0], name: r[1], ip: r[2], devId: r[3], device: r[4], os: r[5], browser: r[6], at: r[7], page: r[8], sum, img };
  });
  const av = sheet_('Activity', ACT_H).getDataRange().getValues().slice(1).slice(-1000);
  const acts = av.map(r => ({ at: r[0], name: r[1], ip: r[2], devId: r[3], page: r[4], mode: r[5], msg: r[6] }));
  return { ok: true, log, snaps, acts };
}

function snapPlan_(key) {
  const r = findRow_(sheet_('Snapshots', SNAP_H), String(key));
  if (!r) return { ok: false, error: 'not-found' };
  const id = sheet_('Snapshots', SNAP_H).getRange(r, 12).getValue();
  try { return { ok: true, plan: DriveApp.getFileById(id).getBlob().getDataAsString() }; }
  catch (e) { return { ok: false, error: 'read' }; }
}

// ---------- KPI page: rules + key-in figures (one row per key) ----------
function kpiGet_() {
  const v = sheet_('KPI', KPI_H).getDataRange().getValues().slice(1);
  return { ok: true, items: v.filter(r => r[0]).map(r => ({ key: String(r[0]), v: String(r[1]), at: r[2], by: r[3] })), auto: kpiAuto_() };
}
// newest sale_kpi_auto.json in the MCS Chart data folder (made from Honda Control's Sale Score KPI.xlsx)
function kpiAuto_() {
  try {
    const it = folder_().getFilesByName('sale_kpi_auto.json'); let best = null;
    while (it.hasNext()) { const f = it.next(); if (f.isTrashed()) continue; if (!best || f.getLastUpdated() > best.getLastUpdated()) best = f; }
    return best ? best.getBlob().getDataAsString() : '';
  } catch (e) { return ''; }
}
function kpiSave_(b) {
  const key = str_(b.key, 80);
  if (!/^(rules|d-\d{4}-\d{2}\|.+)$/.test(key)) return { ok: false, error: 'key' };
  const val = String(b.v || '');
  if (val.length > 45000) return { ok: false, error: 'size' };
  const s = sheet_('KPI', KPI_H);
  s.getRange('A:B').setNumberFormat('@');
  const row = [key, val, Date.now(), str_(b.name, 60)];
  const r = findRow_(s, key);
  if (r) s.getRange(r, 1, 1, row.length).setValues([row]); else s.appendRow(row);
  return { ok: true };
}

// seedPins() and its data live only in the private Apps Script copy.
