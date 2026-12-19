/**
 * MCS Chart back end (Google Apps Script, bound to a Google Sheet).
 * Deploy: Deploy > New deployment > Web app · Execute as: Me · Who has access: Anyone.
 * Set the back office PIN in ADMIN_PIN below (only in your Apps Script copy, never in GitHub).
 */
const ADMIN_PIN = 'SET_IN_APPS_SCRIPT';

const LOG_H = ['VisitId','Name','IP','DeviceId','Device','OS','Browser','Screen','TimeZone','Language','SignedIn','LastActive','Edits','LastPage'];
const SNAP_H = ['Key','Name','IP','DeviceId','Device','OS','Browser','At','Page','Summary','ImageFileId','PlanFileId'];
const PLAN_H = ['SavedAt','By','IP'];
const ACT_H = ['At','Name','IP','DeviceId','Page','Mode','Action'];
const KPI_H = ['Key','Value','SavedAt','By'];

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
  if (e && e.parameter && e.parameter.action === 'getPlan') return out_(getPlan_());
  return out_({ ok: true, service: 'MCS Chart' });
}

function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, error: 'json' }); }
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    switch (b.action) {
      case 'visit': return out_(visit_(b));
      case 'snap': return out_(snap_(b));
      case 'act': sheet_('Activity', ACT_H).appendRow([Number(b.at) || Date.now(), str_(b.name, 60), str_(b.ip, 60), str_(b.devId, 40), str_(b.page), str_(b.mode, 10), str_(b.msg, 300)]); return out_({ ok: true });
      case 'kpiGet': return out_(kpiGet_());
      case 'kpiSave': return out_(kpiSave_(b));
      case 'savePlan': return out_(savePlan_(b));
      case 'getPlan': return out_(getPlan_());
      case 'admin': if (String(b.pin) !== ADMIN_PIN) return out_({ ok: false, error: 'pin' }); return out_(admin_());
      case 'snapPlan': if (String(b.pin) !== ADMIN_PIN) return out_({ ok: false, error: 'pin' }); return out_(snapPlan_(b.key));
    }
    return out_({ ok: false, error: 'action' });
  } finally { lock.releaseLock(); }
}

function visit_(b) {
  const s = sheet_('Log', LOG_H);
  const row = [str_(b.vid, 40), str_(b.name, 60), str_(b.ip, 60), str_(b.devId, 40), str_(b.device), str_(b.os), str_(b.browser), str_(b.screen), str_(b.tz), str_(b.lang),
    Number(b.at) || Date.now(), Number(b.lastAt) || Date.now(), Number(b.edits) || 0, str_(b.lastPage)];
  const r = findRow_(s, row[0]);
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
  const ls = sheet_('Log', LOG_H).getDataRange().getValues().slice(1).slice(-1000);
  const log = ls.map(r => ({ name: r[1], ip: r[2], devId: r[3], device: r[4], os: r[5], browser: r[6], screen: r[7], tz: r[8], lang: r[9], at: r[10], lastAt: r[11], edits: r[12], lastPage: r[13] }));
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
  return { ok: true, items: v.filter(r => r[0]).map(r => ({ key: String(r[0]), v: String(r[1]), at: r[2], by: r[3] })) };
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
