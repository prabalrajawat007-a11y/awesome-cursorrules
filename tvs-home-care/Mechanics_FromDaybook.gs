/**
 * TVS HOME CARE — Mechanics_FromDaybook.gs
 *
 * Bug B FIX: activeMechanics_() sirf local `_Mechanics` padhe.
 * Web app mein Daybook openById cross-file auth fail → pehle infinite spinner.
 *
 * Neeche diagnostic helpers (hc*) Daybook _Staff mirror/test ke liye reh sake —
 * lekin runtime mechanic list LOCAL hi rahe.
 */

/* ============================================================
   RUNTIME — local _Mechanics only (Bug B fixed)
   ============================================================ */

function activeMechanics_() {
  var sh = ss_().getSheetByName('_Mechanics');
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues()
    .filter(function (r) { return r[0] && String(r[3]).toUpperCase() !== 'NO'; })
    .map(function (r) { return { id: String(r[0]), name: String(r[1]), phone: String(r[2]) }; });
}

/* ============================================================
   DIAGNOSTIC — Daybook _Staff (editor / one-off only)
   ============================================================ */

function hcAddStaffConfig() {
  var ss = ss_();
  var sh = ss.getSheetByName('_Config');
  if (!sh) return 'no _Config';
  var daybookId = getCfg_('DaybookSheetId', '10Qq8eCY1KXgf7qM4ngfopRDgJGuWWK8WFSOaJch9sEE');
  var vals = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues() : [];
  var found = false;
  for (var i = 0; i < vals.length; i++) {
    if (String(vals[i][0]) === 'DaybookSheetId') {
      sh.getRange(i + 2, 2).setValue(daybookId);
      found = true;
      break;
    }
  }
  if (!found) sh.appendRow(['DaybookSheetId', daybookId, 'Daybook workbook for staff mirror']);
  if (typeof _cfgCache !== 'undefined') _cfgCache = null;
  return 'DaybookSheetId=' + daybookId;
}

function hcShowStaffSheets() {
  var id = getCfg_('DaybookSheetId', '');
  if (!id) return { ok: false, msg: 'DaybookSheetId missing — hcAddStaffConfig() chalao' };
  try {
    var db = SpreadsheetApp.openById(id);
    var names = db.getSheets().map(function (s) { return s.getName(); });
    Logger.log(names.join('\n'));
    return { ok: true, sheets: names, name: db.getName() };
  } catch (e) {
    return { ok: false, msg: String(e.message || e) };
  }
}

function hcTestStaff() {
  try {
    var rows = hcStaffFromDaybook_();
    Logger.log('staff rows=' + rows.length);
    Logger.log(JSON.stringify(rows.slice(0, 10)));
    return { ok: true, count: rows.length, sample: rows.slice(0, 10) };
  } catch (e) {
    return { ok: false, msg: String(e.message || e) };
  }
}

function hcClearStaffCache() {
  try {
    CacheService.getScriptCache().remove('hc_staff_v1');
  } catch (e) {}
  return 'staff cache cleared';
}

function hcStaffFromDaybook_() {
  var cached = hcCacheGet_('hc_staff_v1');
  if (cached) {
    try { return JSON.parse(cached); } catch (e) {}
  }
  var id = getCfg_('DaybookSheetId', '');
  if (!id) throw new Error('DaybookSheetId nahi mila');
  var db = SpreadsheetApp.openById(id);
  var sh = db.getSheetByName('_Staff') || db.getSheetByName('Staff') || db.getSheetByName('_Mechanics');
  if (!sh || sh.getLastRow() < 2) return [];

  var hdr = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(function (h) {
    return String(h || '').trim().toLowerCase();
  });
  function idx() {
    for (var a = 0; a < arguments.length; a++) {
      var i = hdr.indexOf(arguments[a]);
      if (i >= 0) return i;
    }
    return -1;
  }
  var iId = idx('id', 'staffid', 'mechid', 'code');
  var iName = idx('name', 'staff', 'mechanic');
  var iPhone = idx('phone', 'mobile', 'whatsapp');
  var iActive = idx('active', 'status', 'enabled');
  var iRole = idx('role', 'type', 'dept');

  var out = [];
  sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues().forEach(function (r) {
    var name = iName >= 0 ? String(r[iName] || '').trim() : '';
    if (!name) return;
    var active = iActive < 0 ? 'YES' : String(r[iActive] || 'YES');
    if (String(active).toUpperCase() === 'NO' || String(active).toUpperCase() === 'FALSE') return;
    if (iRole >= 0) {
      var role = String(r[iRole] || '').toUpperCase();
      if (role && role.indexOf('MECH') === -1 && role.indexOf('TECH') === -1 && role.indexOf('SERVICE') === -1 && role !== '') {
        // non-mechanic roles skip unless blank
        if (role.indexOf('ACC') > -1 || role.indexOf('ADMIN') > -1 || role.indexOf('TELE') > -1) return;
      }
    }
    var idVal = iId >= 0 && r[iId] ? String(r[iId]) : hcSlug_(name);
    out.push({
      id: idVal,
      name: name,
      phone: iPhone >= 0 ? String(r[iPhone] || '') : '',
      active: 'YES'
    });
  });
  hcCacheSet_('hc_staff_v1', JSON.stringify(out), 300);
  return out;
}

function hcSlug_(name) {
  return String(name || '')
    .toUpperCase()
    .replace(/[^A-Z0-9]+/g, '')
    .slice(0, 12) || ('M' + String(Date.now()).slice(-6));
}

function hcCacheGet_(key) {
  try { return CacheService.getScriptCache().get(key); } catch (e) { return null; }
}

function hcCacheSet_(key, val, sec) {
  try { CacheService.getScriptCache().put(key, val, sec || 300); } catch (e) {}
}

/** Mirror Daybook staff → local _Mechanics (editor one-off). Runtime still uses local. */
function hcMirror_() {
  var rows = hcStaffFromDaybook_();
  var sh = ss_().getSheetByName('_Mechanics');
  if (!sh) throw new Error('_Mechanics sheet nahi');
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 4).clearContent();
  if (!rows.length) return { ok: true, count: 0 };
  var vals = rows.map(function (r) { return [r.id, r.name, r.phone, 'YES']; });
  sh.getRange(2, 1, vals.length, 4).setValues(vals);
  hcClearStaffCache();
  return { ok: true, count: vals.length };
}

function hcMirrorRead_() {
  return activeMechanics_();
}

function hcDumpStaff() {
  var local = activeMechanics_();
  var remote = null;
  var err = '';
  try { remote = hcStaffFromDaybook_(); } catch (e) { err = String(e.message || e); }
  var out = {
    localCount: local.length,
    local: local,
    remoteCount: remote ? remote.length : 0,
    remote: remote,
    remoteError: err,
    note: 'Runtime activeMechanics_() = LOCAL only (Bug B fix)'
  };
  Logger.log(JSON.stringify(out, null, 2));
  return out;
}
