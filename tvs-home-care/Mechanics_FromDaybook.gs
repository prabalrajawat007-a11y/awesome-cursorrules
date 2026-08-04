/**
 * TVS HOME CARE — Mechanics_FromDaybook.gs
 *
 * Runtime: local `_Mechanics` + (agar auth mile) Daybook `_Staff` merge.
 * Daybook openById fail → sirf local (Bug B spinner nahi).
 *
 * Daybook staff se booking assign karne ke liye:
 *  1) Editor se hcMirrorStaffToMechanics() ek baar (recommended), OR
 *  2) Runtime merge jab Daybook sheet accessible ho
 */

/* ============================================================
   RUNTIME mechanics list
   ============================================================ */

function activeMechanics_() {
  var local = hcLocalMechanics_();
  var byKey = {};
  local.forEach(function (m) {
    byKey[String(m.id).toUpperCase()] = m;
    if (m.name) byKey['N:' + String(m.name).toUpperCase()] = m;
  });

  // Daybook staff soft-merge (web app auth fail → ignore)
  try {
    var remote = hcStaffFromDaybook_();
    (remote || []).forEach(function (s) {
      var nameKey = 'N:' + String(s.name || '').toUpperCase();
      if (nameKey !== 'N:' && byKey[nameKey]) return; // local name wins
      var idKey = String(s.id || '').toUpperCase();
      if (idKey && byKey[idKey]) return;
      // Prefer slug from name so Sameer ↔ SAMEER match
      var id = s.id || hcSlug_(s.name);
      var row = { id: String(id), name: String(s.name || id), phone: String(s.phone || '') };
      byKey[String(row.id).toUpperCase()] = row;
      if (row.name) byKey['N:' + row.name.toUpperCase()] = row;
    });
  } catch (e) {
    // expected in some web-app contexts
  }

  var out = [];
  var seen = {};
  Object.keys(byKey).forEach(function (k) {
    if (k.indexOf('N:') === 0) return;
    var m = byKey[k];
    if (!m || seen[m.id]) return;
    seen[m.id] = true;
    out.push(m);
  });
  return out;
}

function hcLocalMechanics_() {
  var sh = ss_().getSheetByName('_Mechanics');
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues()
    .filter(function (r) { return r[0] && String(r[3]).toUpperCase() !== 'NO'; })
    .map(function (r) { return { id: String(r[0]), name: String(r[1]), phone: String(r[2] || '') }; });
}

/* ============================================================
   Daybook _Staff helpers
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

function hcStaffFromDaybook_() {
  var cached = hcCacheGet_('hc_staff_v1');
  if (cached) {
    try { return JSON.parse(cached); } catch (e) {}
  }
  var id = getCfg_('DaybookSheetId', '10Qq8eCY1KXgf7qM4ngfopRDgJGuWWK8WFSOaJch9sEE');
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
      if (role && role.indexOf('MECH') === -1 && role.indexOf('TECH') === -1 &&
          role.indexOf('SERVICE') === -1 && role !== '') {
        if (role.indexOf('ACC') > -1 || role.indexOf('ADMIN') > -1 || role.indexOf('TELE') > -1) return;
      }
    }
    var idVal = iId >= 0 && r[iId] ? String(r[iId]) : hcSlug_(name);
    out.push({ id: idVal, name: name, phone: iPhone >= 0 ? String(r[iPhone] || '') : '', active: 'YES' });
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
function hcClearStaffCache() {
  try { CacheService.getScriptCache().remove('hc_staff_v1'); } catch (e) {}
  return 'staff cache cleared';
}

/**
 * EK BAAR / jab naya staff add ho — Daybook _Staff → local _Mechanics upsert by name.
 * Web app ke liye sabse reliable: local copy.
 */
function hcMirrorStaffToMechanics() {
  hcAddStaffConfig();
  hcClearStaffCache();
  var rows = hcStaffFromDaybook_();
  var sh = ss_().getSheetByName('_Mechanics');
  if (!sh) throw new Error('_Mechanics sheet nahi');

  var existing = {};
  if (sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues().forEach(function (r, i) {
      if (!r[0]) return;
      existing[String(r[1] || '').toUpperCase()] = i + 2;
      existing['ID:' + String(r[0]).toUpperCase()] = i + 2;
    });
  }

  var added = 0, updated = 0;
  rows.forEach(function (r) {
    var name = String(r.name || '').trim();
    if (!name) return;
    var id = String(r.id || hcSlug_(name));
    var phone = String(r.phone || '');
    var rowNum = existing[name.toUpperCase()] || existing['ID:' + id.toUpperCase()];
    if (rowNum) {
      sh.getRange(rowNum, 1, 1, 4).setValues([[id, name, phone, 'YES']]);
      updated++;
    } else {
      sh.appendRow([id, name, phone, 'YES']);
      added++;
    }
  });
  var msg = 'Mirror OK — added ' + added + ', updated ' + updated;
  Logger.log(msg);
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) {}
  return { ok: true, added: added, updated: updated };
}

// aliases
function hcMirror_() { return hcMirrorStaffToMechanics(); }
function hcTestStaff() {
  try {
    var rows = hcStaffFromDaybook_();
    return { ok: true, count: rows.length, sample: rows.slice(0, 10) };
  } catch (e) {
    return { ok: false, msg: String(e.message || e) };
  }
}
function hcDumpStaff() {
  var out = {
    local: hcLocalMechanics_(),
    merged: activeMechanics_(),
    remote: null,
    remoteError: ''
  };
  try { out.remote = hcStaffFromDaybook_(); } catch (e) { out.remoteError = String(e.message || e); }
  Logger.log(JSON.stringify(out, null, 2));
  return out;
}
