/**
 * TVS HOME CARE — Mechanics_FromDaybook.gs
 *
 * RUNTIME: sirf local `_Mechanics` (Active=YES).
 * Daybook merge portal pe nahi — warna Active=NO wale Daybook se wapas aa jaate hain.
 *
 * Naya mechanic add:
 *  1) Daybook `_Staff` mein add, phir editor se hcMirrorStaffToMechanics(), OR
 *  2) Seedha Home Care `_Mechanics` mein row + Active=YES
 *
 * Hide karna: `_Mechanics` → Active = NO  (hard refresh kaafi; Deploy zaruri nahi sheet ke liye)
 */

/* ============================================================
   RUNTIME mechanics list — local only
   ============================================================ */

function activeMechanics_() {
  return hcLocalMechanics_();
}

function hcIsActive_(v) {
  if (v === false || v === 0) return false;
  var s = String(v == null ? 'YES' : v).trim().toUpperCase();
  if (!s) return true;
  return !(s === 'NO' || s === 'FALSE' || s === '0' || s === 'N' ||
           s === 'OFF' || s === 'INACTIVE' || s === 'DISABLED');
}

function hcLocalMechanics_() {
  var sh = ss_().getSheetByName('_Mechanics');
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues()
    .filter(function (r) { return r[0] && hcIsActive_(r[3]); })
    .map(function (r) { return { id: String(r[0]), name: String(r[1]), phone: String(r[2] || '') }; });
}

/** Sab rows (Active NO included) — mirror / dump ke liye */
function hcAllMechanicsRows_() {
  var sh = ss_().getSheetByName('_Mechanics');
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues()
    .filter(function (r) { return r[0]; })
    .map(function (r, i) {
      return {
        row: i + 2,
        id: String(r[0]),
        name: String(r[1] || ''),
        phone: String(r[2] || ''),
        active: hcIsActive_(r[3]) ? 'YES' : 'NO'
      };
    });
}

/* ============================================================
   Daybook _Staff helpers (editor / one-off mirror only)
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
    var activeRaw = iActive < 0 ? 'YES' : r[iActive];
    if (!hcIsActive_(activeRaw)) return;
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
 * EK BAAR / jab naya staff add ho — Daybook _Staff → local `_Mechanics` upsert by name.
 * Existing Active=NO preserve hota hai (overwrite nahi).
 */
function hcMirrorStaffToMechanics() {
  hcAddStaffConfig();
  hcClearStaffCache();
  var rows = hcStaffFromDaybook_();
  var sh = ss_().getSheetByName('_Mechanics');
  if (!sh) throw new Error('_Mechanics sheet nahi');

  var existing = {};
  var existingActive = {};
  if (sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues().forEach(function (r, i) {
      if (!r[0]) return;
      var rowNum = i + 2;
      existing[String(r[1] || '').toUpperCase()] = rowNum;
      existing['ID:' + String(r[0]).toUpperCase()] = rowNum;
      existingActive[rowNum] = hcIsActive_(r[3]) ? 'YES' : 'NO';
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
      // Active preserve — NO pe Daybook mirror se wapas YES mat karo
      var keepActive = existingActive[rowNum] || 'YES';
      sh.getRange(rowNum, 1, 1, 4).setValues([[id, name, phone, keepActive]]);
      updated++;
    } else {
      sh.appendRow([id, name, phone, 'YES']);
      added++;
    }
  });
  var msg = 'Mirror OK — added ' + added + ', updated ' + updated + ' (Active=NO preserved)';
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
    localActive: hcLocalMechanics_(),
    localAll: hcAllMechanicsRows_(),
    portalList: activeMechanics_(),
    remote: null,
    remoteError: ''
  };
  try { out.remote = hcStaffFromDaybook_(); } catch (e) { out.remoteError = String(e.message || e); }
  Logger.log(JSON.stringify(out, null, 2));
  return out;
}
