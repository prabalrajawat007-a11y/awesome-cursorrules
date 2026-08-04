/**
 * TVS HOME CARE bridge — lives in DAYBOOK Apps Script project ONLY.
 * Do NOT paste into Home Care project. Do NOT edit Daybook Code.gs / Data.gs / core Index.html.
 *
 * Telecaller books from Daybook → Home Service tab → writes into Home Care sheet
 * (openById). Sheet ID set via RUN_ME_ONCE / hsSetSheetId.
 *
 * OPEN #2: SlotTime always plain text via hsWriteSlotTime_ / hsSlotTimeStr_
 * so Sheets "10-12" ko date na banaaye.
 *
 * OPEN #3: hsUpcoming MUST return a raw ARRAY (not {ok, jobs}).
 * Daybook Index.html does: S.hs.upcoming = list; then list.filter(...)
 * Returning an object → TypeError: list.filter is not a function.
 */

var HS_PROP_KEY = 'HS_SHEET_ID';
var HS_TZ = 'Asia/Kolkata';
var HS_LIVE = ['BOOKED', 'CONFIRMED', 'ENROUTE', 'ARRIVED'];

var _hsCfgCache = null;
var _hsSsCache = null;

/* ============================================================
   BOOT / SHEET ACCESS
   ============================================================ */

function hsSetSheetId(id) {
  PropertiesService.getScriptProperties().setProperty(HS_PROP_KEY, String(id || '').trim());
  _hsSsCache = null;
  _hsCfgCache = null;
  return 'OK sheetId=' + hsGetSheetId_();
}

function hsGetSheetId_() {
  return PropertiesService.getScriptProperties().getProperty(HS_PROP_KEY) || '';
}

function hsCheck() {
  try {
    var ss = hsSS_();
    var name = ss.getName();
    var jobs = ss.getSheetByName(hsJobSheetName_(new Date()));
    return {
      ok: true,
      sheetId: hsGetSheetId_(),
      name: name,
      jobsSheet: jobs ? jobs.getName() : '(missing — run setup on Home Care)',
      dealer: hsCfg_('DealerName', '?'),
      slots: hsCfgList_('SlotTimes')
    };
  } catch (e) {
    return { ok: false, error: String(e.message || e) };
  }
}

function hsSS_() {
  if (_hsSsCache) return _hsSsCache;
  var id = hsGetSheetId_();
  if (!id) throw new Error('Home Care Sheet ID set nahi. Editor se RUN_ME_ONCE() chalao.');
  _hsSsCache = SpreadsheetApp.openById(id);
  return _hsSsCache;
}

function hsJobSheetName_(dateObj) {
  var d = dateObj instanceof Date ? dateObj : new Date(dateObj);
  return 'Jobs ' + Utilities.formatDate(d, HS_TZ, 'yyyy-MM');
}

function hsYmd_(d) {
  if (!(d instanceof Date)) d = new Date(d);
  return Utilities.formatDate(d, HS_TZ, 'yyyy-MM-dd');
}

function hsStamp_(d) {
  if (!(d instanceof Date)) d = new Date(d);
  return Utilities.formatDate(d, HS_TZ, 'dd MMM yyyy HH:mm');
}

function hsCol_(sh) {
  var hdr = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  var m = {};
  for (var i = 0; i < hdr.length; i++) {
    var k = String(hdr[i] || '').trim();
    if (k) m[k] = i;
  }
  return m;
}

function hsObj_(row, cm) {
  var o = {};
  Object.keys(cm).forEach(function (k) { o[k] = row[cm[k]]; });
  return o;
}

/* ============================================================
   CONFIG (from Home Care _Config)
   ============================================================ */

function hsCfgAll_() {
  if (_hsCfgCache) return _hsCfgCache;
  var sh = hsSS_().getSheetByName('_Config');
  var map = {};
  if (sh && sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(function (r) {
      if (r[0]) map[String(r[0])] = r[1];
    });
  }
  _hsCfgCache = map;
  return map;
}

function hsClearCache() {
  _hsCfgCache = null;
  _hsSsCache = null;
  return 'cache cleared';
}

function hsCfg_(key, def) {
  var v = hsCfgAll_()[key];
  if (v === null || v === undefined || v === '') return def;
  return String(v);
}

function hsCfgNum_(key, def) {
  var n = Number(hsCfg_(key, def));
  return isNaN(n) ? def : n;
}

function hsCfgList_(key) {
  return String(hsCfg_(key, ''))
    .split(',')
    .map(function (s) { return s.trim(); })
    .filter(function (s) { return s; });
}

/* ============================================================
   SLOT TIME TEXT HELPERS (OPEN #2)
   ============================================================ */

function hsSlotTimeStr_(v) {
  if (v instanceof Date) {
    var m = v.getMonth() + 1, d = v.getDate();
    var slots = hsCfgList_('SlotTimes');
    for (var i = 0; i < slots.length; i++) {
      var p = String(slots[i]).split('-');
      if (p.length === 2 && parseInt(p[0], 10) === m && parseInt(p[1], 10) === d)
        return slots[i];
    }
    return m + '-' + d;
  }
  if (v === null || v === undefined) return '';
  return String(v).trim();
}

function hsWriteSlotTime_(sh, cm, rowNum, slotTime) {
  if (!sh || !cm || cm.SlotTime === undefined) return;
  var cell = sh.getRange(rowNum, cm.SlotTime + 1);
  cell.setNumberFormat('@');
  cell.setValue(String(slotTime || ''));
}

/* ============================================================
   NORMALIZE
   ============================================================ */

function hsPhone_(p) {
  var s = String(p || '').replace(/\D/g, '');
  if (s.length > 10) s = s.slice(-10);
  return s;
}

function hsReg_(r) {
  return String(r || '').toUpperCase().replace(/\s+/g, '').replace(/[^A-Z0-9]/g, '');
}

function hsValidReg_(r) {
  var s = hsReg_(r);
  return s.length >= 4 && s.length <= 12;
}

function hsJobSheet_(dateObj, createIfMissing) {
  var ss = hsSS_();
  var name = hsJobSheetName_(dateObj);
  var sh = ss.getSheetByName(name);
  if (!sh && createIfMissing) {
    // minimal create — full schema from Home Care setup preferred
    sh = ss.insertSheet(name);
    var hdr = [
      'JobNo', 'BookedOn', 'BookedBy', 'Status',
      'CustName', 'Phone', 'RegNo', 'Model',
      'HouseNo', 'Area', 'Landmark', 'MapLink', 'SiteContact', 'SiteNote', 'PlaceType',
      'SlotDate', 'SlotTime', 'Complaint', 'ServiceType',
      'Mechanic', 'MechNote',
      'OdoPrev', 'OdoReading', 'Amount', 'PayMode',
      'ConfirmedOn', 'DepartOn', 'ArriveOn', 'CompletedOn',
      'VerifiedOn', 'VerifiedBy',
      'WaLink', 'PhotoFolder', 'CashId',
      'CancelReason', 'NotDoneReason',
      'ChangeReason', 'ChangedBy', 'ChangedOn', 'LateChange', 'RescheduledTo', 'RescheduledFrom'
    ];
    sh.getRange(1, 1, 1, hdr.length).setValues([hdr]);
    sh.setFrozenRows(1);
    sh.setFrozenColumns(1);
    var sti = hdr.indexOf('SlotTime');
    if (sti >= 0) sh.getRange(1, sti + 1, sh.getMaxRows(), 1).setNumberFormat('@');
  }
  return sh;
}

function hsLock_() {
  return LockService.getScriptLock();
}

function hsLog_(who, action, jobNo, detail) {
  try {
    var sh = hsSS_().getSheetByName('_Log');
    if (!sh) return;
    sh.appendRow([new Date(), String(who || ''), String(action || ''), String(jobNo || ''), String(detail || '')]);
  } catch (e) {}
}

/* ============================================================
   FORM / SLOTS / LOOKUP
   ============================================================ */

function hsForm() {
  var mechs = hsMechanicsForForm_();
  var areas = [];
  try {
    var ash = hsSS_().getSheetByName('_Areas');
    if (ash && ash.getLastRow() > 1) {
      ash.getRange(2, 1, ash.getLastRow() - 1, 2).getValues().forEach(function (r) {
        if (r[0] && String(r[1]).toUpperCase() !== 'NO') areas.push(String(r[0]));
      });
    }
  } catch (e) {}

  return {
    dealer: hsCfg_('DealerName', 'Shri Baba Ji TVS'),
    portal: hsCfg_('PortalName', 'TVS Home Care'),
    city: hsCfg_('City', 'Orai'),
    slots: hsCfgList_('SlotTimes'),
    slotCap: hsCfgNum_('SlotCapacity', 1),
    maxDay: hsCfgNum_('MaxJobsPerDay', 4),
    leadDays: hsCfgNum_('BookingLeadDays', 7),
    serviceTypes: hsCfgList_('ServiceTypes'),
    placeTypes: hsCfgList_('PlaceTypes'),
    payModes: hsCfgList_('PayModes'),
    cancelReasons: hsCfgList_('CancelReasons'),
    changeReasons: hsCfgList_('ChangeReasons'),
    mechanics: mechs,
    areas: areas,
    today: hsYmd_(new Date())
  };
}

/** Home Care _Mechanics + Daybook _Staff (Sameer wagaira assign ke liye) */
function hsMechanicsForForm_() {
  var byKey = {};
  function add(id, name, phone) {
    id = String(id || '').trim();
    name = String(name || '').trim();
    if (!id && !name) return;
    if (!id) id = name.toUpperCase().replace(/[^A-Z0-9]+/g, '').slice(0, 12) || ('M' + String(Date.now()).slice(-4));
    var k = id.toUpperCase();
    var nk = 'N:' + name.toUpperCase();
    if (name && byKey[nk]) return; // same name already
    if (byKey[k]) return;
    var row = { id: id, name: name || id, phone: String(phone || '') };
    byKey[k] = row;
    if (name) byKey[nk] = row;
  }
  try {
    var msh = hsSS_().getSheetByName('_Mechanics');
    if (msh && msh.getLastRow() > 1) {
      msh.getRange(2, 1, msh.getLastRow() - 1, 4).getValues().forEach(function (r) {
        if (r[0] && String(r[3]).toUpperCase() !== 'NO') add(r[0], r[1], r[2]);
      });
    }
  } catch (e) {}
  try {
    // Daybook project apni sheet — web app mein openById of own file OK
    var db = SpreadsheetApp.openById('10Qq8eCY1KXgf7qM4ngfopRDgJGuWWK8WFSOaJch9sEE');
    var sh = db.getSheetByName('_Staff') || db.getSheetByName('Staff');
    if (sh && sh.getLastRow() > 1) {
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
      sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues().forEach(function (r) {
        var name = iName >= 0 ? String(r[iName] || '').trim() : '';
        if (!name) return;
        var active = iActive < 0 ? 'YES' : String(r[iActive] || 'YES');
        if (String(active).toUpperCase() === 'NO' || String(active).toUpperCase() === 'FALSE') return;
        if (iRole >= 0) {
          var role = String(r[iRole] || '').toUpperCase();
          if (role.indexOf('ACC') > -1 || role.indexOf('ADMIN') > -1 || role.indexOf('TELE') > -1) return;
        }
        var id = iId >= 0 && r[iId] ? String(r[iId]) : name.toUpperCase().replace(/[^A-Z0-9]+/g, '').slice(0, 12);
        add(id, name, iPhone >= 0 ? r[iPhone] : '');
      });
    }
  } catch (e2) {}

  var out = [];
  var seen = {};
  Object.keys(byKey).forEach(function (k) {
    if (k.indexOf('N:') === 0) return;
    var m = byKey[k];
    if (seen[m.id]) return;
    seen[m.id] = true;
    out.push(m);
  });
  return out;
}

function hsSlotStatus(dateStr) {
  var d = new Date(dateStr + 'T00:00:00+05:30');
  var slots = hsCfgList_('SlotTimes');
  var cap = hsCfgNum_('SlotCapacity', 1);
  var maxDay = hsCfgNum_('MaxJobsPerDay', 4);

  var sh = hsJobSheet_(d, false);
  var used = {}, dayTotal = 0, sameArea = {};

  if (sh && sh.getLastRow() > 1) {
    var cm = hsCol_(sh);
    var dead = ['CANCELLED', 'VOID', 'RESCHEDULED'];
    sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues().forEach(function (r) {
      if (dead.indexOf(String(r[cm.Status])) > -1) return;
      var sd = r[cm.SlotDate];
      if (!(sd instanceof Date) || hsYmd_(sd) !== dateStr) return;
      var t = hsSlotTimeStr_(r[cm.SlotTime]);
      used[t] = (used[t] || 0) + 1;
      dayTotal++;
      var a = String(r[cm.Area] || '');
      if (a) sameArea[a] = (sameArea[a] || 0) + 1;
    });
  }

  return {
    dayFull: dayTotal >= maxDay,
    dayTotal: dayTotal,
    maxDay: maxDay,
    areas: sameArea,
    slots: slots.map(function (t) {
      return { time: t, used: used[t] || 0, cap: cap, free: (used[t] || 0) < cap };
    })
  };
}

function hsLookupPhone(phone) {
  var ph = hsPhone_(phone);
  if (ph.length !== 10) return { ok: false, msg: '10-digit phone chahiye' };

  var ss = hsSS_();
  var sheets = ss.getSheets();
  var best = null;

  for (var s = 0; s < sheets.length; s++) {
    var sh = sheets[s];
    if (!/^Jobs \d{4}-\d{2}$/.test(sh.getName())) continue;
    if (sh.getLastRow() < 2) continue;
    var cm = hsCol_(sh);
    if (cm.Phone === undefined) continue;
    var rows = sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues();
    for (var i = rows.length - 1; i >= 0; i--) {
      if (hsPhone_(rows[i][cm.Phone]) !== ph) continue;
      var o = hsObj_(rows[i], cm);
      best = {
        CustName: o.CustName || '',
        Phone: ph,
        RegNo: o.RegNo || '',
        Model: o.Model || '',
        HouseNo: o.HouseNo || '',
        Area: o.Area || '',
        Landmark: o.Landmark || '',
        MapLink: o.MapLink || '',
        SiteContact: o.SiteContact || '',
        PlaceType: o.PlaceType || '',
        lastJob: o.JobNo || '',
        lastOdo: o.OdoReading || o.OdoPrev || ''
      };
      break;
    }
    if (best) break;
  }
  return best ? { ok: true, cust: best } : { ok: true, cust: null };
}

/* ============================================================
   BOOK
   ============================================================ */

function hsBook(p) {
  p = p || {};
  var lock = hsLock_();
  if (!lock.tryLock(15000)) return { ok: false, msg: 'System busy — thodi der baad try karo' };

  try {
    var err = hsValidate_(p);
    if (err) return { ok: false, msg: err };

    var slotDate = new Date(p.slotDate + 'T00:00:00+05:30');
    var want = String(p.slotTime);
    var sh = hsJobSheet_(slotDate, true);
    var cm = hsCol_(sh);

    // capacity
    var cap = hsCfgNum_('SlotCapacity', 1);
    var maxDay = hsCfgNum_('MaxJobsPerDay', 4);
    var dayKey = hsYmd_(slotDate);
    var dead = ['CANCELLED', 'VOID', 'RESCHEDULED'];
    var dayCount = 0, slotCount = 0;
    if (sh.getLastRow() > 1) {
      sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues().forEach(function (r) {
        if (dead.indexOf(String(r[cm.Status])) > -1) return;
        var sd = r[cm.SlotDate];
        if (!(sd instanceof Date) || hsYmd_(sd) !== dayKey) return;
        dayCount++;
        if (hsSlotTimeStr_(r[cm.SlotTime]) === want) slotCount++;
      });
    }
    if (slotCount >= cap) return { ok: false, msg: 'Ye slot bhar gaya hai. Doosra samay chunein.' };
    if (dayCount >= maxDay) return { ok: false, msg: 'Is din ke saare slot bhar gaye. Agla din chunein.' };

    var jobNo = hsNextJobNo_(slotDate);
    var last = sh.getLastRow();
    var row = new Array(sh.getLastColumn()).fill('');
    function put(k, v) { if (cm[k] !== undefined) row[cm[k]] = v; }

    put('JobNo', jobNo);
    put('BookedOn', new Date());
    put('BookedBy', String(p.by || p.bookedBy || 'Daybook'));
    put('Status', 'BOOKED');
    put('CustName', String(p.custName || '').trim());
    put('Phone', hsPhone_(p.phone));
    put('RegNo', hsReg_(p.regNo));
    put('Model', String(p.model || '').trim());
    put('HouseNo', String(p.houseNo || '').trim());
    put('Area', String(p.area || '').trim());
    put('Landmark', String(p.landmark || '').trim());
    put('MapLink', String(p.mapLink || '').trim());
    put('SiteContact', String(p.siteContact || '').trim());
    put('SiteNote', String(p.siteNote || '').trim());
    put('PlaceType', String(p.placeType || '').trim());
    put('SlotDate', slotDate);
    put('SlotTime', p.slotTime);
    put('Complaint', String(p.complaint || '').trim());
    put('ServiceType', String(p.serviceType || '').trim());
    // Sirf Home Care _Mechanics ID/name — Daybook staff ID (S26…) mat likho
    // warna Home Care portal pe booking hide ho sakti hai
    put('Mechanic', hsResolveMech_(p.mechanic || p.mechId || ''));
    put('MechNote', String(p.mechNote || '').trim());
    put('OdoPrev', hsLastOdo_(hsReg_(p.regNo)) || '');

    sh.getRange(last + 1, 1, 1, row.length).setValues([row]);
    // OPEN #2 — SlotTime plain text overwrite
    hsWriteSlotTime_(sh, cm, last + 1, p.slotTime);

    hsLog_(p.by || 'Daybook', 'BOOK', jobNo, dayKey + ' ' + want);
    return {
      ok: true,
      jobNo: jobNo,
      msg: hsMsg_(jobNo, p),
      slotDate: dayKey,
      slotTime: want
    };
  } catch (e) {
    return { ok: false, msg: 'Book fail: ' + (e.message || e) };
  } finally {
    try { lock.releaseLock(); } catch (e2) {}
  }
}

function hsValidate_(p) {
  if (!p.custName || !String(p.custName).trim()) return 'Customer name zaroori hai';
  if (hsPhone_(p.phone).length !== 10) return 'Sahi 10-digit phone dalein';
  if (!hsValidReg_(p.regNo)) return 'Sahi RegNo dalein';
  if (!p.slotDate) return 'Slot date chunein';
  if (!p.slotTime) return 'Slot time chunein';
  var slots = hsCfgList_('SlotTimes');
  if (slots.indexOf(String(p.slotTime)) === -1) return 'Galat slot time';
  var lead = hsCfgNum_('BookingLeadDays', 7);
  var d = new Date(p.slotDate + 'T00:00:00+05:30');
  var today = new Date();
  today = new Date(hsYmd_(today) + 'T00:00:00+05:30');
  if (d < today) return 'Past date pe booking nahi';
  var max = new Date(today);
  max.setDate(max.getDate() + lead);
  if (d > max) return 'Sirf agle ' + lead + ' din ke andar book karein';
  if (!p.area || !String(p.area).trim()) return 'Area chunein';
  if (!p.serviceType) return 'Service type chunein';
  return '';
}

function hsNextJobNo_(dateObj) {
  var yy = Utilities.formatDate(dateObj, HS_TZ, 'yy');
  var mm = Utilities.formatDate(dateObj, HS_TZ, 'MM');
  var prefix = 'HC-' + yy + mm + '-';
  var sh = hsJobSheet_(dateObj, true);
  var cm = hsCol_(sh);
  var maxN = 0;
  if (sh.getLastRow() > 1 && cm.JobNo !== undefined) {
    sh.getRange(2, cm.JobNo + 1, sh.getLastRow() - 1, 1).getValues().forEach(function (r) {
      var s = String(r[0] || '');
      if (s.indexOf(prefix) !== 0) return;
      var n = parseInt(s.slice(prefix.length), 10);
      if (!isNaN(n) && n > maxN) maxN = n;
    });
  }
  var next = maxN + 1;
  var pad = String(next);
  while (pad.length < 3) pad = '0' + pad;
  return prefix + pad;
}

function hsLastOdo_(reg) {
  if (!reg) return '';
  var ss = hsSS_();
  var sheets = ss.getSheets();
  for (var s = 0; s < sheets.length; s++) {
    var sh = sheets[s];
    if (!/^Jobs \d{4}-\d{2}$/.test(sh.getName())) continue;
    if (sh.getLastRow() < 2) continue;
    var cm = hsCol_(sh);
    if (cm.RegNo === undefined) continue;
    var rows = sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues();
    for (var i = rows.length - 1; i >= 0; i--) {
      if (hsReg_(rows[i][cm.RegNo]) !== reg) continue;
      var odo = rows[i][cm.OdoReading];
      if (odo === '' || odo === null || odo === undefined) odo = rows[i][cm.OdoPrev];
      if (odo !== '' && odo !== null && odo !== undefined) return odo;
    }
  }
  return '';
}

function hsMsg_(jobNo, p) {
  var dealer = hsCfg_('DealerName', 'Shri Baba Ji TVS');
  return dealer + ' Home Care booking OK\nJob: ' + jobNo +
    '\n' + String(p.custName || '') + ' / ' + hsPhone_(p.phone) +
    '\n' + hsReg_(p.regNo) + ' · ' + String(p.slotDate) + ' ' + String(p.slotTime);
}

/**
 * Prefer Home Care MechId. Daybook staff id/name → map by name.
 * Agar sirf Daybook staff mile to NAME store karo taaki Home Care picker name-match kare.
 */
function hsResolveMech_(raw) {
  var want = String(raw || '').trim();
  if (!want) return '';
  var nameFromStaff = '';
  try {
    var list = hsMechanicsForForm_();
    for (var i = 0; i < list.length; i++) {
      var m = list[i];
      if (String(m.id) === want || String(m.id).toUpperCase() === want.toUpperCase()) {
        // Prefer HC sheet id if same name exists there
        nameFromStaff = m.name;
        break;
      }
      if (String(m.name || '').toUpperCase() === want.toUpperCase()) {
        nameFromStaff = m.name;
        break;
      }
    }
  } catch (e) {}

  try {
    var msh = hsSS_().getSheetByName('_Mechanics');
    if (msh && msh.getLastRow() > 1) {
      var rows = msh.getRange(2, 1, msh.getLastRow() - 1, 4).getValues();
      for (var j = 0; j < rows.length; j++) {
        if (!rows[j][0] || String(rows[j][3]).toUpperCase() === 'NO') continue;
        var id = String(rows[j][0]).trim();
        var name = String(rows[j][1] || '').trim();
        if (id === want || id.toUpperCase() === want.toUpperCase()) return id;
        if (name && name.toUpperCase() === want.toUpperCase()) return id;
        if (nameFromStaff && name && name.toUpperCase() === nameFromStaff.toUpperCase()) return id;
      }
    }
  } catch (e2) {}

  // HC mein nahi — name store (Sameer picker pe name match)
  if (nameFromStaff) return nameFromStaff;
  return want;
}

/* ============================================================
   UPCOMING / FIND / GET-SET
   ============================================================ */

/**
 * Aane wali bookings — Daybook Booking list.
 * MUST return Array. Index.html: call('hsUpcoming').then(list => S.hs.upcoming = list)
 */
function hsUpcoming(days) {
  var out = [];
  var today = hsYmd_(new Date());
  var d = new Date();
  // Optional days window (Index usually calls with no args → this month + next)
  var useWindow = days != null && days !== '' && !isNaN(Number(days));
  var endKey = null;
  if (useWindow) {
    var end = new Date(today + 'T00:00:00+05:30');
    end.setDate(end.getDate() + Number(days));
    endKey = hsYmd_(end);
  }

  var months = useWindow ? Math.max(2, Math.ceil(Number(days) / 28) + 1) : 2;
  for (var i = 0; i < months; i++) {
    var sh = hsSS_().getSheetByName(hsJobSheetName_(d));
    if (sh && sh.getLastRow() > 1) {
      var cm = hsCol_(sh);
      sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues().forEach(function (r) {
        var o = hsObj_(r, cm);
        if (HS_LIVE.indexOf(String(o.Status)) === -1) return;
        if (!(o.SlotDate instanceof Date)) return;
        var sd = hsYmd_(o.SlotDate);
        if (sd < today) return;
        if (endKey && sd > endKey) return;
        out.push({
          JobNo: o.JobNo,
          CustName: o.CustName,
          Phone: o.Phone,
          RegNo: o.RegNo,
          Model: o.Model,
          HouseNo: o.HouseNo,
          Area: o.Area,
          Landmark: o.Landmark,
          SlotDate: sd,
          SlotTime: hsSlotTimeStr_(o.SlotTime),
          Complaint: o.Complaint,
          ServiceType: o.ServiceType,
          Status: o.Status,
          Mechanic: o.Mechanic || '',
          canChange: true,
          isLive: String(o.Status) !== 'BOOKED' // mechanic chhu chuka
        });
      });
    }
    d.setMonth(d.getMonth() + 1);
  }

  out.sort(function (a, b) {
    if (a.SlotDate !== b.SlotDate) return a.SlotDate < b.SlotDate ? -1 : 1;
    var order = hsCfgList_('SlotTimes');
    var ia = order.indexOf(a.SlotTime), ib = order.indexOf(b.SlotTime);
    if (ia >= 0 && ib >= 0) return ia - ib;
    return String(a.SlotTime) < String(b.SlotTime) ? -1 : 1;
  });
  return out; // raw array — Index.html list.filter needs this
}

function hsFindRow_(jobNo) {
  var ss = hsSS_();
  var sheets = ss.getSheets();
  for (var s = 0; s < sheets.length; s++) {
    var sh = sheets[s];
    if (!/^Jobs \d{4}-\d{2}$/.test(sh.getName())) continue;
    if (sh.getLastRow() < 2) continue;
    var cm = hsCol_(sh);
    if (cm.JobNo === undefined) continue;
    var vals = sh.getRange(2, cm.JobNo + 1, sh.getLastRow() - 1, 1).getValues();
    for (var i = 0; i < vals.length; i++) {
      if (String(vals[i][0]) === String(jobNo)) {
        return { sh: sh, cm: cm, row: i + 2 };
      }
    }
  }
  return null;
}

function hsSet_(jobNo, fields) {
  var found = hsFindRow_(jobNo);
  if (!found) return { ok: false, msg: 'Job nahi mili: ' + jobNo };
  var sh = found.sh, cm = found.cm, row = found.row;
  Object.keys(fields || {}).forEach(function (k) {
    if (cm[k] === undefined) return;
    if (k === 'SlotTime') {
      hsWriteSlotTime_(sh, cm, row, fields[k]);
    } else {
      sh.getRange(row, cm[k] + 1).setValue(fields[k]);
    }
  });
  return { ok: true };
}

function hsGet_(jobNo) {
  var found = hsFindRow_(jobNo);
  if (!found) return null;
  var r = found.sh.getRange(found.row, 1, 1, found.sh.getLastColumn()).getValues()[0];
  var o = hsObj_(r, found.cm);
  o.SlotTime = hsSlotTimeStr_(o.SlotTime);
  if (o.SlotDate instanceof Date) o.SlotDateStr = hsYmd_(o.SlotDate);
  return o;
}

/* ============================================================
   CANCEL / RESCHEDULE
   ============================================================ */

function hsCancel(jobNo, reason, by) {
  var lock = hsLock_();
  if (!lock.tryLock(15000)) return { ok: false, msg: 'System busy' };
  try {
    var o = hsGet_(jobNo);
    if (!o) return { ok: false, msg: 'Job nahi mili' };
    if (['CANCELLED', 'VOID', 'VERIFIED'].indexOf(String(o.Status)) > -1)
      return { ok: false, msg: 'Ye job cancel nahi ho sakti (status=' + o.Status + ')' };
    hsSet_(jobNo, {
      Status: 'CANCELLED',
      CancelReason: String(reason || ''),
      ChangeReason: String(reason || ''),
      ChangedBy: String(by || 'Daybook'),
      ChangedOn: new Date()
    });
    hsLog_(by || 'Daybook', 'CANCEL', jobNo, reason || '');
    return { ok: true, msg: 'Cancelled: ' + jobNo };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

function hsReschedule(jobNo, newDate, newTime, reason, by) {
  var lock = hsLock_();
  if (!lock.tryLock(15000)) return { ok: false, msg: 'System busy' };
  try {
    var o = hsGet_(jobNo);
    if (!o) return { ok: false, msg: 'Job nahi mili' };
    if (['CANCELLED', 'VOID', 'VERIFIED', 'COMPLETED'].indexOf(String(o.Status)) > -1)
      return { ok: false, msg: 'Ye job reschedule nahi ho sakti (status=' + o.Status + ')' };

    var p = {
      custName: o.CustName,
      phone: o.Phone,
      regNo: o.RegNo,
      model: o.Model,
      houseNo: o.HouseNo,
      area: o.Area,
      landmark: o.Landmark,
      mapLink: o.MapLink,
      siteContact: o.SiteContact,
      siteNote: o.SiteNote,
      placeType: o.PlaceType,
      slotDate: newDate,
      slotTime: newTime,
      complaint: o.Complaint,
      serviceType: o.ServiceType,
      mechanic: o.Mechanic,
      by: by || 'Daybook'
    };
    var booked = hsBook(p);
    if (!booked.ok) return booked;

    var fromLabel = (o.SlotDateStr || '') + ' ' + hsSlotTimeStr_(o.SlotTime);
    hsSet_(jobNo, {
      Status: 'RESCHEDULED',
      RescheduledTo: booked.jobNo,
      ChangeReason: String(reason || 'Reschedule'),
      ChangedBy: String(by || 'Daybook'),
      ChangedOn: new Date(),
      LateChange: ''
    });
    hsSet_(booked.jobNo, {
      RescheduledFrom: jobNo,
      ChangeReason: String(reason || 'Reschedule'),
      ChangedBy: String(by || 'Daybook'),
      ChangedOn: new Date()
    });
    hsLog_(by || 'Daybook', 'RESCHEDULE', jobNo, fromLabel + ' → ' + booked.jobNo);
    return {
      ok: true,
      oldJob: jobNo,
      newJob: booked.jobNo,
      msg: hsChangeMsg_(jobNo, booked.jobNo, newDate, newTime)
    };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

function hsChangeMsg_(oldJob, newJob, newDate, newTime) {
  return 'Rescheduled ' + oldJob + ' → ' + newJob + ' (' + newDate + ' ' + newTime + ')';
}

/* ============================================================
   VERIFY / PENDING (for Daybook entry person)
   ============================================================ */

function hsPending() {
  var out = [];
  var ss = hsSS_();
  ss.getSheets().forEach(function (sh) {
    if (!/^Jobs \d{4}-\d{2}$/.test(sh.getName())) return;
    if (sh.getLastRow() < 2) return;
    var cm = hsCol_(sh);
    sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues().forEach(function (r) {
      var o = hsObj_(r, cm);
      if (String(o.Status) !== 'COMPLETED') return;
      out.push({
        JobNo: o.JobNo,
        CustName: o.CustName,
        Phone: o.Phone,
        RegNo: o.RegNo,
        Model: o.Model,
        Area: o.Area,
        SlotDate: o.SlotDate instanceof Date ? hsYmd_(o.SlotDate) : '',
        SlotTime: hsSlotTimeStr_(o.SlotTime),
        ServiceType: o.ServiceType,
        Amount: o.Amount,
        PayMode: o.PayMode,
        Mechanic: o.Mechanic || '',
        CompletedOn: o.CompletedOn ? hsStamp_(o.CompletedOn) : '',
        OdoReading: o.OdoReading || ''
      });
    });
  });
  return { ok: true, jobs: out };
}

function hsPendingCount() {
  var r = hsPending();
  return (r && r.jobs) ? r.jobs.length : 0;
}

function hsVerify(jobNo, by, daybookRef) {
  var lock = hsLock_();
  if (!lock.tryLock(15000)) return { ok: false, msg: 'System busy' };
  try {
    var o = hsGet_(jobNo);
    if (!o) return { ok: false, msg: 'Job nahi mili' };
    if (String(o.Status) !== 'COMPLETED')
      return { ok: false, msg: 'Sirf COMPLETED jobs verify hoti hain (ab=' + o.Status + ')' };

    var entry = hsAsDaybookEntry(o);
    hsSet_(jobNo, {
      Status: 'VERIFIED',
      VerifiedOn: new Date(),
      VerifiedBy: String(by || 'Daybook'),
      CashId: String(daybookRef || entry.refHint || '')
    });
    hsLog_(by || 'Daybook', 'VERIFY', jobNo, daybookRef || '');
    return { ok: true, jobNo: jobNo, entry: entry, msg: 'Verified: ' + jobNo };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

/**
 * Map a Home Care completed job → payload Daybook saveEntry can use.
 * Does NOT call saveEntry itself — Index.html / caller decides.
 */
function hsAsDaybookEntry(o) {
  if (typeof o === 'string') o = hsGet_(o);
  if (!o) return null;
  var amt = Number(o.Amount) || 0;
  var dealer = hsCfg_('DealerName', 'Shri Baba Ji TVS');
  return {
    type: 'Workshop',
    mode: String(o.PayMode || 'Cash'),
    amount: amt,
    vehicle: hsReg_(o.RegNo),
    customer: String(o.CustName || ''),
    phone: hsPhone_(o.Phone),
    remark: 'Home Care ' + String(o.JobNo || '') + ' · ' + String(o.ServiceType || '') + ' · ' + String(o.Area || ''),
    source: 'HomeCare',
    jobNo: String(o.JobNo || ''),
    refHint: String(o.JobNo || ''),
    dealer: dealer
  };
}

/* ============================================================
   ONE-TIME / DEBUG
   ============================================================ */

function RUN_ME_ONCE() {
  hsSetSheetId('1SuhZclkLi-HZO3rvjvKhyeC5_v8dU8G5ynuKdt98FVc');
  var c = hsCheck();
  Logger.log(JSON.stringify(c, null, 2));
  try {
    SpreadsheetApp.getUi().alert('Home Care bridge', JSON.stringify(c, null, 2), SpreadsheetApp.getUi().ButtonSet.OK);
  } catch (e) {}
  return c;
}

function hsDebug() {
  try {
    var c = hsCheck();
    var up = hsUpcoming(14);
    var jobs = Array.isArray(up) ? up : ((up && up.jobs) || []);
    var msg = 'OK - ' + jobs.length + ' booking mili';
    Logger.log(msg);
    Logger.log(JSON.stringify(c));
    return { ok: true, check: c, msg: msg, sample: jobs.slice(0, 5) };
  } catch (e) {
    Logger.log('ERROR: ' + e.message);
    return { ok: false, error: String(e.message || e) };
  }
}
