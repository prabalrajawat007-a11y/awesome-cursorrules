/**
 * TVS HOME CARE - Code.gs
 * Shri Baba Ji TVS | Doorstep Service Portal
 * Job lifecycle: BOOKED → CONFIRMED → ENROUTE → ARRIVED → COMPLETED → VERIFIED
 * Soft-delete only (CANCELLED / VOID / RESCHEDULED). Rows kabhi hard-delete nahi.
 *
 * OPEN #1: mechMatch_ — blank/stale Mechanic ID wale jobs chhupte nahi
 * OPEN #2: SlotTime hamesha plain text (@) — Sheets "10-12" ko date nahi banayegi
 *
 * Config helpers (getCfg_ / getCfgList_ / getCfgNum_) + jobSheetName_ → Setup.gs
 */

var TZ = 'Asia/Kolkata';

/* ============================================================
   WEB APP ENTRY
   ============================================================ */

function doGet(e) {
  var v = (e && e.parameter && e.parameter.v) ? String(e.parameter.v).toLowerCase() : '';
  var page = (v === 'admin') ? 'Admin' : 'Mechanic';
  return HtmlService.createTemplateFromFile(page)
    .evaluate()
    .setTitle(getCfg_('PortalName', 'TVS Home Care'))
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function include(name) {
  return HtmlService.createHtmlOutputFromFile(name).getContent();
}

/* ============================================================
   SPREADSHEET / ROW HELPERS
   ============================================================ */

function ss_() {
  return SpreadsheetApp.openById('1SuhZclkLi-HZO3rvjvKhyeC5_v8dU8G5ynuKdt98FVc');
}

/** Jobs sheet lao; nahi hai to Setup.ensureJobSheet_ se banao */
function jobSheet_(dateObj) {
  var ss = ss_();
  var d = dateObj instanceof Date ? dateObj : new Date(dateObj);
  if (typeof ensureJobSheet_ === 'function') ensureJobSheet_(ss, d);
  var sh = ss.getSheetByName(jobSheetName_(d));
  if (!sh) throw new Error('Jobs sheet nahi mili: ' + jobSheetName_(d));
  return sh;
}

function colMap_(sh) {
  var last = sh.getLastColumn();
  if (last < 1) return {};
  var headers = sh.getRange(1, 1, 1, last).getValues()[0];
  var m = {};
  headers.forEach(function (h, i) {
    var k = String(h || '').trim();
    if (k) m[k] = i;
  });
  return m;
}

function rowToObj_(row, cm) {
  var o = {};
  Object.keys(cm).forEach(function (k) { o[k] = row[cm[k]]; });
  return o;
}

/** JobNo se Jobs YYYY-MM sheets mein dhoondo */
function findJob_(jobNo) {
  var want = String(jobNo || '').trim();
  if (!want) return null;
  var ss = ss_();
  var sheets = ss.getSheets();
  for (var i = 0; i < sheets.length; i++) {
    var sh = sheets[i];
    if (!/^Jobs \d{4}-\d{2}$/.test(sh.getName())) continue;
    if (sh.getLastRow() < 2) continue;
    var cm = colMap_(sh);
    if (cm.JobNo === undefined) continue;
    var vals = sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues();
    for (var r = 0; r < vals.length; r++) {
      if (String(vals[r][cm.JobNo]) === want) {
        return { sh: sh, cm: cm, row: r + 2, obj: rowToObj_(vals[r], cm) };
      }
    }
  }
  return null;
}

function setCells_(loc, patch) {
  if (!loc || !loc.sh || !loc.cm) return;
  Object.keys(patch).forEach(function (k) {
    if (loc.cm[k] === undefined) return;
    loc.sh.getRange(loc.row, loc.cm[k] + 1).setValue(patch[k]);
  });
}

function getJobObj_(loc) {
  if (!loc || !loc.sh) return null;
  var row = loc.sh.getRange(loc.row, 1, 1, loc.sh.getLastColumn()).getValues()[0];
  return rowToObj_(row, loc.cm);
}

function now_() { return new Date(); }

function stamp_(d) {
  if (!(d instanceof Date) || isNaN(d.getTime())) return '';
  return Utilities.formatDate(d, TZ, 'dd-MMM-yyyy HH:mm');
}

function ymd_(d) {
  if (!(d instanceof Date) || isNaN(d.getTime())) return '';
  return Utilities.formatDate(d, TZ, 'yyyy-MM-dd');
}

/** SlotDate Date ya "yyyy-MM-dd" string — Job board date match ke liye */
function slotDateKey_(v) {
  if (v instanceof Date && !isNaN(v.getTime())) return ymd_(v);
  var s = String(v || '').trim();
  if (/^\d{4}-\d{2}-\d{2}/.test(s)) return s.slice(0, 10);
  var d = new Date(s);
  if (!isNaN(d.getTime())) return ymd_(d);
  return '';
}

/* ============================================================
   OPEN #1 + #2 HELPERS — ymd_ ke baad
   ============================================================ */

/** SlotTime kabhi Date ban jata hai (Sheets "10-12" ko date samajh leti hai). Label wapas lao. */
function slotTimeStr_(v) {
  if (v instanceof Date) {
    // Sheets ne "10-12" ko Oct 12 (month-day) bana diya — wapas label
    var m = v.getMonth() + 1, d = v.getDate();
    var slots = getCfgList_('SlotTimes');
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

/**
 * Mechanic filter (OPEN #1).
 *  - mechId khaali = admin / sab dikhao
 *  - Job pe Mechanic blank = sabko dikhao
 *  - ID ya naam match
 *  - Stale/unknown ID (jaise S26080414362908) = sabko dikhao taaki booking kho na jaye
 */
function mechMatch_(jobMech, mechId) {
  if (!mechId) return true;
  var jm = String(jobMech || '').trim();
  if (!jm) return true;
  var mid = String(mechId).trim();
  if (jm === mid) return true;
  if (jm.toUpperCase() === mid.toUpperCase()) return true;

  var mechs = activeMechanics_();
  var known = {};
  var nameOf = '';
  mechs.forEach(function (m) {
    known[String(m.id)] = true;
    known[String(m.id).toUpperCase()] = true;
    known[String(m.name).toUpperCase()] = true;
    if (String(m.id) === mid || String(m.id).toUpperCase() === mid.toUpperCase())
      nameOf = String(m.name || '');
  });
  if (nameOf && jm.toUpperCase() === nameOf.toUpperCase()) return true;

  // Stale/unknown mechanic id — show to everyone so booking is not lost
  if (!known[jm] && !known[jm.toUpperCase()]) return true;
  return false;
}

/** SlotTime hamesha plain text likho — Sheets auto-date na banaaye */
function writeSlotTime_(sh, cm, rowNum, slotTime) {
  if (!sh || !cm || cm.SlotTime === undefined) return;
  var cell = sh.getRange(rowNum, cm.SlotTime + 1);
  cell.setNumberFormat('@');
  cell.setValue(String(slotTime || ''));
}

/**
 * EK BAAR CHALAYEIN — purani Jobs sheets mein Date bane SlotTime theek karta hai.
 * Menu se ya editor se Run.
 */
function repairSlotTimes() {
  var ss = ss_();
  var out = [];
  ss.getSheets().forEach(function (sh) {
    if (!/^Jobs \d{4}-\d{2}$/.test(sh.getName())) return;
    if (sh.getLastRow() < 2) return;
    var cm = colMap_(sh);
    if (cm.SlotTime === undefined) {
      out.push(sh.getName() + ': SlotTime column nahi');
      return;
    }
    var col = cm.SlotTime + 1;
    sh.getRange(1, col, sh.getMaxRows(), 1).setNumberFormat('@');
    var nRows = sh.getLastRow() - 1;
    var vals = sh.getRange(2, col, nRows, 1).getValues();
    var fixed = 0;
    for (var i = 0; i < vals.length; i++) {
      var raw = vals[i][0];
      var s = slotTimeStr_(raw);
      if (raw instanceof Date || String(raw) !== s) {
        sh.getRange(i + 2, col).setNumberFormat('@').setValue(s);
        fixed++;
      } else if (s) {
        // pehle se label hai — phir bhi text format pakka karo
        sh.getRange(i + 2, col).setNumberFormat('@').setValue(s);
      }
    }
    out.push(sh.getName() + ': ' + fixed + ' slot theek / format set');
  });
  var msg = out.length ? out.join('\n') : 'Koi Jobs sheet nahi mili';
  Logger.log(msg);
  try {
    SpreadsheetApp.getUi().alert('SlotTime repair', msg, SpreadsheetApp.getUi().ButtonSet.OK);
  } catch (e) {}
  return msg;
}

/* ============================================================
   AUDIT / LOCK / JOB NO
   ============================================================ */

/** _Log: On | Who | Action | JobNo | Detail */
function audit_(action, jobNo, detail) {
  try {
    var sh = ss_().getSheetByName('_Log');
    if (!sh) return;
    sh.appendRow([
      now_(),
      Session.getActiveUser().getEmail() || 'portal',
      action || '',
      jobNo || '',
      detail || ''
    ]);
  } catch (e) {}
}

function withLock_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    return fn();
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

function nextJobNo_(dateObj) {
  var d = dateObj instanceof Date ? dateObj : new Date();
  var prefix = 'HC-' + Utilities.formatDate(d, TZ, 'yyMM') + '-';
  var sh = jobSheet_(d);
  var cm = colMap_(sh);
  var maxN = 0;
  if (sh.getLastRow() >= 2 && cm.JobNo !== undefined) {
    sh.getRange(2, cm.JobNo + 1, sh.getLastRow() - 1, 1).getValues().forEach(function (r) {
      var s = String(r[0] || '');
      if (s.indexOf(prefix) !== 0) return;
      var n = parseInt(s.slice(prefix.length), 10);
      if (!isNaN(n) && n > maxN) maxN = n;
    });
  }
  return prefix + pad3_(maxN + 1);
}

function pad3_(n) {
  var s = String(n);
  while (s.length < 3) s = '0' + s;
  return s;
}

/* ============================================================
   BOOKING CREATE / VALIDATE / SLOTS
   ============================================================ */

function apiCreateBooking(p) {
  p = p || {};
  return withLock_(function () {
    var err = validateBooking_(p);
    if (err) return { ok: false, msg: err };

    var slotDate = new Date(String(p.slotDate) + 'T00:00:00+05:30');
    if (isNaN(slotDate.getTime())) return { ok: false, msg: 'Date galat hai.' };

    var slotCheck = checkSlot_(slotDate, p.slotTime);
    if (!slotCheck.ok) return slotCheck;

    var sh = jobSheet_(slotDate);
    var cm = colMap_(sh);
    var jobNo = nextJobNo_(slotDate);
    var phone = normPhone_(p.phone);
    var reg = normReg_(p.regNo);
    var mech = resolveMechanicId_(p.mechanic || p.mechId || '');
    if (!mech) mech = defaultMechanic_() || '';
    var odoPrev = lastOdoFor_(reg);

    var width = Math.max(sh.getLastColumn(), (typeof JOB_COLS !== 'undefined' ? JOB_COLS.length : 0));
    var row = [];
    for (var i = 0; i < width; i++) row.push('');

    function put(col, val) {
      if (cm[col] !== undefined) row[cm[col]] = val;
    }

    put('JobNo', jobNo);
    put('BookedOn', now_());
    put('BookedBy', p.bookedBy || Session.getActiveUser().getEmail() || 'portal');
    put('Status', 'BOOKED');
    put('CustName', String(p.custName || '').trim());
    put('Phone', phone);
    put('RegNo', reg);
    put('Model', String(p.model || '').trim());
    put('HouseNo', String(p.houseNo || '').trim());
    put('Area', String(p.area || '').trim());
    put('Landmark', String(p.landmark || '').trim());
    put('MapLink', String(p.mapLink || '').trim());
    put('SiteContact', String(p.siteContact || '').trim());
    put('SiteNote', String(p.siteNote || '').trim());
    put('PlaceType', String(p.placeType || '').trim());
    put('SlotDate', slotDate);
    put('SlotTime', String(p.slotTime || ''));
    put('Complaint', String(p.complaint || '').trim());
    put('ServiceType', String(p.serviceType || '').trim());
    put('Mechanic', mech);
    put('MechNote', String(p.mechNote || '').trim());
    put('OdoPrev', odoPrev || '');
    if (p.rescheduledFrom) put('RescheduledFrom', p.rescheduledFrom);

    sh.appendRow(row);
    writeSlotTime_(sh, cm, sh.getLastRow(), p.slotTime);

    var msg = buildBookingMsg_(jobNo, p, slotDate);
    var wa = waLink_(phone, msg);

    audit_('BOOK', jobNo, p.custName + ' | ' + p.slotTime + ' | ' + mech);
    return {
      ok: true,
      jobNo: jobNo,
      waLink: wa,
      waMessage: msg,
      msg: 'Booking ho gayi: ' + jobNo
    };
  });
}

function validateBooking_(p) {
  if (!p) return 'Data nahi mila.';
  if (!String(p.custName || '').trim()) return 'Customer name zaroori hai.';
  var phone = normPhone_(p.phone);
  if (phone.length !== 10) return 'Phone 10 digit hona chahiye.';
  var reg = normReg_(p.regNo);
  if (!isValidReg_(reg)) return 'RegNo galat hai (jaise UP91AB1234).';
  if (!String(p.area || '').trim()) return 'Area chunein.';
  if (!String(p.slotDate || '').trim()) return 'Date chunein.';
  if (!String(p.slotTime || '').trim()) return 'Slot time chunein.';
  var slots = getCfgList_('SlotTimes');
  if (slots.indexOf(String(p.slotTime)) < 0) return 'Slot time list mein nahi hai.';
  if (!String(p.serviceType || '').trim()) return 'Service type chunein.';
  return '';
}

function checkSlot_(slotDate, slotTime) {
  var sh = ss_().getSheetByName(jobSheetName_(slotDate));
  if (!sh || sh.getLastRow() < 2) return { ok: true };

  var cm = colMap_(sh);
  var rows = sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues();
  var dayKey = ymd_(slotDate);
  var dead = ['CANCELLED', 'VOID', 'RESCHEDULED'];
  var dayCount = 0, slotCount = 0;
  var want = String(slotTime);

  rows.forEach(function (r) {
    var st = String(r[cm.Status]);
    if (dead.indexOf(st) > -1) return;
    var sd = r[cm.SlotDate];
    if (!(sd instanceof Date) || ymd_(sd) !== dayKey) return;
    dayCount++;
    if (slotTimeStr_(r[cm.SlotTime]) === want) slotCount++;
  });

  if (slotCount >= getCfgNum_('SlotCapacity', 1))
    return { ok: false, msg: 'Ye slot bhar gaya hai. Doosra samay chunein.' };
  if (dayCount >= getCfgNum_('MaxJobsPerDay', 4))
    return { ok: false, msg: 'Is din ke saare slot bhar gaye. Agla din chunein.' };
  return { ok: true };
}

function apiSlotStatus(dateStr) {
  var d = new Date(dateStr + 'T00:00:00+05:30');
  var slots = getCfgList_('SlotTimes');
  var cap = getCfgNum_('SlotCapacity', 1);
  var maxDay = getCfgNum_('MaxJobsPerDay', 4);

  var sh = ss_().getSheetByName(jobSheetName_(d));
  var used = {}, dayTotal = 0, sameArea = {};

  if (sh && sh.getLastRow() > 1) {
    var cm = colMap_(sh);
    var dead = ['CANCELLED', 'VOID', 'RESCHEDULED'];
    sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues().forEach(function (r) {
      if (dead.indexOf(String(r[cm.Status])) > -1) return;
      var sd = r[cm.SlotDate];
      if (!(sd instanceof Date) || ymd_(sd) !== dateStr) return;
      var t = slotTimeStr_(r[cm.SlotTime]);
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

/* ============================================================
   MECHANIC JOB BOARD
   ============================================================ */

function apiMechanicJobs(mechId, dateStr, mechName) {
  var d = dateStr ? new Date(dateStr + 'T00:00:00+05:30') : new Date();
  var key = ymd_(d);
  var sh = ss_().getSheetByName(jobSheetName_(d));
  var out = [];

  if (sh && sh.getLastRow() > 1) {
    var cm = colMap_(sh);
    var order = getCfgList_('SlotTimes');
    sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues().forEach(function (r) {
      var o = rowToObj_(r, cm);
      // Daybook bookings kabhi SlotDate string / timezone se hide ho jaate the
      if (slotDateKey_(o.SlotDate) !== key) return;
      if (['CANCELLED', 'VOID', 'RESCHEDULED'].indexOf(String(o.Status)) > -1) return;
      // id YA name se match (Sameer name vs SAMEER id)
      if (!mechMatch_(o.Mechanic, mechId) && !mechMatch_(o.Mechanic, mechName)) return;
      out.push(slimJob_(o));
    });
    out.sort(function (a, b) { return order.indexOf(a.SlotTime) - order.indexOf(b.SlotTime); });
  }

  return {
    date: key,
    dateLabel: Utilities.formatDate(d, TZ, 'dd MMM yyyy'),
    jobs: out,
    cfg: {
      payModes: getCfgList_('PayModes'),
      notDone: getCfgList_('NotDoneReasons'),
      minPhotos: getCfgNum_('MinAfterPhotos', 0),
      maxW: getCfgNum_('PhotoMaxWidth', 1280),
      quality: getCfgNum_('PhotoQuality', 0.7),
      odoJump: getCfgNum_('OdoJumpAlert', 3000),
      dealer: getCfg_('DealerName', 'Shri Baba Ji TVS')
    }
  };
}

function slimJob_(o) {
  return {
    JobNo: o.JobNo, CustName: o.CustName, Phone: o.Phone,
    RegNo: o.RegNo, Model: o.Model,
    HouseNo: o.HouseNo, Area: o.Area, Landmark: o.Landmark,
    MapLink: o.MapLink, SiteContact: o.SiteContact, SiteNote: o.SiteNote,
    SlotTime: slotTimeStr_(o.SlotTime), Complaint: o.Complaint, ServiceType: o.ServiceType,
    MechNote: o.MechNote, OdoPrev: o.OdoPrev, OdoReading: o.OdoReading,
    Amount: o.Amount, PayMode: o.PayMode, Status: o.Status,
    Mechanic: o.Mechanic || '',
    ConfirmedOn: o.ConfirmedOn ? stamp_(o.ConfirmedOn) : '',
    ArriveOn: o.ArriveOn ? stamp_(o.ArriveOn) : '',
    CompletedOn: o.CompletedOn ? stamp_(o.CompletedOn) : ''
  };
}

/* ============================================================
   JOB STATUS TRANSITIONS
   ============================================================ */

function apiConfirmJob(jobNo, mechId) {
  return withLock_(function () {
    var loc = findJob_(jobNo);
    if (!loc) return { ok: false, msg: 'Job nahi mili.' };
    var st = String(loc.obj.Status || '');
    if (st !== 'BOOKED')
      return { ok: false, msg: 'Confirm sirf BOOKED pe. Ab: ' + st };
    var patch = { Status: 'CONFIRMED', ConfirmedOn: now_() };
    if (mechId) patch.Mechanic = mechId;
    setCells_(loc, patch);
    audit_('CONFIRM', jobNo, mechId || '');
    return { ok: true, msg: 'Confirmed', job: slimJob_(getJobObj_(loc)) };
  });
}

function apiDepart(jobNo) {
  return withLock_(function () {
    var loc = findJob_(jobNo);
    if (!loc) return { ok: false, msg: 'Job nahi mili.' };
    var st = String(loc.obj.Status || '');
    if (st !== 'CONFIRMED')
      return { ok: false, msg: 'Depart sirf CONFIRMED pe. Ab: ' + st };
    setCells_(loc, { Status: 'ENROUTE', EnrouteOn: now_() });
    audit_('DEPART', jobNo, '');
    return { ok: true, msg: 'Enroute', job: slimJob_(getJobObj_(loc)) };
  });
}

function apiArrive(jobNo) {
  return withLock_(function () {
    var loc = findJob_(jobNo);
    if (!loc) return { ok: false, msg: 'Job nahi mili.' };
    var st = String(loc.obj.Status || '');
    if (['CONFIRMED', 'ENROUTE'].indexOf(st) < 0)
      return { ok: false, msg: 'Arrive is status pe nahi. Ab: ' + st };
    setCells_(loc, { Status: 'ARRIVED', ArriveOn: now_() });
    audit_('ARRIVE', jobNo, '');
    return { ok: true, msg: 'Arrived', job: slimJob_(getJobObj_(loc)) };
  });
}

function apiCompleteJob(p) {
  p = p || {};
  return withLock_(function () {
    var loc = findJob_(p.jobNo);
    if (!loc) return { ok: false, msg: 'Job nahi mili.' };
    var st = String(loc.obj.Status || '');
    if (['ARRIVED', 'ENROUTE', 'CONFIRMED'].indexOf(st) < 0)
      return { ok: false, msg: 'Complete is status pe nahi. Ab: ' + st };

    var amount = Number(p.amount);
    if (isNaN(amount) || amount < 0) return { ok: false, msg: 'Amount galat.' };
    var pay = String(p.payMode || '').trim();
    var modes = getCfgList_('PayModes');
    if (modes.indexOf(pay) < 0) return { ok: false, msg: 'Pay mode galat.' };

    var odo = Number(p.odoReading != null && p.odoReading !== '' ? p.odoReading : p.odo);
    if (isNaN(odo) || odo < 0) return { ok: false, msg: 'Odo reading galat.' };

    var minPhotos = getCfgNum_('MinAfterPhotos', 0);
    var photoCount = Number(p.photoCount || 0);
    if (minPhotos > 0 && photoCount < minPhotos)
      return { ok: false, msg: 'Kam se kam ' + minPhotos + ' after photos chahiye.' };

    var cashId = '';
    if (amount > 0) {
      cashId = appendCash_({
        jobNo: p.jobNo,
        amount: amount,
        payMode: pay,
        upiRef: p.upiRef || '',
        note: p.mechNote || p.workDone || ''
      });
    }

    var noteBits = [];
    if (p.workDone) noteBits.push(String(p.workDone));
    if (p.partsNote) noteBits.push('Parts: ' + String(p.partsNote));
    if (p.mechNote) noteBits.push(String(p.mechNote));
    var mechNote = noteBits.join(' | ') || String(loc.obj.MechNote || '');

    setCells_(loc, {
      Status: 'COMPLETED',
      CompletedOn: now_(),
      Amount: amount,
      PayMode: pay,
      OdoReading: odo,
      MechNote: mechNote,
      CashId: cashId || loc.obj.CashId || ''
    });
    audit_('COMPLETE', p.jobNo, amount + ' ' + pay + ' odo=' + odo);
    return { ok: true, msg: 'Job complete', job: slimJob_(getJobObj_(loc)), cashId: cashId };
  });
}

function apiNotDone(jobNo, reason, note) {
  return withLock_(function () {
    var loc = findJob_(jobNo);
    if (!loc) return { ok: false, msg: 'Job nahi mili.' };
    var st = String(loc.obj.Status || '');
    if (LIVE_STATUS.indexOf(st) < 0)
      return { ok: false, msg: 'Not-done is status pe nahi. Ab: ' + st };
    var reasons = getCfgList_('NotDoneReasons');
    var r = String(reason || '').trim();
    if (reasons.length && reasons.indexOf(r) < 0)
      return { ok: false, msg: 'Reason list se chunein.' };
    setCells_(loc, {
      Status: 'NOT_AVAILABLE',
      NotDoneReason: r,
      MechNote: String(note || ''),
      CompletedOn: now_()
    });
    audit_('NOT_DONE', jobNo, r);
    return { ok: true, msg: 'Marked not done', job: slimJob_(getJobObj_(loc)) };
  });
}

/* ============================================================
   PHOTOS (Drive)
   ============================================================ */

function apiSavePhoto(jobNo, kind, base64, fileName) {
  if (!jobNo || !base64) return { ok: false, msg: 'Photo data nahi.' };
  var loc = findJob_(jobNo);
  if (!loc) return { ok: false, msg: 'Job nahi mili.' };

  var raw = String(base64);
  var comma = raw.indexOf(',');
  if (comma > -1) raw = raw.slice(comma + 1);
  var bytes = Utilities.base64Decode(raw);
  var mime = 'image/jpeg';
  var name = String(fileName || (kind || 'photo') + '_' + jobNo + '_' + Date.now() + '.jpg');
  var blob = Utilities.newBlob(bytes, mime, name);

  var folder = jobFolder_(jobNo);
  var file = folder.createFile(blob);
  try {
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch (e) {}

  var photoId = 'PH-' + Utilities.formatDate(now_(), TZ, 'yyMMddHHmmss') + '-' + String(Math.floor(Math.random() * 900 + 100));
  var photosSh = ss_().getSheetByName('_Photos');
  if (photosSh) {
    // PhotoId | JobNo | Kind | DriveFileId | Url | UploadedOn | UploadedBy | Note
    photosSh.appendRow([
      photoId, jobNo, kind || '', file.getId(), file.getUrl(),
      now_(), Session.getActiveUser().getEmail() || 'portal', name
    ]);
  }
  audit_('PHOTO', jobNo, (kind || '') + ' ' + name);
  return { ok: true, photoId: photoId, url: file.getUrl(), id: file.getId() };
}

function jobFolder_(jobNo) {
  var rootId = getCfg_('DriveRootId', '');
  var root;
  if (rootId) {
    try { root = DriveApp.getFolderById(rootId); } catch (e) { root = null; }
  }
  if (!root) {
    var rootName = 'TVS Home Care Photos — Shri Baba Ji TVS';
    var parents = DriveApp.getFoldersByName(rootName);
    root = parents.hasNext() ? parents.next() : DriveApp.createFolder(rootName);
  }
  return folderByName_(root, String(jobNo));
}

function folderByName_(parent, name) {
  var it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}

/* ============================================================
   CASH / VERIFY
   _Cash: CashId | JobNo | OnDate | Amount | PayMode | UpiRef | EnteredBy | EnteredOn | DaybookLinked | Note
   ============================================================ */

function nextCashId_() {
  return 'CASH-' + Utilities.formatDate(now_(), TZ, 'yyMMddHHmmss') + '-' + String(Math.floor(Math.random() * 900 + 100));
}

function appendCash_(p) {
  var sh = ss_().getSheetByName('_Cash');
  if (!sh) return '';
  var id = nextCashId_();
  sh.appendRow([
    id,
    p.jobNo || '',
    p.onDate || now_(),
    Number(p.amount) || 0,
    p.payMode || '',
    p.upiRef || '',
    Session.getActiveUser().getEmail() || 'portal',
    now_(),
    '',
    p.note || ''
  ]);
  return id;
}

function apiDayCash(dateStr) {
  var key = dateStr || ymd_(now_());
  var sh = ss_().getSheetByName('_Cash');
  var rows = [];
  if (sh && sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues().forEach(function (r) {
      var d = r[2]; // OnDate
      var dk = d instanceof Date ? ymd_(d) : String(d).slice(0, 10);
      if (dk !== key) return;
      rows.push({
        cashId: r[0], jobNo: r[1], date: dk,
        amount: r[3], payMode: r[4], upiRef: r[5],
        enteredBy: r[6],
        enteredOn: r[7] ? stamp_(r[7]) : '',
        daybookLinked: r[8], note: r[9]
      });
    });
  }
  return { date: key, rows: rows };
}

function apiSubmitCash(p) {
  p = p || {};
  var id = appendCash_({
    jobNo: p.jobNo || '',
    onDate: p.date ? new Date(p.date + 'T00:00:00+05:30') : now_(),
    amount: p.amount,
    payMode: p.payMode || 'Cash',
    upiRef: p.upiRef || '',
    note: p.note || ''
  });
  if (!id) return { ok: false, msg: '_Cash sheet nahi.' };
  if (p.jobNo) {
    var loc = findJob_(p.jobNo);
    if (loc) setCells_(loc, { CashId: id });
  }
  audit_('CASH', p.jobNo || '', id + ' ' + (p.amount || ''));
  return { ok: true, cashId: id, msg: 'Cash submit ho gaya' };
}

function hcPendingVerify() {
  var out = [];
  var ss = ss_();
  ss.getSheets().forEach(function (sh) {
    if (!/^Jobs \d{4}-\d{2}$/.test(sh.getName())) return;
    if (sh.getLastRow() < 2) return;
    var cm = colMap_(sh);
    sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues().forEach(function (r) {
      var o = rowToObj_(r, cm);
      if (String(o.Status) !== 'COMPLETED') return;
      out.push({
        JobNo: o.JobNo,
        CustName: o.CustName,
        Phone: o.Phone,
        RegNo: o.RegNo,
        Model: o.Model,
        Area: o.Area,
        SlotDate: o.SlotDate instanceof Date ? ymd_(o.SlotDate) : '',
        SlotTime: slotTimeStr_(o.SlotTime),
        Amount: o.Amount,
        PayMode: o.PayMode,
        Mechanic: o.Mechanic || '',
        CompletedOn: o.CompletedOn ? stamp_(o.CompletedOn) : '',
        ServiceType: o.ServiceType,
        Complaint: o.Complaint,
        CashId: o.CashId || '',
        DMSJobCard: o.DMSJobCard || ''
      });
    });
  });
  out.sort(function (a, b) { return String(a.JobNo) < String(b.JobNo) ? 1 : -1; });
  // Admin.html: list.length / list.forEach — raw ARRAY chahiye (object → spinner forever)
  return out;
}

function hcMarkVerified(jobNo, daybookRefOrBy, byWhom) {
  return withLock_(function () {
    var loc = findJob_(jobNo);
    if (!loc) return { ok: false, msg: 'Job nahi mili.' };
    if (String(loc.obj.Status) !== 'COMPLETED')
      return { ok: false, msg: 'Verify sirf COMPLETED pe. Ab: ' + loc.obj.Status };
    var by = byWhom || daybookRefOrBy || Session.getActiveUser().getEmail() || 'admin';
    var patch = {
      Status: 'VERIFIED',
      VerifiedOn: now_(),
      VerifiedBy: String(by)
    };
    // 2nd arg Daybook ref ho to CashId mein
    if (byWhom && daybookRefOrBy) patch.CashId = String(daybookRefOrBy);
    setCells_(loc, patch);
    audit_('VERIFY', jobNo, by);
    return { ok: true, msg: 'Verified', job: slimJob_(getJobObj_(loc)) };
  });
}

function hcCreateBooking(payload) { return apiCreateBooking(payload); }

/* ============================================================
   REPORTS / ADMIN FORM
   ============================================================ */

function apiAreaReport(fromStr, toStr) {
  var from = fromStr ? new Date(fromStr + 'T00:00:00+05:30') : new Date();
  var to = toStr ? new Date(toStr + 'T23:59:59+05:30') : new Date();
  var byArea = {};
  var ss = ss_();
  ss.getSheets().forEach(function (sh) {
    if (!/^Jobs \d{4}-\d{2}$/.test(sh.getName())) return;
    if (sh.getLastRow() < 2) return;
    var cm = colMap_(sh);
    sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues().forEach(function (r) {
      var o = rowToObj_(r, cm);
      if (slotDateKey_(o.SlotDate) === '') return;
      var sd = o.SlotDate instanceof Date ? o.SlotDate : new Date(slotDateKey_(o.SlotDate) + 'T12:00:00+05:30');
      if (sd < from || sd > to) return;
      if (['CANCELLED', 'VOID'].indexOf(String(o.Status)) > -1) return;
      var a = String(o.Area || '—');
      if (!byArea[a]) byArea[a] = { area: a, total: 0, done: 0, missed: 0, amount: 0 };
      byArea[a].total++;
      if (String(o.Status) === 'COMPLETED' || String(o.Status) === 'VERIFIED') {
        byArea[a].done++;
        byArea[a].amount += Number(o.Amount) || 0;
      } else if (String(o.Status) === 'NOT_AVAILABLE') {
        byArea[a].missed++;
      }
    });
  });
  // Admin.html expects ARRAY with .done / .avgAmount
  return Object.keys(byArea).map(function (k) {
    var r = byArea[k];
    r.avgAmount = r.done ? Math.round(r.amount / r.done) : 0;
    r.avgMins = '';
    return r;
  }).sort(function (a, b) { return b.total - a.total; });
}

function apiChangeReport(fromStr, toStr) {
  var from = fromStr ? new Date(fromStr + 'T00:00:00+05:30') : new Date();
  var to = toStr ? new Date(toStr + 'T23:59:59+05:30') : new Date();
  var cancel = 0, resch = 0;
  var byWhoMap = {}, reasons = {};
  var ss = ss_();
  ss.getSheets().forEach(function (sh) {
    if (!/^Jobs \d{4}-\d{2}$/.test(sh.getName())) return;
    if (sh.getLastRow() < 2) return;
    var cm = colMap_(sh);
    sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues().forEach(function (r) {
      var o = rowToObj_(r, cm);
      var st = String(o.Status || '');
      if (['CANCELLED', 'VOID', 'RESCHEDULED', 'NOT_AVAILABLE'].indexOf(st) < 0) return;
      var sd = o.SlotDate instanceof Date ? o.SlotDate : null;
      if (sd && (sd < from || sd > to)) return;
      if (st === 'CANCELLED' || st === 'VOID') cancel++;
      if (st === 'RESCHEDULED') resch++;
      var who = String(o.ChangedBy || o.BookedBy || '—');
      if (!byWhoMap[who]) byWhoMap[who] = { who: who, total: 0, late: 0 };
      byWhoMap[who].total++;
      if (o.LateChange && String(o.LateChange).toUpperCase() !== 'NO' && String(o.LateChange) !== '')
        byWhoMap[who].late++;
      var reason = String(o.CancelReason || o.ChangeReason || o.NotDoneReason || '').trim() || '—';
      reasons[reason] = (reasons[reason] || 0) + 1;
    });
  });
  // Admin.html expects { cancel, resch, byWho, reasons }
  return {
    cancel: cancel,
    resch: resch,
    byWho: Object.keys(byWhoMap).map(function (k) { return byWhoMap[k]; }),
    reasons: reasons
  };
}

function apiVerifyPin(pin) {
  var want = String(getCfg_('AdminPIN', '') || '');
  return { ok: String(pin || '') === want };
}

function apiBookingForm() {
  var lead = getCfgNum_('BookingLeadDays', 7);
  var today = new Date();
  var dates = [];
  for (var i = 0; i <= lead; i++) {
    var d = new Date(today.getFullYear(), today.getMonth(), today.getDate() + i);
    dates.push({
      value: ymd_(d),
      label: Utilities.formatDate(d, TZ, 'EEE dd MMM')
    });
  }
  return {
    dealer: getCfg_('DealerName', 'Shri Baba Ji TVS'),
    city: getCfg_('City', 'Orai'),
    pincode: getCfg_('Pincode', '285001'),
    slots: getCfgList_('SlotTimes'),
    serviceTypes: getCfgList_('ServiceTypes'),
    placeTypes: getCfgList_('PlaceTypes'),
    payModes: getCfgList_('PayModes'),
    notDone: getCfgList_('NotDoneReasons'),
    cancelReasons: getCfgList_('CancelReasons'),
    changeReasons: getCfgList_('ChangeReasons'),
    areas: activeAreas_(),
    mechanics: activeMechanics_(),
    dates: dates,
    leadDays: lead,
    maxDay: getCfgNum_('MaxJobsPerDay', 4),
    slotCap: getCfgNum_('SlotCapacity', 1)
  };
}

/** _Areas: Area | Active | Sort | Note — Admin expects STRING list (not objects) */
function activeAreas_() {
  var sh = ss_().getSheetByName('_Areas');
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues()
    .filter(function (r) { return r[0] && String(r[1]).toUpperCase() !== 'NO'; })
    .sort(function (a, b) { return (Number(a[2]) || 0) - (Number(b[2]) || 0); })
    .map(function (r) { return String(r[0]).trim(); });
}

/** Local _Mechanics — defined in Mechanics_FromDaybook.gs (Bug B fix). Runtime wahi use hota hai. */

function defaultMechanic_() {
  var list = activeMechanics_();
  return list.length ? list[0].id : '';
}

/** Admin/Daybook se aaya mechanic id YA name → local MechId */
function resolveMechanicId_(raw) {
  var want = String(raw || '').trim();
  if (!want) return '';
  var list = activeMechanics_();
  for (var i = 0; i < list.length; i++) {
    var m = list[i];
    if (String(m.id) === want || String(m.id).toUpperCase() === want.toUpperCase()) return String(m.id);
    if (String(m.name || '').toUpperCase() === want.toUpperCase()) return String(m.id);
  }
  return want; // unknown — store as-is (mechMatch_ stale → show all / name match)
}

function apiLookupPhone(phone) {
  var want = normPhone_(phone);
  if (want.length !== 10) return null;
  var hits = [];
  var ss = ss_();
  ss.getSheets().forEach(function (sh) {
    if (!/^Jobs \d{4}-\d{2}$/.test(sh.getName())) return;
    if (sh.getLastRow() < 2) return;
    var cm = colMap_(sh);
    sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues().forEach(function (r) {
      var o = rowToObj_(r, cm);
      if (normPhone_(o.Phone) !== want) return;
      hits.push(o);
    });
  });
  if (!hits.length) return null;
  // newest JobNo pehle
  hits.sort(function (a, b) { return String(a.JobNo) < String(b.JobNo) ? 1 : -1; });
  var o = hits[0];
  // Admin.html expects flat camelCase fields
  return {
    custName: o.CustName || '',
    regNo: o.RegNo || '',
    model: o.Model || '',
    houseNo: o.HouseNo || '',
    area: o.Area || '',
    landmark: o.Landmark || '',
    mapLink: o.MapLink || '',
    siteContact: o.SiteContact || '',
    siteNote: o.SiteNote || '',
    placeType: o.PlaceType || '',
    lastVisit: o.SlotDate instanceof Date ? ymd_(o.SlotDate) : '',
    lastOdo: o.OdoReading || o.OdoPrev || '',
    lastJob: o.JobNo || ''
  };
}

function lastOdoFor_(regNo) {
  var want = normReg_(regNo);
  if (!want) return '';
  var best = '', bestJob = '';
  var ss = ss_();
  ss.getSheets().forEach(function (sh) {
    if (!/^Jobs \d{4}-\d{2}$/.test(sh.getName())) return;
    if (sh.getLastRow() < 2) return;
    var cm = colMap_(sh);
    sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues().forEach(function (r) {
      var o = rowToObj_(r, cm);
      if (normReg_(o.RegNo) !== want) return;
      if (o.OdoReading === '' || o.OdoReading === null || o.OdoReading === undefined) return;
      var jn = String(o.JobNo || '');
      if (jn > bestJob) {
        bestJob = jn;
        best = o.OdoReading;
      }
    });
  });
  return best;
}

/* ============================================================
   CANCEL / RESCHEDULE / VOID
   ============================================================ */

var LIVE_STATUS = ['BOOKED', 'CONFIRMED', 'ENROUTE', 'ARRIVED'];

function apiCancelJob(jobNo, reason, note) {
  return withLock_(function () {
    var loc = findJob_(jobNo);
    if (!loc) return { ok: false, msg: 'Job nahi mili.' };
    var st = String(loc.obj.Status || '');
    if (LIVE_STATUS.indexOf(st) < 0)
      return { ok: false, msg: 'Cancel is status pe nahi. Ab: ' + st };
    var reasons = getCfgList_('CancelReasons');
    var r = String(reason || '').trim();
    if (reasons.length && reasons.indexOf(r) < 0)
      return { ok: false, msg: 'Cancel reason list se chunein.' };
    setCells_(loc, {
      Status: 'CANCELLED',
      CancelReason: r,
      MechNote: String(note || loc.obj.MechNote || ''),
      CompletedOn: now_()
    });
    audit_('CANCEL', jobNo, r);
    return { ok: true, msg: 'Cancelled', job: slimJob_(getJobObj_(loc)) };
  });
}

function apiRescheduleJob(jobNo, newDateStr, newSlotTime, reason) {
  // Pehle validate (lock ke bahar find OK); create+close ek hi lock mein
  // taaki nested withLock_ deadlock na ho
  return withLock_(function () {
    var loc = findJob_(jobNo);
    if (!loc) return { ok: false, msg: 'Job nahi mili.' };
    var st = String(loc.obj.Status || '');
    if (LIVE_STATUS.indexOf(st) < 0)
      return { ok: false, msg: 'Reschedule is status pe nahi. Ab: ' + st };

    var slotDate = new Date(String(newDateStr) + 'T00:00:00+05:30');
    if (isNaN(slotDate.getTime())) return { ok: false, msg: 'Nayi date galat.' };
    var slotCheck = checkSlot_(slotDate, newSlotTime);
    if (!slotCheck.ok) return slotCheck;

    var o = loc.obj;
    var payload = {
      custName: o.CustName,
      phone: o.Phone,
      regNo: o.RegNo,
      model: o.Model,
      houseNo: o.HouseNo,
      area: o.Area,
      landmark: o.Landmark,
      mapLink: o.MapLink,
      placeType: o.PlaceType,
      siteContact: o.SiteContact,
      siteNote: o.SiteNote,
      slotDate: ymd_(slotDate),
      slotTime: newSlotTime,
      complaint: o.Complaint,
      serviceType: o.ServiceType,
      mechanic: o.Mechanic,
      mechNote: 'Rescheduled from ' + jobNo,
      bookedBy: 'reschedule',
      rescheduledFrom: jobNo
    };
    var err = validateBooking_(payload);
    if (err) return { ok: false, msg: err };

    // Inline create (already inside lock — apiCreateBooking mat call karo)
    var sh = jobSheet_(slotDate);
    var cm = colMap_(sh);
    var newJobNo = nextJobNo_(slotDate);
    var phone = normPhone_(payload.phone);
    var reg = normReg_(payload.regNo);
    var width = Math.max(sh.getLastColumn(), (typeof JOB_COLS !== 'undefined' ? JOB_COLS.length : 0));
    var row = [];
    for (var i = 0; i < width; i++) row.push('');
    function put(col, val) { if (cm[col] !== undefined) row[cm[col]] = val; }
    put('JobNo', newJobNo);
    put('BookedOn', now_());
    put('BookedBy', 'reschedule');
    put('Status', 'BOOKED');
    put('CustName', String(payload.custName || '').trim());
    put('Phone', phone);
    put('RegNo', reg);
    put('Model', String(payload.model || '').trim());
    put('HouseNo', String(payload.houseNo || '').trim());
    put('Area', String(payload.area || '').trim());
    put('Landmark', String(payload.landmark || '').trim());
    put('MapLink', String(payload.mapLink || '').trim());
    put('SiteContact', String(payload.siteContact || '').trim());
    put('SiteNote', String(payload.siteNote || '').trim());
    put('PlaceType', String(payload.placeType || '').trim());
    put('SlotDate', slotDate);
    put('SlotTime', String(newSlotTime || ''));
    put('Complaint', String(payload.complaint || '').trim());
    put('ServiceType', String(payload.serviceType || '').trim());
    put('Mechanic', payload.mechanic || '');
    put('MechNote', payload.mechNote || '');
    put('OdoPrev', lastOdoFor_(reg) || '');
    put('RescheduledFrom', jobNo);
    sh.appendRow(row);
    writeSlotTime_(sh, cm, sh.getLastRow(), newSlotTime);

    setCells_(loc, {
      Status: 'RESCHEDULED',
      ChangeReason: String(reason || ''),
      ChangedBy: Session.getActiveUser().getEmail() || 'portal',
      ChangedOn: now_(),
      RescheduledTo: newJobNo,
      CompletedOn: now_()
    });

    var wa = waLink_(phone, buildBookingMsg_(newJobNo, payload, slotDate));
    audit_('RESCHEDULE', jobNo, '→ ' + newJobNo + ' ' + newDateStr + ' ' + newSlotTime);
    return {
      ok: true,
      msg: 'Rescheduled → ' + newJobNo,
      oldJobNo: jobNo,
      jobNo: newJobNo,
      waLink: wa
    };
  });
}

function apiVoidJob(jobNo, reason) {
  return withLock_(function () {
    var loc = findJob_(jobNo);
    if (!loc) return { ok: false, msg: 'Job nahi mili.' };
    var st = String(loc.obj.Status || '');
    if (st === 'VERIFIED') return { ok: false, msg: 'VERIFIED void nahi hota.' };
    setCells_(loc, {
      Status: 'VOID',
      CancelReason: String(reason || 'void'),
      CompletedOn: now_()
    });
    audit_('VOID', jobNo, reason || '');
    return { ok: true, msg: 'Voided', job: slimJob_(getJobObj_(loc)) };
  });
}

/* ============================================================
   NORMALIZE / WHATSAPP
   ============================================================ */

function normPhone_(p) {
  var s = String(p || '').replace(/\D/g, '');
  if (s.length === 12 && s.indexOf('91') === 0) s = s.slice(2);
  if (s.length === 11 && s.charAt(0) === '0') s = s.slice(1);
  return s;
}

function normReg_(r) {
  return String(r || '').toUpperCase().replace(/[^A-Z0-9]/g, '');
}

function isValidReg_(r) {
  var s = normReg_(r);
  // India plate: 2 letters + 1-2 digits + optional letters + 1-4 digits
  return /^[A-Z]{2}\d{1,2}[A-Z]{0,3}\d{1,4}$/.test(s) && s.length >= 6 && s.length <= 11;
}

function feedbackUrl_(job) {
  var base = getCfg_('FeedbackBaseUrl', '');
  if (!base) return '';
  var jn = typeof job === 'string' ? job : (job && job.JobNo) || '';
  return base + (base.indexOf('?') > -1 ? '&' : '?') + 'job=' + encodeURIComponent(jn);
}

function buildBookingMsg_(jobNo, p, slotDate) {
  var dealer = getCfg_('DealerName', 'Shri Baba Ji TVS');
  var city = getCfg_('City', 'Orai');
  var dateLabel = Utilities.formatDate(slotDate, TZ, 'dd MMM yyyy (EEE)');
  var lines = [
    dealer + ' — Home Care booking confirm',
    'Job: ' + jobNo,
    'Name: ' + String(p.custName || '').trim(),
    'Vehicle: ' + normReg_(p.regNo) + (p.model ? (' / ' + p.model) : ''),
    'Date: ' + dateLabel,
    'Slot: ' + String(p.slotTime || ''),
    'Area: ' + String(p.area || ''),
    p.houseNo ? ('House: ' + p.houseNo) : '',
    p.complaint ? ('Issue: ' + p.complaint) : '',
    'Service: ' + String(p.serviceType || ''),
    '',
    'Mechanic visit se pehle call karega. ' + city + ' — ' + dealer
  ];
  return lines.filter(function (x) { return x !== ''; }).join('\n');
}

function waLink_(phone, msg) {
  var ph = normPhone_(phone);
  if (ph.length === 10) ph = '91' + ph;
  return 'https://wa.me/' + ph + '?text=' + encodeURIComponent(msg || '');
}

/* ============================================================
   DEBUG (editor se Run)
   ============================================================ */

function hcDebugJobs() {
  try {
    var r = apiMechanicJobs('', null);
    Logger.log('TODAY board date=' + (r && r.date) + ' jobs=' + (r && r.jobs ? r.jobs.length : 'NULL'));
    if (r && r.jobs) {
      r.jobs.forEach(function (j) {
        Logger.log(j.JobNo + ' | ' + j.SlotTime + ' | ' + j.Mechanic + ' | ' + j.Status);
      });
    }
    // Sheet mein raw rows (date filter ignore) — Daybook booking sheet mein hai ya nahi
    var sh = ss_().getSheetByName(jobSheetName_(new Date()));
    if (sh && sh.getLastRow() > 1) {
      var cm = colMap_(sh);
      Logger.log('--- raw sheet ' + sh.getName() + ' last rows ---');
      var rows = sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues();
      var start = Math.max(0, rows.length - 8);
      for (var i = start; i < rows.length; i++) {
        var o = rowToObj_(rows[i], cm);
        Logger.log(o.JobNo + ' | SlotDate=' + slotDateKey_(o.SlotDate) + ' rawType=' +
          (o.SlotDate instanceof Date ? 'Date' : typeof o.SlotDate) +
          ' | ' + slotTimeStr_(o.SlotTime) + ' | Mech=' + o.Mechanic + ' | ' + o.Status);
      }
    }
  } catch (e) {
    Logger.log('ERROR: ' + e.message + ' | ' + e.stack);
  }
}

/** Purani Daybook staff Mechanic IDs blank karo taaki jobs sabko dikhen */
function repairStaleMechanics() {
  var ss = ss_();
  var mechs = activeMechanics_();
  var known = {};
  mechs.forEach(function (m) {
    known[String(m.id)] = true;
    known[String(m.id).toUpperCase()] = true;
    known[String(m.name).toUpperCase()] = true;
  });
  var fixed = 0;
  ss.getSheets().forEach(function (sh) {
    if (!/^Jobs \d{4}-\d{2}$/.test(sh.getName())) return;
    if (sh.getLastRow() < 2) return;
    var cm = colMap_(sh);
    if (cm.Mechanic === undefined) return;
    var col = cm.Mechanic + 1;
    var vals = sh.getRange(2, col, sh.getLastRow() - 1, 1).getValues();
    for (var i = 0; i < vals.length; i++) {
      var jm = String(vals[i][0] || '').trim();
      if (!jm) continue;
      if (known[jm] || known[jm.toUpperCase()]) continue;
      sh.getRange(i + 2, col).setValue('');
      fixed++;
    }
  });
  var msg = 'Stale Mechanic blank: ' + fixed + ' rows';
  Logger.log(msg);
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) {}
  return msg;
}
