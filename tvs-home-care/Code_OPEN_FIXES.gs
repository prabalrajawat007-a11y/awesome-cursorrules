/**
 * TVS HOME CARE — OPEN #1 + #2 surgical patches
 *
 * LAGANE KA TAREEKA (Code.gs mein):
 *  1. Neeche "ADD THESE HELPERS" wala block — `ymd_` ke baad paste karo
 *  2. Phir listed functions ko Code.gs mein REPLACE karo (poora function)
 *  3. Editor se ek baar repairSlotTimes() RUN karo
 *  4. Deploy → New version
 *
 * OPEN #1: Mechanic filter — blank/stale ID wale jobs chhupte nahi
 * OPEN #2: SlotTime text format — Sheets "10-12" ko date nahi banayegi
 */

/* ============================================================
   ADD THESE HELPERS — Code.gs mein ymd_() ke baad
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
   REPLACE — checkSlot_  (SlotTime compare text se)
   ============================================================ */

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


/* ============================================================
   REPLACE — apiSlotStatus
   ============================================================ */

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
   REPLACE — apiMechanicJobs  (OPEN #1 filter + SlotTime label)
   ============================================================ */

function apiMechanicJobs(mechId, dateStr) {
  var d = dateStr ? new Date(dateStr + 'T00:00:00+05:30') : new Date();
  var key = ymd_(d);
  var sh = ss_().getSheetByName(jobSheetName_(d));
  var out = [];

  if (sh && sh.getLastRow() > 1) {
    var cm = colMap_(sh);
    var order = getCfgList_('SlotTimes');
    sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues().forEach(function (r) {
      var o = rowToObj_(r, cm);
      if (!(o.SlotDate instanceof Date) || ymd_(o.SlotDate) !== key) return;
      if (['CANCELLED', 'VOID'].indexOf(String(o.Status)) > -1) return;
      if (!mechMatch_(o.Mechanic, mechId)) return;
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
      minPhotos: getCfgNum_('MinAfterPhotos', 2),
      maxW: getCfgNum_('PhotoMaxWidth', 1280),
      quality: getCfgNum_('PhotoQuality', 0.7),
      odoJump: getCfgNum_('OdoJumpAlert', 3000),
      dealer: getCfg_('DealerName', 'Shri Baba Ji TVS')
    }
  };
}


/* ============================================================
   REPLACE — slimJob_  (SlotTime always string label)
   ============================================================ */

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
   PATCH — apiCreateBooking
   appendRow ke BAAD ye do lines jodo (put('SlotTime'...) rehne do):
       sh.appendRow(row);
       writeSlotTime_(sh, cm, sh.getLastRow(), p.slotTime);   // <-- ADD
   ============================================================ */


/* ============================================================
   PATCH — Setup.gs ensureJobSheet_
   styleHeader_ / setFrozen ke baad ye jodo:
       // SlotTime hamesha text — "10-12" date na bane
       var cm = colMap_(sh);
       if (cm.SlotTime !== undefined)
         sh.getRange(1, cm.SlotTime + 1, sh.getMaxRows(), 1).setNumberFormat('@');
   ============================================================ */


/* ============================================================
   PATCH — Setup.gs onOpen menu (optional)
     .addItem('SlotTime repair (OPEN #2)', 'repairSlotTimes')
   ============================================================ */
