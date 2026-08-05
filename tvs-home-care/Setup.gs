/**
 * TVS HOME CARE — Setup.gs
 * Sheet schema, config, monthly Jobs sheets, menu.
 * Timezone: Asia/Kolkata | Dealer: Shri Baba Ji TVS
 *
 * OPEN #2: ensureJobSheet_ forces SlotTime column to plain text (@)
 * so Sheets "10-12" ko date na banaaye.
 */

var SCHEMA_VER = 2;

var JOB_COLS = [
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

var PHOTO_COLS = [
  'PhotoId', 'JobNo', 'Kind', 'DriveFileId', 'Url', 'UploadedOn', 'UploadedBy', 'Note'
];

var CASH_COLS = [
  'CashId', 'JobNo', 'OnDate', 'Amount', 'PayMode', 'UpiRef',
  'EnteredBy', 'EnteredOn', 'DaybookLinked', 'Note'
];

var MECH_COLS = [
  'MechId', 'Name', 'Phone', 'Active'
];

var AREA_COLS = [
  'Area', 'Active', 'Sort', 'Note'
];

var LOG_COLS = [
  'On', 'Who', 'Action', 'JobNo', 'Detail'
];

var CONFIG_DEFAULTS = [
  ['DealerName', 'Shri Baba Ji TVS'],
  ['PortalName', 'TVS Home Care'],
  ['City', 'Orai'],
  ['Pincode', '285001'],
  ['Timezone', 'Asia/Kolkata'],
  ['AdminPIN', '708970'],
  ['SlotTimes', '10-12,12-2,2-4,4-6'],
  ['SlotCapacity', '1'],
  ['MaxJobsPerDay', '4'],
  ['BookingLeadDays', '7'],
  ['MinAfterPhotos', '0'],
  ['PhotoMaxWidth', '1280'],
  ['PhotoQuality', '0.7'],
  ['OdoJumpAlert', '3000'],
  ['PhotoRootFolder', 'TVS Home Care Photos'],
  ['DriveRootId', ''],
  ['FeedbackBaseUrl', ''],
  ['ServiceTypes', 'Free Service,Paid Service,Repair'],
  ['PlaceTypes', 'Home,Shop,Office,Other'],
  ['PayModes', 'Cash,UPI,Pending'],
  ['NotDoneReasons', 'Customer not available,Vehicle locked,Wrong address,Parts required,Other'],
  ['CancelReasons', 'Customer cancelled,Duplicate booking,Wrong details,Other'],
  ['ChangeReasons', 'Customer request,Mechanic unavailable,Weather,Slot clash,Other'],
  ['DaybookSheetId', '10Qq8eCY1KXgf7qM4ngfopRDgJGuWWK8WFSOaJch9sEE'],
  ['SCHEMA_VER', String(SCHEMA_VER)]
];

var AREA_SEED = [
  ['Civil Lines', 'YES', 1, ''],
  ['Collector Ganj', 'YES', 2, ''],
  ['Runkata', 'YES', 3, ''],
  ['Ait Road', 'YES', 4, ''],
  ['Bus Stand', 'YES', 5, ''],
  ['Railway Station', 'YES', 6, ''],
  ['Kalyanpur', 'YES', 7, ''],
  ['Orai City', 'YES', 8, '']
];

/* ============================================================
   SETUP
   ============================================================ */

function setupSheets() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) ss = SpreadsheetApp.openById('1SuhZclkLi-HZO3rvjvKhyeC5_v8dU8G5ynuKdt98FVc');

  ensureSheet_(ss, '_Config', ['Key', 'Value', 'Note']);
  ensureSheet_(ss, '_Photos', PHOTO_COLS);
  ensureSheet_(ss, '_Cash', CASH_COLS);
  ensureSheet_(ss, '_Mechanics', MECH_COLS);
  ensureSheet_(ss, '_Areas', AREA_COLS);
  ensureSheet_(ss, '_Log', LOG_COLS);

  ensureConfig_(ss);
  seedAreas_(ss);
  ensureJobSheet_(ss, new Date());
  ensureDriveRoot_(ss);

  SpreadsheetApp.getUi().alert('Setup OK', 'Sheets + config ready (SCHEMA_VER ' + SCHEMA_VER + ').', SpreadsheetApp.getUi().ButtonSet.OK);
}

function ensureSheet_(ss, name, headers) {
  var sh = ss.getSheetByName(name);
  var created = false;
  if (!sh) {
    sh = ss.insertSheet(name);
    created = true;
  }
  if (sh.getLastRow() < 1 || String(sh.getRange(1, 1).getValue()) === '') {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    styleHeader_(sh, headers.length);
    created = true;
  } else {
    // missing columns append at end (never delete)
    var hdr = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(function (h) { return String(h).trim(); });
    var missing = [];
    headers.forEach(function (h) {
      if (hdr.indexOf(h) === -1) missing.push(h);
    });
    if (missing.length) {
      sh.getRange(1, hdr.length + 1, 1, missing.length).setValues([missing]);
      styleHeader_(sh, hdr.length + missing.length);
    }
  }
  sh.setFrozenRows(1);
  return { sheet: sh, created: created };
}

function jobSheetName_(dateObj) {
  var d = dateObj instanceof Date ? dateObj : new Date(dateObj);
  var tz = (typeof TZ !== 'undefined') ? TZ : 'Asia/Kolkata';
  return 'Jobs ' + Utilities.formatDate(d, tz, 'yyyy-MM');
}

/**
 * Ensure monthly Jobs sheet exists; SlotTime column forced to plain text.
 * Call as ensureJobSheet_(ss, dateObj) OR ensureJobSheet_(dateObj) from Code.gs.
 * Returns { sheet, created } (Code.gs may use .sheet).
 */
function ensureJobSheet_(ss, dateObj) {
  if (dateObj === undefined) {
    dateObj = ss;
    ss = null;
  }
  if (!ss) {
    try { ss = SpreadsheetApp.getActiveSpreadsheet(); } catch (e) {}
    if (!ss) ss = SpreadsheetApp.openById('1SuhZclkLi-HZO3rvjvKhyeC5_v8dU8G5ynuKdt98FVc');
  }
  var name = jobSheetName_(dateObj);
  var res = ensureSheet_(ss, name, JOB_COLS);
  var sh = ss.getSheetByName(name);
  sh.setFrozenRows(1);
  sh.setFrozenColumns(1);
  // SlotTime hamesha text — "10-12" date na bane (OPEN #2)
  var hdr = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  for (var i = 0; i < hdr.length; i++) {
    if (String(hdr[i]).trim() === 'SlotTime') {
      sh.getRange(1, i + 1, sh.getMaxRows(), 1).setNumberFormat('@');
      break;
    }
  }
  return res;
}

function styleHeader_(sh, nCols) {
  var r = sh.getRange(1, 1, 1, nCols || sh.getLastColumn());
  r.setFontWeight('bold');
  r.setBackground('#0B5FB0');
  r.setFontColor('#FFFFFF');
}

function ensureConfig_(ss) {
  var sh = ss.getSheetByName('_Config');
  if (!sh) return;
  var existing = {};
  if (sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().forEach(function (r) {
      if (r[0]) existing[String(r[0])] = true;
    });
  }
  var rows = [];
  CONFIG_DEFAULTS.forEach(function (kv) {
    if (!existing[kv[0]]) rows.push([kv[0], kv[1], '']);
  });
  if (rows.length) sh.getRange(sh.getLastRow() + 1, 1, rows.length, 3).setValues(rows);
  // SCHEMA_VER always refresh
  var all = sh.getRange(2, 1, Math.max(sh.getLastRow() - 1, 1), 2).getValues();
  for (var i = 0; i < all.length; i++) {
    if (String(all[i][0]) === 'SCHEMA_VER') {
      sh.getRange(i + 2, 2).setValue(String(SCHEMA_VER));
      break;
    }
  }
}

function seedAreas_(ss) {
  var sh = ss.getSheetByName('_Areas');
  if (!sh || sh.getLastRow() > 1) return;
  sh.getRange(2, 1, AREA_SEED.length, 4).setValues(AREA_SEED);
}

function ensureDriveRoot_(ss) {
  var id = getCfg_('DriveRootId', '');
  if (id) return id;
  try {
    var folderName = getCfg_('PhotoRootFolder', 'TVS Home Care Photos — Shri Baba Ji TVS');
    var folder = DriveApp.createFolder(folderName);
    var sh = ss.getSheetByName('_Config');
    if (sh) {
      var vals = sh.getRange(2, 1, Math.max(sh.getLastRow() - 1, 1), 2).getValues();
      var found = false;
      for (var i = 0; i < vals.length; i++) {
        if (String(vals[i][0]) === 'DriveRootId') {
          sh.getRange(i + 2, 2).setValue(folder.getId());
          found = true;
          break;
        }
      }
      if (!found) sh.appendRow(['DriveRootId', folder.getId(), '']);
    }
    _cfgCache = null;
    return folder.getId();
  } catch (e) {
    Logger.log('ensureDriveRoot_ failed: ' + e.message);
    return '';
  }
}

/* ============================================================
   MENU
   ============================================================ */

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('TVS Home Care')
    .addItem('Setup sheets', 'setupSheets')
    .addItem('Is mahine ki Jobs sheet', 'makeThisMonthSheet')
    .addItem('Agle mahine ki Jobs sheet', 'makeNextMonthSheet')
    .addItem('SlotTime repair', 'repairSlotTimes')
    .addItem('Daybook staff → Mechanics', 'hcMirrorStaffToMechanics')
    .addItem('Photos optional (Min=0)', 'setMinPhotosZero')
    .addItem('Health check', 'healthCheck')
    .addToUi();
}

function makeThisMonthSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) ss = SpreadsheetApp.openById('1SuhZclkLi-HZO3rvjvKhyeC5_v8dU8G5ynuKdt98FVc');
  var res = ensureJobSheet_(ss, new Date());
  SpreadsheetApp.getUi().alert(res.created ? 'Nayi sheet bani' : 'Sheet pehle se hai', jobSheetName_(new Date()), SpreadsheetApp.getUi().ButtonSet.OK);
}

function makeNextMonthSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) ss = SpreadsheetApp.openById('1SuhZclkLi-HZO3rvjvKhyeC5_v8dU8G5ynuKdt98FVc');
  var d = new Date();
  d.setMonth(d.getMonth() + 1);
  d.setDate(1);
  var res = ensureJobSheet_(ss, d);
  SpreadsheetApp.getUi().alert(res.created ? 'Nayi sheet bani' : 'Sheet pehle se hai', jobSheetName_(d), SpreadsheetApp.getUi().ButtonSet.OK);
}

function healthCheck() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) ss = SpreadsheetApp.openById('1SuhZclkLi-HZO3rvjvKhyeC5_v8dU8G5ynuKdt98FVc');
  var need = ['_Config', '_Photos', '_Cash', '_Mechanics', '_Areas', '_Log', jobSheetName_(new Date())];
  var miss = need.filter(function (n) { return !ss.getSheetByName(n); });
  var mech = ss.getSheetByName('_Mechanics');
  var mechN = 0;
  if (mech && mech.getLastRow() > 1) {
    mech.getRange(2, 1, mech.getLastRow() - 1, 4).getValues().forEach(function (r) {
      if (r[0] && String(r[3]).toUpperCase() !== 'NO') mechN++;
    });
  }
  var msg = [];
  msg.push('SCHEMA_VER cfg=' + getCfg_('SCHEMA_VER', '?') + ' code=' + SCHEMA_VER);
  msg.push('Dealer=' + getCfg_('DealerName', '?'));
  msg.push('AdminPIN set=' + (getCfg_('AdminPIN', '') ? 'YES' : 'NO'));
  msg.push('SlotTimes=' + getCfg_('SlotTimes', ''));
  msg.push('Active mechanics=' + mechN);
  msg.push('Missing sheets: ' + (miss.length ? miss.join(', ') : 'none'));
  msg.push('DaybookSheetId=' + getCfg_('DaybookSheetId', ''));
  Logger.log(msg.join('\n'));
  SpreadsheetApp.getUi().alert('Health check', msg.join('\n'), SpreadsheetApp.getUi().ButtonSet.OK);
  return msg.join('\n');
}

/* ============================================================
   CONFIG HELPERS
   ============================================================ */

var _cfgCache = null;

function getCfgAll_() {
  if (_cfgCache) return _cfgCache;
  var ss;
  try {
    ss = SpreadsheetApp.getActiveSpreadsheet();
  } catch (e) {}
  if (!ss) {
    try { ss = SpreadsheetApp.openById('1SuhZclkLi-HZO3rvjvKhyeC5_v8dU8G5ynuKdt98FVc'); } catch (e2) { return {}; }
  }
  var sh = ss.getSheetByName('_Config');
  var map = {};
  if (sh && sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(function (r) {
      if (r[0]) map[String(r[0])] = r[1];
    });
  }
  _cfgCache = map;
  return map;
}

function getCfg_(key, def) {
  var v = getCfgAll_()[key];
  if (v === null || v === undefined || v === '') return def;
  return String(v);
}

function getCfgNum_(key, def) {
  var n = Number(getCfg_(key, def));
  return isNaN(n) ? def : n;
}

function getCfgList_(key) {
  return String(getCfg_(key, ''))
    .split(',')
    .map(function (s) { return s.trim(); })
    .filter(function (s) { return s; });
}


/** Photos optional — _Config MinAfterPhotos = 0 */
function setMinPhotosZero() {
  var sh = ss_().getSheetByName('_Config');
  if (!sh) return 'no _Config';
  var vals = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues() : [];
  for (var i = 0; i < vals.length; i++) {
    if (String(vals[i][0]) === 'MinAfterPhotos') {
      sh.getRange(i + 2, 2).setValue('0');
      if (typeof _cfgCache !== 'undefined') _cfgCache = null;
      return 'MinAfterPhotos=0';
    }
  }
  sh.appendRow(['MinAfterPhotos', '0', 'After photos required (0 = optional)']);
  if (typeof _cfgCache !== 'undefined') _cfgCache = null;
  return 'MinAfterPhotos added = 0';
}
