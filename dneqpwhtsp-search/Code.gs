//File name NwCopy Test1 Dental Primary Care - Dev 2 (Send Email)
var SHEET_ID = '1QGFrQHb7c6NAZTlhxMWClPox1TcQUrwVMeIlI2UMY8I'; // Your Google Sheet ID for target submit

var SHEET_ID2 = '1e4J3f8TIhzT2bJFGlxqqOYxGMpsS6kTBE-uLRz_m9q0'; // Your Google Sheet ID

// --- أسطر خدمة الواتساب (المتغيرات) ---
var INSTANCE_ID = 'instance171817';
var TOKEN = 'z5gky4yzrcq1z6wb';
var GROUP_ID = '120363409425308350@g.us';
// ------------------------------------

// ─── Sheet name maps ──────────────────────────────────────────────────────────
const SHEET_MAP = {
  'Capital': 'Capital',
  'Hawally': 'Hawally',
  'Farwaniya': 'Farwaniya',
  'Jahra': 'Jahra',
  'Ahmadi': 'Ahmadi',
  'Mubarak Alkabeer': 'MubarakAlKabeer',
  'Adan Center': 'AdanCenter',
  'Amiri Center': 'AmiriCenter',
  'Bneid AL Gar': 'BneidALGar',
  'Farwaniya Center': 'FarwaniyaCenter',
  'Jaber Center': 'JaberCenter',
  'Jahra Center': 'JahraCenter',
  'Nasser Al Saeed': 'NasserAlSaeed',
  'New Jahra Dental Center': 'NewJahraDentalCenter',
  'Specialized Center': 'SpecializedCenter',
  'Ahmadi Program': 'AhmadiProgram',
  'Capital Program': 'CapitalProgram',
  'Hawally Program': 'HawallyProgram',
  'Farwaniya Program': 'FarwaniyaProgram',
  'Jahra Program': 'JahraProgram',
  'Mubarak AL Kabeer Program': 'MubarakALKabeerProgram',
  'AL Sabah Hospital': 'ALSabahHospital'
};

const TARGET_SHEET_MAP = {
  'capital': 'CapitalSubmited',
  'hawally': 'HawallySubmited',
  'farwaniya': 'FarwaniyaSubmited',
  'jahra': 'JahraSubmited',
  'ahmadi': 'AhmadiSubmited',
  'mubarak alkabeer': 'MubarakAlKabeerSubmited',
  'adan center': 'AdanCenterSubmited',
  'amiri center': 'AmiriCenterSubmited',
  'bneid al gar': 'BneidALGarSubmited',
  'farwaniya center': 'FarwaniyaCenterSubmited',
  'jaber center': 'JaberCenterSubmited',
  'jahra center': 'JahraCenterSubmited',
  'nasser al saeed': 'NasserAlSaeedSubmited',
  'new jahra dental center': 'NewJahraDentalCenterSubmited',
  'specialized center': 'SpecializedCenterSubmited',
  'ahmadi program': 'AhmadiProgramSubmited',
  'capital program': 'CapitalProgramSubmited',
  'hawally program': 'HawallyProgramSubmited',
  'farwaniya program': 'FarwaniyaProgramSubmited',
  'jahra program': 'JahraProgramSubmited',
  'mubarak al kabeer program': 'MubarakALKabeerProgramSubmited',
  'al sabah hospital': 'ALSabahHospitalSubmited'
};

// ─── Reverse map: target sheet → source sheet ─────────────────────────────────
const TARGET_TO_SOURCE_MAP = {
  'CapitalSubmited':              'Capital',
  'HawallySubmited':              'Hawally',
  'FarwaniyaSubmited':            'Farwaniya',
  'JahraSubmited':                'Jahra',
  'AhmadiSubmited':               'Ahmadi',
  'MubarakAlKabeerSubmited':      'MubarakAlKabeer',
  'AdanCenterSubmited':           'AdanCenter',
  'AmiriCenterSubmited':          'AmiriCenter',
  'BneidALGarSubmited':           'BneidALGar',
  'FarwaniyaCenterSubmited':      'FarwaniyaCenter',
  'JaberCenterSubmited':          'JaberCenter',
  'JahraCenterSubmited':          'JahraCenter',
  'NasserAlSaeedSubmited':        'NasserAlSaeed',
  'NewJahraDentalCenterSubmited': 'NewJahraDentalCenter',
  'SpecializedCenterSubmited':    'SpecializedCenter',
  'AhmadiProgramSubmited':        'AhmadiProgram',
  'CapitalProgramSubmited':       'CapitalProgram',
  'HawallyProgramSubmited':       'HawallyProgram',
  'FarwaniyaProgramSubmited':     'FarwaniyaProgram',
  'JahraProgramSubmited':         'JahraProgram',
  'MubarakALKabeerProgramSubmited': 'MubarakALKabeerProgram',
  'ALSabahHospitalSubmited':      'ALSabahHospital'
};

const ALL_SHEET_NAMES  = Object.values(SHEET_MAP);
const DATACACHE_SHEET  = 'DataCache';
const TIMESTAMP_SHEET  = 'CacheTimestamp';

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('Maintenance Reports')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ===== Fast page load =====
// Before (diagnoseLoadSpeed, 2026-12-13): EVERY visit opened the dropdown file (4.6 s), read all ~27,650 device rows
// (4 s) plus column L for 3 malfunctions (2 s), and sent 2.5 MB to the browser: 7-8 s server + the download.
// Now the list is read once into CacheService, split by region, and refreshed every 15 min by a trigger
// (setupDeviceCacheTrigger). The page gets region names + malfunctions first, then one region's devices when chosen.
var DD_TTL = 21600;   // 6 h, the CacheService maximum; the trigger refreshes long before that
var DD_CHUNK = 30000; // chars per cache value: the 100 KB limit is in bytes, and a character can take up to 3

// Reads Dependent Dropdown3 once (A..L in ONE read) and stores it per region. Returns what it stored.
function buildDeviceCache_() {
  var sh = SpreadsheetApp.openById(SHEET_ID2).getSheetByName('Dependent Dropdown3');
  var last = sh.getLastRow();
  var all = last >= 2 ? sh.getRange(2, 1, last - 1, 12).getDisplayValues() : [];
  var byRegion = {}, malfunctions = {};
  all.forEach(function (r) {
    if (r[0] !== '') (byRegion[r[0]] = byRegion[r[0]] || []).push(r.slice(0, 8)); // A Region .. H Supplier
    if (r[11] !== '') malfunctions[r[11]] = true;                                    // L Malfunction
  });

  var v = String(Date.now()), puts = {}, chunks = {};
  Object.keys(byRegion).forEach(function (region, i) {
    var json = JSON.stringify(byRegion[region]), n = Math.max(1, Math.ceil(json.length / DD_CHUNK));
    for (var k = 0; k < n; k++) puts['dd_' + v + '_' + i + '_' + k] = json.substr(k * DD_CHUNK, DD_CHUNK);
    chunks[region] = [i, n];
  });
  var index = { v: v, chunks: chunks, regions: Object.keys(byRegion).sort(), additionalOptions: Object.keys(malfunctions).sort() };
  var cache = CacheService.getScriptCache();
  cache.putAll(puts, DD_TTL);
  cache.put('dd_index', JSON.stringify(index), DD_TTL); // written last: a reader never sees half a set
  return { index: index, byRegion: byRegion };
}

// Page load: region names + malfunctions only (a few KB).
function getInitData() {
  var idx = CacheService.getScriptCache().get('dd_index');
  var index = idx ? JSON.parse(idx) : buildDeviceCache_().index;
  return { regions: index.regions, additionalOptions: index.additionalOptions };
}

// One region's rows [Region, Clinic, Room, Name, Manufacturer, Model, Serial, Supplier], when it is chosen.
function getRegionData(region) {
  var cache = CacheService.getScriptCache();
  var idx = cache.get('dd_index');
  if (idx) {
    var index = JSON.parse(idx), c = index.chunks[region];
    if (!c) return [];
    var keys = [];
    for (var k = 0; k < c[1]; k++) keys.push('dd_' + index.v + '_' + c[0] + '_' + k);
    var got = cache.getAll(keys);
    if (keys.every(function (key) { return got[key] != null; })) {
      return JSON.parse(keys.map(function (key) { return got[key]; }).join(''));
    }
  }
  // ponytail: cache expired/evicted -> this visitor rebuilds it (one slow load); a lock would stop parallel
  // rebuilds if many visitors ever hit an empty cache at the same moment.
  return buildDeviceCache_().byRegion[region] || [];
}

// Run by the time trigger; also run it by hand to show a device-list change right away.
function refreshDeviceCache() { buildDeviceCache_(); }

// Run ONCE in the Apps Script editor (as the owner): refresh the device list every 15 minutes.
function setupDeviceCacheTrigger() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'refreshDeviceCache') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('refreshDeviceCache').timeBased().everyMinutes(15).create();
  buildDeviceCache_();
}

// ===== Submission guards (same approach as ID 2027's saveOnce_) =====
// 1. Missing fields: nothing is saved unless the fields the USER fills are filled.
// 2. Same request: the same device + malfunction already reported (by anyone) and not Fixed yet is not saved again.
// 3. Duplicate numbers: numbering + check + writes run under one script lock.

// Only what the user chooses/types is required (owner's rule, 2026-12-13). Device details that come from the
// device database (Clinic, Room, Name, Manufacturer, Model, Serial, Supplier) are saved even when empty there.
var REQUIRED_FIELDS = [
  ['region', 'Region'], ['reporterName', 'Reporter Name'], ['phone', 'Phone Number'], ['additionalField', 'Malfunction']
];

function missingFields_(f) {
  var miss = REQUIRED_FIELDS.filter(function (p) { return String(f[p[0]] == null ? '' : f[p[0]]).trim() === ''; })
                            .map(function (p) { return p[1]; });
  if (miss.indexOf('Phone Number') < 0 && !/^\d{8}$/.test(String(f.phone).trim())) miss.push('Phone Number (8 digits)');
  return miss;
}

// Compare like a person would: spaces and capitals don't matter, "0123" == "123".
function sameValue_(v) {
  var s = String(v == null ? '' : v).trim().toLowerCase();
  return /^-?\d+(\.\d+)?$/.test(s) ? String(Number(s)) : s;
}

// Data columns (0-based) that make two reports "the same request": C Region, D Clinic, E Room, F Name,
// G Manufacturer, H Model, I Serial, M Malfunction. Name/Manufacturer/Model tell devices apart when Serial is empty.
var SAME_REQUEST_COLS = [2, 3, 4, 5, 6, 7, 8, 12];

// rows = Data A..N from row 2. Returns the Response Number of an earlier report of the same device + malfunction
// that is not Fixed yet, else ''. Fixed = the region tab (e.g. 'Capital') col AF says 'Fixed' for that ticket Code (col N).
function openSameRequest_(ss, rows, f) {
  var want = [f.region, f.clinic, f.room, f.name, f.manufacturer, f.model, f.serial, f.additionalField].map(sameValue_);
  var hits = rows.filter(function (r) {
    return SAME_REQUEST_COLS.every(function (c, i) { return sameValue_(r[c]) === want[i]; });
  });
  if (!hits.length) return '';

  var tab = ss.getSheetByName(SHEET_MAP[String(f.region).trim()] || '');
  if (!tab) { // can't tell whether it was fixed: don't block a real report
    Logger.log('openSameRequest_: no region tab for ' + f.region);
    return '';
  }
  var fixed = {};
  var last = tab.getLastRow();
  if (last >= 3) {
    // N (14) .. AF (32) in one read: index 0 = ticket Code, index 18 = Technician Status
    tab.getRange(3, 14, last - 2, 19).getValues().forEach(function (r) {
      if (String(r[18]).trim() === 'Fixed') fixed[String(r[0]).trim()] = true;
    });
  }
  // ponytail: a report whose Code isn't in the region tab yet counts as open (it was just sent);
  // if old rows are ever archived out of the region tabs, treat "not found" as fixed instead.
  for (var i = hits.length - 1; i >= 0; i--) {
    if (!fixed[String(hits[i][13]).trim()]) return String(hits[i][0]);
  }
  return '';
}

// Returns 'Success', 'MISSING_FIELDS:<names>' or 'DUPLICATE:<earlier Response Number>' (nothing saved for the last two).
function submitForm(formData) {
  var missing = missingFields_(formData);
  if (missing.length) return 'MISSING_FIELDS:' + missing.join(', ');

  var ss = SpreadsheetApp.openById(SHEET_ID);
  var dataSheet = ss.getSheetByName('Data');

  // One submit at a time: reading the last Response Number and writing the new
  // row must not interleave, or two requests get the same number.
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) {
    throw new Error('The system is busy, please try again in a moment. Nothing was saved.');
  }
  try {

    var region = (formData.region || '').toString().trim();
    var regionShort = '';

    if (region) {
      var words = region.split(/\s+/).filter(word => word.length > 0);
      if (words.length >= 1) {
        var maxWords = Math.min(words.length, 4);
        for (var i = 0; i < maxWords; i++) {
          regionShort += words[i].substring(0, 3);
        }
      }
    }

    var lastRow = dataSheet.getLastRow();
    var sequence = 10001;
    // One read of A..N serves both the same-request check and the numbering.
    var rows = lastRow >= 2 ? dataSheet.getRange(2, 1, lastRow - 1, 14).getValues() : [];

    var earlier = openSameRequest_(ss, rows, formData);
    if (earlier) return 'DUPLICATE:' + earlier; // nothing written, no email / WhatsApp

    if (rows.length) {
      var maxSequence = 10000;

      for (var i = 0; i < rows.length; i++) {
        var respNum = rows[i][0] ? rows[i][0].toString().trim() : '';
        var reg = rows[i][2] ? rows[i][2].toString().trim() : '';

        if (reg === region && respNum.startsWith('#')) {
          var numPart = respNum.substring(1, respNum.length - regionShort.length);
          if (!isNaN(numPart)) {
            var num = parseInt(numPart, 10);
            if (num > maxSequence) {
              maxSequence = num;
            }
          }
        }
      }
      sequence = maxSequence + 1;
    }

    var responseNumber = `#${sequence}${regionShort}`;

  var timestamp = Utilities.formatDate(
    new Date(),
    Session.getScriptTimeZone(),
    'dd/MM/yyyy HH:mm:ss'
  );

  var generatedCode = responseNumber +
                      (formData.room || '').toString().trim().substring(0, 3) +
                      (formData.serial || '');

  dataSheet.appendRow([
    responseNumber,           // A
    timestamp,                // B
    formData.region,          // C
    formData.clinic,          // D
    formData.room,            // E
    formData.name,            // F
    formData.manufacturer,    // G
    formData.model,           // H
    formData.serial,          // I
    formData.supplier,        // J
    formData.reporterName,    // K
    formData.phone,           // L
    formData.additionalField, // M
    generatedCode             // N
  ]);

  var regionUpper = region.toUpperCase().replace(/\s+/g, '');
  var targetSheetName = 'AsimahSubmited';

  if (regionUpper === 'CAPITAL') {
    targetSheetName = 'CapitalSubmited';
  } else if (regionUpper === 'HAWALLY') {
    targetSheetName = 'HawallySubmited';
  } else if (regionUpper === 'FARWANIYA') {
    targetSheetName = 'FarwaniyaSubmited';
  } else if (regionUpper === 'JAHRA') {
    targetSheetName = 'JahraSubmited';
  } else if (regionUpper === 'MUBARAKALKABEER') {
    targetSheetName = 'MubarakAlKabeerSubmited';
  } else if (regionUpper === 'AHMADI') {
    targetSheetName = 'AhmadiSubmited';
  } else if (regionUpper === 'ADANCENTER') {
    targetSheetName = 'AdanCenterSubmited';
    } else if (regionUpper === 'AMIRICENTER') {
    targetSheetName = 'AmiriCenterSubmited';
} else if (regionUpper === 'BNEIDALGAR') {
    targetSheetName = 'BneidALGarSubmited';
} else if (regionUpper === 'FARWANIYACENTER') {
    targetSheetName = 'FarwaniyaCenterSubmited';
} else if (regionUpper === 'JABERCENTER') {
    targetSheetName = 'JaberCenterSubmited';
} else if (regionUpper === 'JAHRACENTER') {
    targetSheetName = 'JahraCenterSubmited';
} else if (regionUpper === 'NASSERALSAEED') {
    targetSheetName = 'NasserAlSaeedSubmited';
} else if (regionUpper === 'NEWJAHRADENTALCENTER') {
    targetSheetName = 'NewJahraDentalCenterSubmited';
} else if (regionUpper === 'SPECIALIZEDCENTER') {
    targetSheetName = 'SpecializedCenterSubmited';
} else if (regionUpper === 'AHMADIPROGRAM') {
    targetSheetName = 'AhmadiProgramSubmited';
} else if (regionUpper === 'CAPITALPROGRAM') {
    targetSheetName = 'CapitalProgramSubmited';
} else if (regionUpper === 'HAWALLYPROGRAM') {
    targetSheetName = 'HawallyProgramSubmited';
} else if (regionUpper === 'FARWANIYAPROGRAM') {
    targetSheetName = 'FarwaniyaProgramSubmited';
} else if (regionUpper === 'JAHRAPROGRAM') {
    targetSheetName = 'JahraProgramSubmited';
} else if (regionUpper === 'MUBARAKALKABEERPROGRAM') {
    targetSheetName = 'MubarakALKabeerProgramSubmited';
} else if (regionUpper === 'ALSABAHHOSPITAL') {
    targetSheetName = 'ALSabahHospitalSubmited';
  }

  var targetSheet = ss.getSheetByName(targetSheetName);

  if (!targetSheet) {
    Logger.log('Target sheet not found: ' + targetSheetName);
    return;
  }

  var valuesToWrite = [
    '',
    '',
    '',
    generatedCode,
    'Sent',
    formData.supplier || '',
    timestamp
  ];

  // appendRow is atomic, so it can't overwrite a row another app appends at the same moment.
  targetSheet.appendRow(valuesToWrite);
  SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }

    let notiTimestamp = new Date();
    let notiSheetHRAdmin = ss.getSheetByName('Notification HRAdmin');
    let notiSheetCompany = ss.getSheetByName('Notification Company');
    let notiSheetAdmin = ss.getSheetByName('Notification Admin');
    let notiSheetTML = ss.getSheetByName('Notification TML');
    let notiSheetAdminS = ss.getSheetByName('Notification AdminS');

    if(notiSheetHRAdmin) notiSheetHRAdmin.appendRow([notiTimestamp, "Data from Dental WebApp"]);
    if(notiSheetCompany) notiSheetCompany.appendRow([notiTimestamp, "Data from Dental WebApp"]);
    if(notiSheetAdmin) notiSheetAdmin.appendRow([notiTimestamp, "Data from Dental WebApp"]);
    if(notiSheetTML) notiSheetTML.appendRow([notiTimestamp, "Data from Dental WebApp"]);
    if(notiSheetAdminS) notiSheetAdminS.appendRow([notiTimestamp, "Data from Dental WebApp"]);

  var supplier = formData.supplier;
  if (supplier) {
    var emailSheet = ss.getSheetByName('CompaniesEmails');
    if (emailSheet) {
      var lastRowEmail = emailSheet.getLastRow();
      if (lastRowEmail > 1) {
        var range = emailSheet.getRange(2, 1, lastRowEmail - 1, 3); // Columns A:C
        var values = range.getValues();
        for (var i = 0; i < values.length; i++) {
          if (values[i][0].toString().trim() === supplier.toString().trim()) {
            var supplierEmail = values[i][1];
            var supplierPhone = values[i][2]; // القيمة من العمود C

            // --- أسطر إرسال الواتساب المضافة ---
            if (supplierPhone) {
              sendWhatsAppUltra(formData, responseNumber, supplierPhone, timestamp);
            }
            if (GROUP_ID && GROUP_ID !== '') {
              sendWhatsAppUltra(formData, responseNumber, GROUP_ID, timestamp);
            }
            // ---------------------------------

            if (supplierEmail && supplierEmail.toString().trim() !== '') {
              var htmlBody = `
                <table border="1" style="border-collapse: collapse; width: 100%;">
                  <tr style="background-color: #f2f2f2;">
                    <th style="padding: 8px; text-align: left;">Field</th>
                    <th style="padding: 8px; text-align: left;">Value</th>
                  </tr>
                  <tr><td style="padding: 8px;">Response Number</td><td style="padding: 8px;">${responseNumber}</td></tr>
                  <tr><td style="padding: 8px;">Timestamp</td><td style="padding: 8px;">${timestamp}</td></tr>
                  <tr><td style="padding: 8px;">Region</td><td style="padding: 8px;">${formData.region || ''}</td></tr>
                  <tr><td style="padding: 8px;">Clinic</td><td style="padding: 8px;">${formData.clinic || ''}</td></tr>
                  <tr><td style="padding: 8px;">Room</td><td style="padding: 8px;">${formData.room || ''}</td></tr>
                  <tr><td style="padding: 8px;">Name</td><td style="padding: 8px;">${formData.name || ''}</td></tr>
                  <tr><td style="padding: 8px;">Manufacturer</td><td style="padding: 8px;">${formData.manufacturer || ''}</td></tr>
                  <tr><td style="padding: 8px;">Model</td><td style="padding: 8px;">${formData.model || ''}</td></tr>
                  <tr><td style="padding: 8px;">Serial</td><td style="padding: 8px;">${formData.serial || ''}</td></tr>
                  <tr><td style="padding: 8px;">Supplier</td><td style="padding: 8px;">${formData.supplier || ''}</td></tr>
                  <tr><td style="padding: 8px;">Reporter Name</td><td style="padding: 8px;">${formData.reporterName || ''}</td></tr>
                  <tr><td style="padding: 8px;">Phone</td><td style="padding: 8px;">${formData.phone || ''}</td></tr>
                  <tr><td style="padding: 8px;">Malfunction</td><td style="padding: 8px;">${formData.additionalField || ''}</td></tr>
                </table>
              `;
              GmailApp.sendEmail(supplierEmail, 'Notification From Dental Equipments WebApp', '', {
                htmlBody: htmlBody
              });

              var newRemaining = MailApp.getRemainingDailyQuota();
              emailSheet.getRange('D2').setValue('Your remain daily quota: ' + newRemaining);
              break;
            }
          }
        }
      }
    }
  }

rebuildDataCachePartial(targetSheetName);
return "Success";
}

// --- دالة إرسال الواتساب الكاملة المضافة ---
function sendWhatsAppUltra(formData, responseNumber, destination, time) {
  var url = "https://api.ultramsg.com/" + INSTANCE_ID + "/messages/chat";
  var cleanTo = destination.toString().includes('@g.us') ? destination : destination.toString().replace(/[^\d]/g, '');

  var message = "🦷 *New Maintenance Request* 🦷\n\n" +
                "🎫 *Request No.:* " + responseNumber + "\n" +
                "📅 *Timestamp:* " + time + "\n" +
                "--------------------------\n" +
                "📍 *Governorate:* " + formData.region + "\n" +
                "🏥 *Center:* " + formData.clinic + "\n" +
                "🚪 *Clinic:* " + formData.room + "\n" +
                "⚙️ *Name:* " + formData.name + "\n" +
                "🏭 *Manufacturer:* " + formData.manufacturer + "\n" +
                "📦 *Model:* " + formData.model + "\n" +
                "🔢 *Serial:* " + formData.serial + "\n" +
                "⚠️ *Malfunction:* " + formData.additionalField + "\n" +
                "--------------------------\n" +
                "👤 *Reporter Name:* " + formData.reporterName + "\n" +
                "📞 *Phone:* " + formData.phone;

  var payload = { "token": TOKEN, "to": cleanTo, "body": message };
  UrlFetchApp.fetch(url, { "method": "post", "payload": payload, "muteHttpExceptions": true });
}
// -----------------------------------------

function rebuildDataCache() {
  const ss = SpreadsheetApp.openById(SHEET_ID);

  let cacheSheet = ss.getSheetByName(DATACACHE_SHEET);
  if (!cacheSheet) {
    cacheSheet = ss.insertSheet(DATACACHE_SHEET);
    Logger.log('New DataCache Sheet created');
  }

  const allRows = [];
  const MAX_COL = 41;

  ALL_SHEET_NAMES.forEach(sheetName => {
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet) return;
    const lastRow = sheet.getLastRow();
    if (lastRow < 3) return;
    const numRows = lastRow - 2;
    const numCols = Math.min(sheet.getLastColumn(), MAX_COL);

    const displayRows = sheet.getRange(3, 1, numRows, numCols).getDisplayValues();
    const valueRows   = sheet.getRange(3, 1, numRows, numCols).getValues();

    for (let i = 0; i < displayRows.length; i++) {
      if (!displayRows[i][0] || String(displayRows[i][0]).trim() === '') continue;

      const safeRow = displayRows[i].map((cell, colIdx) => {
        if (cell === null || cell === undefined) return '';
        if (valueRows[i][colIdx] instanceof Date) {
          const d = valueRows[i][colIdx];
          if (isNaN(d)) return '';
          const dd   = String(d.getDate()).padStart(2, '0');
          const MM   = String(d.getMonth() + 1).padStart(2, '0');
          const yyyy = d.getFullYear();
          const HH   = String(d.getHours()).padStart(2, '0');
          const mm   = String(d.getMinutes()).padStart(2, '0');
          const ss_  = String(d.getSeconds()).padStart(2, '0');
          return `${dd}/${MM}/${yyyy} ${HH}:${mm}:${ss_}`;
        }
        return String(cell);
      });
      allRows.push(safeRow);
    }
  });

  cacheSheet.clearContents();
  if (allRows.length > 0) {
    cacheSheet.getRange(1, 1, allRows.length, allRows[0].length).setValues(allRows);
  }

  let tsSheet = ss.getSheetByName(TIMESTAMP_SHEET);
  if (!tsSheet) tsSheet = ss.insertSheet(TIMESTAMP_SHEET);
  const nowEpoch = Date.now();
  tsSheet.getRange('A1').setValue(nowEpoch);

  Logger.log('DataCache full rebuild: ' + allRows.length + ' baris, ts=' + nowEpoch);
  return nowEpoch;
}

function rebuildDataCachePartial(targetSheetName) {
  const sourceSheetName = TARGET_TO_SOURCE_MAP[targetSheetName];
  if (!sourceSheetName) {
    Logger.log('rebuild Data Cache Partial: source sheet not found for ' + targetSheetName + ' — fallback full rebuild');
    rebuildDataCache();
    return;
  }

  SpreadsheetApp.flush();

  const ss = SpreadsheetApp.openById(SHEET_ID);
  const MAX_COL = 41;

  let cacheSheet = ss.getSheetByName(DATACACHE_SHEET);
  if (!cacheSheet || cacheSheet.getLastRow() < 1) {
    Logger.log('Cache data does not exist/is empty — full rebuild');
    rebuildDataCache();
    return;
  }

  const sourceSheet = ss.getSheetByName(sourceSheetName);
  if (!sourceSheet) {
    Logger.log('Source sheet not found: ' + sourceSheetName);
    return;
  }

  const sourceLastRow = sourceSheet.getLastRow();
  const sourceIdentifiers = new Set();
  const newSourceRows = [];

  if (sourceLastRow >= 3) {
    const numRows = sourceLastRow - 2;
    const numCols = Math.min(sourceSheet.getLastColumn(), MAX_COL);
    const displayRows = sourceSheet.getRange(3, 1, numRows, numCols).getDisplayValues();
    const valueRows   = sourceSheet.getRange(3, 1, numRows, numCols).getValues();

    for (let i = 0; i < displayRows.length; i++) {
      if (!displayRows[i][0] || String(displayRows[i][0]).trim() === '') continue;

      const id = String(displayRows[i][0]).trim();
      sourceIdentifiers.add(id);

      const safeRow = displayRows[i].map((cell, colIdx) => {
        if (cell === null || cell === undefined) return '';
        if (valueRows[i][colIdx] instanceof Date) {
          const d = valueRows[i][colIdx];
          if (isNaN(d)) return '';
          const dd   = String(d.getDate()).padStart(2, '0');
          const MM   = String(d.getMonth() + 1).padStart(2, '0');
          const yyyy = d.getFullYear();
          const HH   = String(d.getHours()).padStart(2, '0');
          const mm   = String(d.getMinutes()).padStart(2, '0');
          const ss_  = String(d.getSeconds()).padStart(2, '0');
          return `${dd}/${MM}/${yyyy} ${HH}:${mm}:${ss_}`;
        }
        return String(cell);
      });
      newSourceRows.push(safeRow);
    }
  }

  const cacheLastRow = cacheSheet.getLastRow();
  const cacheLastCol = cacheSheet.getLastColumn();
  let existingRows = [];

  if (cacheLastRow > 0 && cacheLastCol > 0) {
    const rawCache = cacheSheet.getRange(1, 1, cacheLastRow, cacheLastCol).getValues();
    existingRows = rawCache.filter(r => {
      const id = String(r[0] || '').trim();
      return id !== '' && !sourceIdentifiers.has(id);
    });
  }

  const allRows = [...existingRows, ...newSourceRows];

  const maxCols = allRows.reduce((m, r) => Math.max(m, r.length), 0);
  const normalized = allRows.map(r => {
    const copy = [...r];
    while (copy.length < maxCols) copy.push('');
    return copy;
  });

  cacheSheet.clearContents();
  if (normalized.length > 0) {
    cacheSheet.getRange(1, 1, normalized.length, normalized[0].length).setValues(normalized);
  }

  let tsSheet = ss.getSheetByName(TIMESTAMP_SHEET);
  if (!tsSheet) tsSheet = ss.insertSheet(TIMESTAMP_SHEET);
  const nowEpoch = Date.now();
  tsSheet.getRange('A1').setValue(nowEpoch);

  Logger.log('DataCache partial rebuild: ' + newSourceRows.length + ' line of ' + sourceSheetName + ', total cache: ' + normalized.length + ', ts=' + nowEpoch);
  return nowEpoch;
}
