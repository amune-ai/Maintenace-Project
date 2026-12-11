// ===== Safe sheet submissions for Google Apps Script (proven in production: ID 2027, dneqpwhtsp-search) =====
// One helper does all three guards: missing fields, same request, one locked step.
// Assumes `ss` = the spreadsheet. Rows are arrays A, B, C ... ; columns below are 1-based.

// Compare like a person would: trim, ignore capitals, "02" == 2, dates by day.
function sameValue_(v, tz) {
  if (v instanceof Date) return Utilities.formatDate(v, tz, 'yyyy-MM-dd');
  var s = String(v == null ? '' : v).trim().toLowerCase();
  return /^-?\d+(\.\d+)?$/.test(s) ? String(Number(s)) : s;
}

// opts:
//   keyCols   [3,4,5]     columns that make two rows "the same request" (person ID col for logged-in apps;
//                         the asset + problem cols, without the reporter, for no-login apps)
//   required  {3:'ID', 4:'Center', ...}  columns that must not be empty (readable names for the message)
//   isFreed   function(existingRow) -> true when that earlier request no longer blocks (cancelled, fixed...)
//             existingRow is the whole row A..last read col; may read ANOTHER tab (do it in one block read, and
//             build a lookup once per call: see the dneqpwhtsp example below)
//   lastCol   read up to this column too (the status/cancel col isFreed looks at), default max(keyCols)
//   write     function(sheet) optional custom write (default appendRow(row)); a returned value is passed back
// Returns true | 'MISSING_FIELDS:<names>' | 'DUPLICATE:<earlier col A value>'. Throws when the lock is busy.
function saveOnce_(sheetName, row, opts) {
  var missing = Object.keys(opts.required || {}).filter(function (c) {
    return String(row[c - 1] == null ? '' : row[c - 1]).trim() === '';
  }).map(function (c) { return opts.required[c]; });
  if (missing.length) return 'MISSING_FIELDS:' + missing.join(', ');

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) throw new Error('The system is busy, please try again in a moment. Nothing was saved.');
  try {
    var sheet = ss.getSheetByName(sheetName);
    var n = sheet.getLastRow() - 1;
    if (n > 0) {
      var tz = ss.getSpreadsheetTimeZone();
      var width = Math.max.apply(null, opts.keyCols.concat([opts.lastCol || 0]));
      var data = sheet.getRange(2, 1, n, width).getValues(); // ONE read: reads cost by rows, not width
      var want = opts.keyCols.map(function (c) { return sameValue_(row[c - 1], tz); });
      for (var i = data.length - 1; i >= 0; i--) {
        var r = data[i];
        var same = opts.keyCols.every(function (c, k) { return sameValue_(r[c - 1], tz) === want[k]; });
        if (same && !(opts.isFreed && opts.isFreed(r))) return 'DUPLICATE:' + r[0];
      }
    }
    if (opts.write) { var res = opts.write(sheet); if (res !== undefined) return res; }
    else sheet.appendRow(row);          // atomic: can't overwrite another app's appended row
    SpreadsheetApp.flush();
    return true;
  } finally {
    lock.releaseLock();
  }
}

// ----- Usage: logged-in app (identity from the server session, never from the browser) -----
//   function saveRequest(token, obj) {
//     var u = session_(token);
//     obj.center = String(obj.center || '').trim() || profileCenter_(u.id);   // fill from server first
//     var saved = saveOnce_('Requests', [new Date(), u.name, u.id, obj.center, obj.date, obj.shift], {
//       keyCols: [3, 4, 5, 6],
//       required: { 3: 'ID', 4: 'Center', 5: 'Date', 6: 'Shift' },
//       lastCol: 16,                                                           // read up to col P
//       isFreed: function (r) { return String(r[15]).trim() === 'Submitted'; }  // col P = cancelled flag
//     });
//     if (saved !== true) return saved;  // no email / PDF
//     ...send email / build PDF (outside the lock)...
//     return true;
//   }
//
// ----- Usage: no-login app with generated numbers (dneqpwhtsp-search pattern) -----
//   Numbering needs the same read as the duplicate check, so do it inline instead of saveOnce_:
//   missingFields_ check -> lock -> rows = Data A..N (one read) -> openSameRequest_(rows) -> next number
//   from rows -> appendRow Data + appendRow region tab -> flush -> unlock -> notifications.
//   "Freed" = the region tab's status col says 'Fixed' for that ticket code: read code col .. status col
//   once, build {code: true} for fixed ones, then check each matching row's code.

// ----- Client (index.html) -----
//   google.script.run
//     .withSuccessHandler(function (r) {
//       if (typeof r === 'string' && r.indexOf('MISSING_FIELDS:') === 0) {
//         return Swal.fire({ icon: 'warning', title: 'Not saved', text: 'Please fill: ' + r.slice(15) + '. Nothing was saved.' });
//       }                                               // form kept as is
//       resetForm();
//       if (typeof r === 'string' && r.indexOf('DUPLICATE') === 0) {
//         return Swal.fire({ icon: 'success', title: 'Already submitted ✓', text: 'This request was already received. Nothing was sent twice.' });
//       }
//       showThankYou();
//     })
//     .withFailureHandler(showError)   // busy lock lands here: "try again in a moment"
//     .saveRequest(TOKEN, obj);
//   Use `text:` not `html:` for anything containing user data.
