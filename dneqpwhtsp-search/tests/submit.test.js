// submitForm guards: missing fields, same request (device + malfunction, not Fixed), lock.
// Usage: node dneqpwhtsp-search/tests/submit.test.js
const fs = require('fs'), vm = require('vm'), assert = require('assert');

// Data: A..N from row 2. Region tab 'Capital': rows from 3, N (idx 13) = ticket Code, AF (idx 31) = Technician Status.
const tabs = { Data: [Array(14).fill('h')], Capital: [Array(32).fill('h'), Array(32).fill('h')], CapitalSubmited: [['h']] };
const sheet = name => ({
  getLastRow: () => tabs[name].length,
  getRange: (r, c, n, w) => ({ getValues: () => tabs[name].slice(r - 1, r - 1 + n).map(x => { const o = x.slice(c - 1, c - 1 + w); while (o.length < w) o.push(''); return o; }) }),
  appendRow: row => tabs[name].push(row),
});
let locked = false, locks = 0, unlocks = 0, mails = 0;
const ctx = vm.createContext({
  SpreadsheetApp: { openById: () => ({ getSheetByName: n => tabs[n] ? sheet(n) : null }), flush: () => {} },
  LockService: { getScriptLock: () => ({ tryLock: () => { if (locked) return false; locked = true; locks++; return true; }, releaseLock: () => { locked = false; unlocks++; } }) },
  Utilities: { formatDate: () => '12/12/2026 10:00:00' }, Session: { getScriptTimeZone: () => 'Asia/Kuwait' },
  Logger: { log: () => {} }, console,
  GmailApp: { sendEmail: () => { mails++; } }, MailApp: { getRemainingDailyQuota: () => 1 }, UrlFetchApp: { fetch: () => {} },
});
vm.runInContext(fs.readFileSync(__dirname + '/../Code.gs', 'utf8'), ctx);
vm.runInContext('rebuildDataCachePartial = function () {}', ctx);
const submit = f => ctx.submitForm(f);
const form = (o = {}) => Object.assign({ region: 'Capital', clinic: 'Riqqa', room: 'Room 1', name: 'Chair', manufacturer: 'M',
  model: 'X1', serial: 'S100', supplier: '', reporterName: 'Dr A', phone: '12345678', additionalField: 'No power' }, o);
const dataRows = () => tabs.Data.length - 1;
// the region tab mirrors a saved request (its Code in N) with a Technician Status in AF
const mirror = (code, status) => { const r = Array(32).fill(''); r[13] = code; r[31] = status; tabs.Capital.push(r); };

// 1. Missing fields: only what the user fills is required; refused before anything is read or written
assert.strictEqual(submit(form({ reporterName: '', additionalField: ' ' })), 'MISSING_FIELDS:Reporter Name, Malfunction');
assert.strictEqual(submit(form({ region: '' })), 'MISSING_FIELDS:Region');
assert.strictEqual(submit(form({ phone: '1234' })), 'MISSING_FIELDS:Phone Number (8 digits)');
assert.strictEqual(dataRows(), 0); assert.strictEqual(locks, 0);

// device details missing in the device database are still saved (empty)
assert.strictEqual(submit(form({ clinic: '', room: '', name: '', manufacturer: '', model: '', serial: '', supplier: '', additionalField: 'Other' })), 'Success');
assert.strictEqual(dataRows(), 1);
assert.deepStrictEqual([...tabs.Data[1].slice(3, 10)], ['', '', '', '', '', '', '']);
tabs.Data.pop(); tabs.CapitalSubmited.pop(); // keep the rest of the test's numbering as before

// a complete report is saved
assert.strictEqual(submit(form()), 'Success');
assert.strictEqual(dataRows(), 1); assert.strictEqual(tabs.Data[1][0], '#10001Cap');
assert.strictEqual(tabs.CapitalSubmited.length, 2);

// 2. Same device + malfunction, not fixed -> refused, even from another reporter; spaces/capitals don't matter
assert.strictEqual(submit(form({ reporterName: 'Dr B', phone: '87654321' })), 'DUPLICATE:#10001Cap'); // not in region tab yet = open
mirror(tabs.Data[1][13], ''); // now in the region tab, still open
assert.strictEqual(submit(form({ room: ' room 1 ', additionalField: 'NO POWER' })), 'DUPLICATE:#10001Cap');
assert.strictEqual(dataRows(), 1); assert.strictEqual(tabs.CapitalSubmited.length, 2);

// a different malfunction or another device -> saved
assert.strictEqual(submit(form({ additionalField: 'Leaking' })), 'Success');
assert.strictEqual(submit(form({ serial: 'S200' })), 'Success');
assert.strictEqual(dataRows(), 3); assert.strictEqual(tabs.Data[3][0], '#10003Cap');

// Not Fixed still blocks; once Fixed the same device + malfunction can be reported again
tabs.Capital[2][31] = 'Not Fixed';
assert.strictEqual(submit(form()), 'DUPLICATE:#10001Cap');
tabs.Capital[2][31] = 'Fixed';
assert.strictEqual(submit(form()), 'Success');
assert.strictEqual(dataRows(), 4);
// ...and that new report blocks the next re-send
assert.strictEqual(submit(form()), 'DUPLICATE:#10004Cap');

// devices with NO serial: told apart by Name / Manufacturer / Model
const noSerial = o => form(Object.assign({ room: 'Room 9', serial: '', name: 'Chair' }, o));
assert.strictEqual(submit(noSerial()), 'Success');
assert.strictEqual(submit(noSerial({ name: 'Light' })), 'Success');             // other device, same room
assert.strictEqual(submit(noSerial({ model: 'X2' })), 'Success');               // same name, other model
assert.match(submit(noSerial({ name: ' chair ' })), /^DUPLICATE:/);              // the same device again

// region with no region tab: can't tell if fixed -> not blocked
assert.strictEqual(submit(form({ region: 'Hawally' })), undefined); // (no HawallySubmited in this fake sheet)
assert.strictEqual(submit(form({ region: 'Hawally' })), undefined);
assert.strictEqual(tabs.Data.filter(r => r[2] === 'Hawally').length, 2);

// 3. Lock: busy -> nothing written; always released
locked = true;
assert.throws(() => submit(form({ serial: 'S300' })), /busy/);
locked = false;
assert.strictEqual(tabs.Data.filter(r => r[8] === 'S300').length, 0);
assert.strictEqual(locks, unlocks);
assert.strictEqual(mails, 0);
console.log('submit tests passed');
