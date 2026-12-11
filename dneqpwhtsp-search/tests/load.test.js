// Fast page load: the device list is read once into the cache, per region; visits never open the sheet.
// Usage: node dneqpwhtsp-search/tests/load.test.js
const fs = require('fs'), vm = require('vm'), assert = require('assert');

// Dependent Dropdown3: A Region .. H Supplier, L Malfunction (only on a few rows). One big region (> 100 KB).
const rows = [];
for (let i = 0; i < 6000; i++) rows.push(['Capital', 'Clinic ' + (i % 40), 'Room ' + (i % 7), 'Unit ' + i, 'Maker', 'Model X', 'SN-' + i, 'Supplier Co', '', '', '', '']);
for (let i = 0; i < 50; i++) rows.push(['Hawally', 'Salwa', 'Room 1', 'Chair ' + i, 'M', 'X', 'H-' + i, '', '', '', '', '']);
rows.push(['', '', '', '', '', '', '', '', '', '', '', '']); // empty row
rows[0][11] = 'No power'; rows[1][11] = 'Leaking'; rows[2][11] = 'No power'; rows[3][11] = 'Broken';

let opens = 0;
const store = {};
const cache = {
  get: k => (k in store ? store[k] : null),
  put: (k, v) => { assert.ok(Buffer.byteLength(v) <= 100000, 'value over 100 KB: ' + k); store[k] = v; },
  putAll: o => Object.keys(o).forEach(k => cache.put(k, o[k])),
  getAll: ks => { const r = {}; ks.forEach(k => { if (k in store) r[k] = store[k]; }); return r; },
};
const ctx = vm.createContext({
  SpreadsheetApp: { openById: () => { opens++; return { getSheetByName: () => ({
    getLastRow: () => rows.length + 1,
    getRange: (r, c, n, w) => ({ getDisplayValues: () => rows.slice(r - 2, r - 2 + n).map(x => x.slice(c - 1, c - 1 + w)) }),
  }) }; } },
  CacheService: { getScriptCache: () => cache },
  Logger: { log: () => {} },
});
vm.runInContext(fs.readFileSync(__dirname + '/../Code.gs', 'utf8'), ctx);
const run = s => vm.runInContext(s, ctx);

// first visit builds the cache (one read), and gets only names + malfunctions
const init = run('getInitData()');
assert.deepStrictEqual([...init.regions], ['Capital', 'Hawally']);
assert.deepStrictEqual([...init.additionalOptions], ['Broken', 'Leaking', 'No power']);
assert.strictEqual(opens, 1);
assert.ok(JSON.stringify(init).length < 1000);

// every later visit and region load comes from the cache: the sheet is never opened again
for (let i = 0; i < 20; i++) { run('getInitData()'); run("getRegionData('Capital')"); }
assert.strictEqual(opens, 1);

// a region's rows come back exactly as in the sheet (A..H), even when split over several cache values
const cap = run("getRegionData('Capital')");
assert.strictEqual(cap.length, 6000);
assert.deepStrictEqual([...cap[1234]], rows[1234].slice(0, 8));
assert.ok(Object.keys(store).filter(k => k.indexOf('_0_') > 0).length > 1, 'big region split into chunks');
assert.strictEqual(run("getRegionData('Hawally')").length, 50);
assert.deepStrictEqual([...run("getRegionData('Nowhere')")], []);

// a chunk evicted from the cache -> rebuilt from the sheet, still the right rows
delete store[Object.keys(store).find(k => k.indexOf('_0_1') > 0)];
assert.strictEqual(run("getRegionData('Capital')").length, 6000);
assert.strictEqual(opens, 2);

// refresh (the 15-min trigger) picks up a device added to the sheet
rows.push(['Hawally', 'Salwa', 'Room 2', 'New Chair', 'M', 'X', 'H-NEW', '', '', '', '', '']);
run('refreshDeviceCache()');
assert.strictEqual(run("getRegionData('Hawally')").length, 51);
console.log('load tests passed');
