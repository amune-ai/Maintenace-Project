// submitData: right tab, not-found is an error, missing details, re-sends, lock.
// Usage: node team-leader/tests/submit.test.js
const fs = require('fs'), vm = require('vm'), assert = require('assert');

let tabs, locked, busy, locks, unlocks;
const pad = () => [Array(35).fill('h'), Array(35).fill('h')];
const reset = () => {
  locked = busy = false; locks = unlocks = 0;
  tabs = { Capital: pad(), CapitalSubmited: pad(), MubarakALKabeerProgram: pad(), MubarakALKabeerProgramSubmited: pad() };
};
const sheet = name => ({
  getDataRange: () => ({ getValues: () => tabs[name].map(r => r.slice()) }),
  getRange: (r, c, n = 1, w = 1) => {
    const set = v => { assert(locked, 'write outside the lock'); for (let k = 0; k < w; k++) tabs[name][r - 1][c - 1 + k] = v; };
    return { setValue: set, clearContent: () => set('') };
  },
});
const ctx = vm.createContext({
  SpreadsheetApp: { getActiveSpreadsheet: () => ({ getSheetByName: n => tabs[n] ? sheet(n) : null }), flush: () => {} },
  LockService: { getScriptLock: () => ({ tryLock: () => { if (busy) return false; locked = true; locks++; return true; }, releaseLock: () => { locked = false; unlocks++; } }) },
  Logger: { log: () => {} }, console,
});
vm.runInContext(fs.readFileSync(__dirname + '/../Code.gs', 'utf8'), ctx);
ctx.rebuildDataCachePartial = () => {};

// a ticket the technician answered: M = code, Q = code, R = technician status
const ticket = (tab, code, o = {}) => { const r = Array(35).fill(''); r[12] = r[16] = code; r[17] = 'Fixed'; Object.assign(r, o); tabs[tab].push(r); return tabs[tab].length - 1; };
const req = (code, status) => { const r = Array(18).fill('x'); r[11] = 'ACME'; r[13] = code; r[14] = status; return [r]; };
let failed = 0;
const test = (name, fn) => { reset(); try { fn(); assert.strictEqual(locks, unlocks, 'lock not released'); console.log('ok   ' + name); } catch (e) { failed++; console.log('FAIL ' + name + ': ' + e.message.split('\n')[0]); } };
const P = 'MubarakALKabeerProgramSubmited';

test('every spelling of Mubarak AL Kabeer Program is saved in its own tab', () => {
  ['Mubarak AL Kabeer Program', 'Mubarak ALKabeer Program', ' mubarak al kabeer program '].forEach((s, k) => {
    const i = ticket(P, 'M' + k);
    assert.strictEqual(ctx.submitData(req('M' + k, 'Fixed'), s, 'Lead'), 'Success');
    assert.strictEqual(tabs[P][i][1], 'Fixed'); assert.strictEqual(tabs[P][i][23], 'Lead');
  });
});
test('all 22 regions go to their own tab', () => {
  const names = ['Capital','Hawally','Farwaniya','Jahra','Ahmadi','Mubarak Alkabeer','Adan Center','Amiri Center','Bneid AL Gar','Farwaniya Center','Jaber Center','Jahra Center','Nasser Al Saeed','New Jahra Dental Center','Specialized Center','Ahmadi Program','Capital Program','Hawally Program','Farwaniya Program','Jahra Program','Mubarak AL Kabeer Program','AL Sabah Hospital'];
  const tabFor = n => n === 'Mubarak Alkabeer' ? 'MubarakAlKabeerSubmited' : n.replace(/ /g, '') + 'Submited';
  names.forEach(n => assert.strictEqual(ctx.getTargetSheetName(n), tabFor(n)));
  assert.strictEqual(new Set(names.map(n => ctx.getTargetSheetName(n))).size, 22);
});
test('ticket not found is an error', () => {
  assert.throws(() => ctx.submitData(req('NOPE', 'Fixed'), 'Capital', 'Lead'), /NOPE.*not found/);
});
test('unknown region is an error, never saved in Capital', () => {
  const i = ticket('CapitalSubmited', 'C1');
  assert.throws(() => ctx.submitData(req('C1', 'Fixed'), 'Atlantis', 'Lead'), /Atlantis/);
  assert.strictEqual(tabs.CapitalSubmited[i][1], '');
});
test('missing details are refused and nothing is written', () => {
  ticket('CapitalSubmited', ''); ticket('CapitalSubmited', 'C1');
  const before = JSON.stringify(tabs);
  assert.throws(() => ctx.submitData(req('', 'Not Fixed'), 'Capital', 'Lead'), /Ticket code/);
  assert.throws(() => ctx.submitData(req('C1', ''), 'Capital', 'Lead'), /Fixed or Not Fixed/);
  assert.throws(() => ctx.submitData(req('C1', 'Fixed'), 'Capital', ' '), /Team leader name/);
  assert.strictEqual(JSON.stringify(tabs), before); assert.strictEqual(locks, 0);
});
test('Fixed sent again: first answer stays', () => {
  ticket('CapitalSubmited', 'C1');
  assert.strictEqual(ctx.submitData(req('C1', 'Fixed'), 'Capital', 'Lead'), 'Success');
  const before = JSON.stringify(tabs);
  assert.strictEqual(ctx.submitData(req('C1', 'Fixed'), 'Capital', 'Lead'), 'DUPLICATE');
  assert.strictEqual(ctx.submitData(req('C1', 'Not Fixed'), 'Capital', 'Lead'), 'DUPLICATE');
  assert.strictEqual(JSON.stringify(tabs), before);
});
test('Not Fixed sends it back; re-send changes nothing; 2nd round can be reviewed', () => {
  const i = ticket('CapitalSubmited', 'C1', { 28: 'pdf' });
  assert.strictEqual(ctx.submitData(req('C1', 'Not Fixed'), 'Capital', 'Lead'), 'Success');
  const r = tabs.CapitalSubmited[i];
  assert.deepStrictEqual([r[12], r[17], r[28], r[29], r[30], r[31], r[33], r[34]], ['', '', '', 'C1', 'ACME', 'Not Fixed', 'Lead', '2nd time']);
  r[3] = 'C1'; r[4] = 'new company work'; // the company starts round 2
  const before = JSON.stringify(tabs);
  assert.strictEqual(ctx.submitData(req('C1', 'Not Fixed'), 'Capital', 'Lead'), 'DUPLICATE');
  assert.strictEqual(JSON.stringify(tabs), before); // round 2 work not wiped
  r[16] = 'C1'; r[17] = 'Fixed'; // technician answered round 2
  assert.strictEqual(ctx.submitData(req('C1', 'Fixed'), 'Capital', 'Lead'), 'Success');
  assert.strictEqual(r[1], 'Fixed');
});
test('busy: clear error, nothing written', () => {
  const i = ticket('CapitalSubmited', 'C1'); busy = true;
  assert.throws(() => ctx.submitData(req('C1', 'Fixed'), 'Capital', 'Lead'), /busy/);
  assert.strictEqual(tabs.CapitalSubmited[i][1], '');
});
process.exitCode = failed ? 1 : 0;
