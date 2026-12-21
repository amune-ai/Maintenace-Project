// submitData / submitData2: right tab, not-found is an error, missing details, re-sends, lock.
// Usage: node technician/tests/submit.test.js
const fs = require('fs'), vm = require('vm'), assert = require('assert');

let tabs, locked, busy, locks, unlocks, pdfs, pdfHook;
const reset = () => {
  tabs = {}; locked = busy = false; locks = unlocks = pdfs = 0; pdfHook = null;
  ['CapitalSubmited', 'MubarakAlKabeerSubmited', 'MubarakALKabeerProgramSubmited'].forEach(n => tabs[n] = [Array(35).fill('h'), Array(35).fill('h')]);
};
const sheet = name => ({
  getDataRange: () => ({ getValues: () => tabs[name].map(r => r.slice()) }),
  getRange: (r, c) => ({ setValue: v => { assert(locked, 'write outside the lock'); tabs[name][r - 1][c - 1] = v; } }),
});
const ctx = vm.createContext({
  SpreadsheetApp: { openById: () => ({ getSheetByName: n => tabs[n] ? sheet(n) : null }), flush: () => {} },
  LockService: { getScriptLock: () => ({ tryLock: () => { if (busy) return false; locked = true; locks++; return true; }, releaseLock: () => { locked = false; unlocks++; } }) },
  Logger: { log: () => {} }, console: { log: () => {} },
});
vm.runInContext(fs.readFileSync(__dirname + '/../Code.gs', 'utf8'), ctx);
ctx.rebuildDataCachePartial = () => {};
ctx.generatePdf = () => { assert(!locked, 'PDF made while holding the lock'); pdfs++; if (pdfHook) pdfHook(); return 'pdf' + pdfs; };

// a ticket in a region tab: D = code (Q/R empty until the technician answers)
const ticket = (tab, code, o = {}) => { const r = Array(35).fill(''); r[3] = code; Object.assign(r, o); tabs[tab].push(r); return tabs[tab].length - 1; };
const req = (region, code, status, last = '') => { const r = Array(21).fill('x'); r[2] = region; r[13] = code; r[14] = status; return [[...r, last]]; };
const req2 = (region, code) => { const r = Array(24).fill('x'); r[2] = region; r[13] = code; r[14] = 'Fixed'; r[21] = 'ts'; r[22] = 'why'; return [[...r, 'note']]; };
let failed = 0;
const test = (name, fn) => { reset(); try { fn(); assert.strictEqual(locks, unlocks, 'lock not released'); console.log('ok   ' + name); } catch (e) { failed++; console.log('FAIL ' + name + ': ' + e.message.split('\n')[0]); } };
const P = 'MubarakALKabeerProgramSubmited';

test('every spelling of Mubarak AL Kabeer Program is saved in its own tab', () => {
  ['Mubarak AL Kabeer Program', 'Mubarak ALKabeer Program', ' mubarak al kabeer program '].forEach((s, k) => {
    const i = ticket(P, 'M' + k);
    assert.strictEqual(ctx.submitData(req(s, 'M' + k, 'Not Fixed', 'No parts'), '', 'T'), 'Success');
    assert.strictEqual(tabs[P][i][17], 'Not Fixed'); assert.strictEqual(tabs[P][i][20], 'No parts');
  });
});
test('Mubarak Alkabeer (not Program) keeps its own tab', () => {
  const i = ticket('MubarakAlKabeerSubmited', 'K1');
  ctx.submitData(req('Mubarak Alkabeer', 'K1', 'Not Fixed', 'r'));
  assert.strictEqual(tabs.MubarakAlKabeerSubmited[i][17], 'Not Fixed');
});
test('all 22 regions go to their own tab', () => {
  const names = ['Capital','Hawally','Farwaniya','Jahra','Ahmadi','Mubarak Alkabeer','Adan Center','Amiri Center','Bneid AL Gar','Farwaniya Center','Jaber Center','Jahra Center','Nasser Al Saeed','New Jahra Dental Center','Specialized Center','Ahmadi Program','Capital Program','Hawally Program','Farwaniya Program','Jahra Program','Mubarak AL Kabeer Program','AL Sabah Hospital'];
  const tabFor = n => n === 'Mubarak Alkabeer' ? 'MubarakAlKabeerSubmited' : n.replace(/ /g, '') + 'Submited';
  names.forEach(n => assert.strictEqual(ctx.getTargetSheetNameByRegion(n), tabFor(n)));
  assert.strictEqual(new Set(names.map(n => ctx.getTargetSheetNameByRegion(n))).size, 22);
});
test('ticket not found is an error, no PDF', () => {
  assert.throws(() => ctx.submitData(req('Capital', 'NOPE', 'Fixed')), /NOPE.*not found/);
  assert.throws(() => ctx.submitData2(req2('Capital', 'NOPE')), /NOPE.*not found/);
  assert.strictEqual(pdfs, 0);
});
test('unknown region is an error, never saved in Capital', () => {
  const i = ticket('CapitalSubmited', 'C1');
  assert.throws(() => ctx.submitData(req('Atlantis', 'C1', 'Not Fixed', 'r')), /Atlantis/);
  assert.strictEqual(tabs.CapitalSubmited[i][17], '');
});
test('missing details are refused and nothing is written', () => {
  ticket('CapitalSubmited', ''); ticket('CapitalSubmited', 'C1');
  const before = JSON.stringify(tabs);
  assert.throws(() => ctx.submitData(req('Capital', ' ', 'Fixed')), /Ticket code/);
  assert.throws(() => ctx.submitData(req('Capital', 'C1', '')), /Fixed or Not Fixed/);
  assert.throws(() => ctx.submitData(req('Capital', 'C1', 'Not Fixed', ' ')), /Reason/);
  assert.throws(() => ctx.submitData2(req2('Capital', '')), /Ticket code/);
  assert.strictEqual(JSON.stringify(tabs), before); assert.strictEqual(locks, 0);
});
test('Fixed saves notes and PDF; notes are optional', () => {
  const i = ticket('CapitalSubmited', 'C1');
  assert.strictEqual(ctx.submitData(req('Capital', 'C1', 'Fixed', '')), 'Success');
  const r = tabs.CapitalSubmited[i];
  assert.deepStrictEqual([r[16], r[17], r[21], r[28]], ['C1', 'Fixed', '', 'pdf1']);
});
test('sent again: first answer stays, no second PDF', () => {
  const i = ticket('CapitalSubmited', 'C1');
  ctx.submitData(req('Capital', 'C1', 'Fixed', 'a'));
  const before = JSON.stringify(tabs);
  assert.strictEqual(ctx.submitData(req('Capital', 'C1', 'Fixed', 'a')), 'DUPLICATE');
  assert.strictEqual(ctx.submitData(req('Capital', 'C1', 'Not Fixed', 'r')), 'DUPLICATE');
  assert.strictEqual(ctx.submitData2(req2('Capital', 'C1')), 'DUPLICATE');
  assert.strictEqual(JSON.stringify(tabs), before); assert.strictEqual(pdfs, 1);
});
test('a "pending" status does not count as an answer', () => {
  ticket('CapitalSubmited', 'C1', { 17: 'pending' });
  assert.strictEqual(ctx.submitData(req('Capital', 'C1', 'Not Fixed', 'r')), 'Success');
});
test('Not Fixed then Fixed from the Not Fixed list works', () => {
  const i = ticket('CapitalSubmited', 'C1');
  ctx.submitData(req('Capital', 'C1', 'Not Fixed', 'r'));
  assert.strictEqual(ctx.submitData2(req2('Capital', 'C1')), 'Success');
  const r = tabs.CapitalSubmited[i];
  assert.deepStrictEqual([r[17], r[19], r[20], r[21], r[28]], ['Fixed', 'ts', 'why', 'note', 'pdf1']);
});
test('2nd round (code only in AD) works; old Not Fixed list is refused', () => {
  const i = ticket('CapitalSubmited', '', { 29: 'C1' });
  assert.throws(() => ctx.submitData2(req2('Capital', 'C1')), /changed/);
  assert.strictEqual(ctx.submitData(req('Capital', 'C1', 'Fixed', 'n')), 'Success');
  assert.strictEqual(tabs.CapitalSubmited[i][28], 'pdf1');
});
test('row moved while the PDF is made: link still lands on the right ticket', () => {
  ticket('CapitalSubmited', 'C1');
  pdfHook = () => tabs.CapitalSubmited.splice(2, 0, Array(35).fill('other'));
  ctx.submitData(req('Capital', 'C1', 'Fixed', 'n'));
  assert.strictEqual(tabs.CapitalSubmited[2][28], 'other'); assert.strictEqual(tabs.CapitalSubmited[3][28], 'pdf1');
});
test('PDF failure keeps the saved answer and notes the error', () => {
  const i = ticket('CapitalSubmited', 'C1');
  pdfHook = () => { throw new Error('drive down'); };
  assert.strictEqual(ctx.submitData(req('Capital', 'C1', 'Fixed', 'n')), 'Success');
  assert.strictEqual(tabs.CapitalSubmited[i][17], 'Fixed'); assert.match(tabs.CapitalSubmited[i][28], /PDF Error/);
});
test('busy: clear error, nothing written', () => {
  const i = ticket('CapitalSubmited', 'C1'); busy = true;
  assert.throws(() => ctx.submitData(req('Capital', 'C1', 'Not Fixed', 'r')), /busy/);
  assert.strictEqual(tabs.CapitalSubmited[i][17], '');
});
process.exitCode = failed ? 1 : 0;
