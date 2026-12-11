// Page: regions load first; choosing a region loads only that region's devices, once; dropdowns cascade.
// Usage: node dneqpwhtsp-search/tests/page-load.test.js
const fs = require('fs'), vm = require('vm'), assert = require('assert');
const html = fs.readFileSync(__dirname + '/../index.html', 'utf8');
const script = html.slice(html.lastIndexOf('<script>') + 8, html.lastIndexOf('</script>'));

const els = {};
const el = id => els[id] || (els[id] = {
  id, value: '', disabled: false, options: [], listeners: {}, classList: { add() {}, remove() {} },
  set innerHTML(h) { this.options = []; this._html = h; }, get innerHTML() { return this._html; },
  appendChild(o) { this.options.push(o.value); },
  addEventListener(t, f) { (this.listeners[t] = this.listeners[t] || []).push(f); },
  fire(t) { (this.listeners[t] || []).forEach(f => f({ preventDefault() {} })); },
  reset() {},
});
const calls = [];
const runner = () => { const c = { ok: null, fail: null };
  const p = new Proxy({}, { get: (_, k) => k === 'withSuccessHandler' ? f => { c.ok = f; return p; }
    : k === 'withFailureHandler' ? f => { c.fail = f; return p; } : (...a) => { calls.push({ fn: k, args: a, ...c }); } });
  return p; };
const ctx = vm.createContext({
  document: { getElementById: el, createElement: () => ({}) },
  Swal: { fire() {}, close() {}, showLoading() {} },
  google: { script: { get run() { return runner(); } } },
  console,
});
vm.runInContext(script, ctx);
const last = fn => calls.filter(c => c.fn === fn).pop();

// page load asks only for names + malfunctions
assert.strictEqual(calls.length, 1); assert.strictEqual(calls[0].fn, 'getInitData');
calls[0].ok({ regions: ['Capital', 'Hawally'], additionalOptions: ['No power'] });
assert.deepStrictEqual(el('region').options, ['Capital', 'Hawally']);
assert.deepStrictEqual(el('additionalField').options, ['No power']);
assert.strictEqual(el('region').disabled, false);
assert.strictEqual(el('clinic').disabled, true);

// choosing a region: 'change' + 'input' both fire, but its devices load ONCE
el('region').value = 'Capital'; el('region').fire('change'); el('region').fire('input');
assert.strictEqual(calls.filter(c => c.fn === 'getRegionData').length, 1);
assert.deepStrictEqual(last('getRegionData').args, ['Capital']);
last('getRegionData').ok([
  ['Capital', 'Riqqa', 'Room 1', 'Chair', 'M', 'X1', 'S1', 'Sup A'],
  ['Capital', 'Riqqa', 'Room 2', 'Unit', 'M', 'X2', 'S2', 'Sup B'],
  ['Capital', 'Fintas', 'Room 1', 'Chair', 'M', 'X3', 'S3', ''],
]);
assert.deepStrictEqual(el('clinic').options, ['Fintas', 'Riqqa']);
assert.strictEqual(el('clinic').disabled, false);

// cascade down to serial + supplier
el('clinic').value = 'Riqqa'; el('clinic').fire('change');
assert.deepStrictEqual(el('room').options, ['Room 1', 'Room 2']);
el('room').value = 'Room 2'; el('room').fire('change');
el('name').value = 'Unit'; el('name').fire('change');
el('manufacturer').value = 'M'; el('manufacturer').fire('change');
el('model').value = 'X2'; el('model').fire('change');
assert.strictEqual(el('serial').value, 'S2'); assert.strictEqual(el('supplier').value, 'Sup B');

// switching region while a load is in flight: the late answer for the old region is ignored
el('region').value = 'Hawally'; el('region').fire('change');
const hawally = last('getRegionData');
el('region').value = 'Capital'; el('region').fire('change');
const capital = last('getRegionData');
capital.ok([['Capital', 'Riqqa', 'Room 1', 'Chair', 'M', 'X1', 'S1', '']]);
hawally.ok([['Hawally', 'Salwa', 'Room 9', 'Chair', 'M', 'X', 'H1', '']]);
assert.deepStrictEqual(el('clinic').options, ['Riqqa']);

// a failed region load can be retried by choosing it again
el('region').value = 'Hawally'; el('region').fire('change');
last('getRegionData').fail({ message: 'boom' });
el('region').value = 'Hawally'; el('region').fire('change');
assert.deepStrictEqual(last('getRegionData').args, ['Hawally']);
assert.notStrictEqual(last('getRegionData'), hawally);
console.log('page-load tests passed');
