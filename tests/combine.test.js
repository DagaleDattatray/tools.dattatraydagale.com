import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { read, utils, write } from 'xlsx';
import { combine, load, save } from '../src/lib/combine.js';

const csv = t => new TextEncoder().encode(t);
const book = (sheets, { type = 'xlsx', hidden = [], date1904 } = {}) => {
  const b = utils.book_new();
  for (const [n, rows] of Object.entries(sheets)) utils.book_append_sheet(b, utils.aoa_to_sheet(rows), n);
  b.Workbook = { Sheets: b.SheetNames.map(n => ({ name: n, Hidden: hidden.includes(n) ? 1 : 0 })), WBProps: { date1904 } };
  return new Uint8Array(write(b, { type: 'array', bookType: type }));
};
const parts = (...files) => files.flatMap(([n, b]) => load(n, b).sheets.filter(s => s.on).map(s => ({ file: n, sheet: s, head: s.head })));
const plain = r => r.body.map(row => Array.from(row, c => c?.v ?? null));
const reopen = r => { const b = read(save(r), { type: 'array', cellNF: true }); return b.Sheets.Combined; };
const day = (v, z = 'dd/mm/yyyy') => ({ t: 'n', v, z });

test('matches columns by heading, whatever their order', () => {
  const r = combine(parts(['a.xlsx', book({ S: [['Order No.', 'City'], [1, 'Pune']] })], ['b.xlsx', book({ S: [['city', 'order_no', 'Note'], ['Thane', 2, 'late']] })]));
  assert.deepEqual(r.names, ['From file', 'Order No.', 'City', 'Note']);
  assert.deepEqual(plain(r), [['a.xlsx', 1, 'Pune', null], ['b.xlsx', 2, 'Thane', 'late']]);
});
test('skips title lines, blank rows and empty columns', () => {
  const r = combine(parts(['a.xlsx', book({ S: [['Sales report'], [], ['Item', '', 'Qty'], ['Tea', '', 2], [], ['Milk', '', 1]] })]), { addFile: false });
  assert.deepEqual([r.names, plain(r)], [['Item', 'Qty'], [['Tea', 2], ['Milk', 1]]]);
});
test('CSV keeps leading zeros, long numbers and dates as written', () => {
  const r = combine(parts(['a.csv', csv('Code,Account,Date,Amt\n00123,12345678901234567890,03/11/26,"1,200"\n7,9,4/5/26,-2.50\n')]), { addFile: false });
  assert.deepEqual(plain(r), [['00123', '12345678901234567890', '03/11/26', '1,200'], [7, 9, '4/5/26', -2.5]]);
  const s = reopen(r); assert.deepEqual([s.A2.t, s.A2.v, s.B2.v, s.C2.v, s.D3.v], ['s', '00123', '12345678901234567890', '03/11/26', -2.5]);
});
test('CSV in other encodings and separators', () => {
  const u16 = Uint8Array.from([0xff, 0xfe, ...new Uint8Array(Uint16Array.from('Name\tCity\nआशा\tपुणे\n', c => c.charCodeAt(0)).buffer)]);
  assert.deepEqual(plain(combine(parts(['a.csv', u16]), { addFile: false })), [['आशा', 'पुणे']]);
  assert.deepEqual(plain(combine(parts(['a.csv', csv('Name;City\nआशा;पुणे\n')]), { addFile: false })), [['आशा', 'पुणे']]);
  assert.deepEqual(plain(combine(parts(['a.csv', Uint8Array.from([...csv('Name,City\nJos'), 0xe9, ...csv(',Goa\n')])]), { addFile: false })), [['José', 'Goa']]);
});
test('dates stay the same day, also from 1904 files', () => {
  const s = reopen(combine(parts(['a.xlsx', book({ S: [['Date'], [day(46329)]] })], ['b.xlsx', book({ S: [['Date'], [day(46329 - 1462)]] }, { date1904: true })])));
  assert.deepEqual([s.B2.v, s.B2.z, s.B3.v], [46329, 'dd/mm/yyyy', 46329]);
});
test('old .xls files and web tables named .xls', () => {
  const r = combine(parts(['a.xls', book({ S: [['Id', 'City'], [1, 'Pune']] }, { type: 'biff8' })], ['b.xls', csv('<html><table><tr><th>Id</th><th>City</th></tr><tr><td>007</td><td>Goa</td></tr></table></html>')]), { addFile: false });
  assert.deepEqual(plain(r), [[1, 'Pune'], ['007', 'Goa']]);
});
test('ticks sheets with the same headings, not hidden or different ones', () => {
  const f = load('a.xlsx', book({ Jan: [['Id', 'City'], [1, 'Pune']], Feb: [['Id', 'City'], [2, 'Goa']], Notes: [['Remember'], ['x']], Old: [['Id', 'City'], [3, 'Goa']] }, { hidden: ['Old'] }));
  assert.deepEqual(f.sheets.map(s => [s.name, s.on]), [['Jan', true], ['Feb', true], ['Notes', false], ['Old', false]]);
  assert.deepEqual(plain(combine(f.sheets.filter(s => s.on).map(s => ({ file: 'a.xlsx', sheet: s, head: s.head })))).map(r => r[0]), ['a.xlsx (Jan)', 'a.xlsx (Feb)']);
});
test('joins two headings when asked, never two from one sheet', () => {
  const p = parts(['a.xlsx', book({ S: [['Item', 'Qty'], ['Tea', 1]] })], ['b.xlsx', book({ S: [['Item', 'Quantity'], ['Milk', 2]] })]);
  const r = combine(p, { same: { quantity: 'qty' }, addFile: false });
  assert.deepEqual([r.names, plain(r)], [['Item', 'Qty'], [['Tea', 1], ['Milk', 2]]]);
  const bad = combine(p, { same: { qty: 'item' }, addFile: false }); assert.deepEqual([bad.same, bad.names], [{}, ['Item', 'Qty', 'Quantity']]);
});
test('a repeated heading loses nothing, and % is not the plain column', () => {
  const r = combine(parts(['a.xlsx', book({ S: [['Amt', 'Amt', 'Amt %'], ['x', 'y', 'z']] })], ['b.xlsx', book({ S: [['From file', 'Amt'], ['old', 'w']] })]));
  assert.deepEqual(r.names, ['From file', 'Amt', 'Amt (2)', 'Amt %', 'From file (2)']);
  assert.deepEqual(plain(r), [['a.xlsx', 'x', 'y', 'z', null], ['b.xlsx', 'w', null, null, 'old']]);
});
test('total rows are counted, and left out only when asked', () => {
  const p = parts(['a.xlsx', book({ S: [['Name', 'Amt'], ['Total Fitness Ltd', 5], ['Grand Total:', 5]] })]);
  assert.deepEqual([combine(p).totals, combine(p).body.length, combine(p, { skipTotals: true }).body.length], [1, 2, 1]);
});
test('warns when a column mixes numbers and text', () => {
  assert.deepEqual(combine(parts(['a.xlsx', book({ S: [['Amt'], [5], ['₹6'], [7]] })])).mixed, [{ name: 'Amt', n: 2, s: 1 }]);
});
test('text that looks like a formula stays text', () => {
  const s = reopen(combine(parts(['a.csv', csv('X\n"=1+1"\n')]), { addFile: false })); assert.deepEqual([s.A2.t, s.A2.v, s.A2.f], ['s', '=1+1', undefined]);
});
test('says why a file cannot be read', () => {
  assert.throws(() => load('a', new Uint8Array()), /empty/);
  assert.throws(() => load('a', csv('%PDF-1.7 hello')), /isn't an Excel/);
  assert.throws(() => load('a', Uint8Array.from([0x89, 0x50, 0x4e, 0x47, 0, 0])), /isn't an Excel/);
  assert.throws(() => load('a', Uint8Array.from([0x50, 0x4b, 3, 4, 1, 2, 3])), /damaged/);
  assert.throws(() => load('a', book({ S: [[]] })), /empty/);
});
test('50,000 rows in, 50,000 rows out', () => {
  const rows = [['Id', 'Amt'], ...Array.from({ length: 25000 }, (_, i) => [i, i / 4])], r = combine(parts(['a.xlsx', book({ S: rows })], ['b.xlsx', book({ S: rows })]));
  assert.equal(utils.decode_range(reopen(r)['!ref']).e.r, 50000);
  assert.equal(r.body.reduce((s, x) => s + x[2].v, 0), 2 * rows.slice(1).reduce((s, x) => s + x[1], 0));
});
test('a formula with no saved result becomes a gap with a warning, never a 0', () => {
  const file = n => load(n, new Uint8Array(readFileSync(new URL(`./files/${n}`, import.meta.url)))).sheets[0], rows = sheet => plain(combine([{ file: 'a', sheet, head: 0 }], { addFile: false }));
  const a = file('unsaved-formula.xlsx'), b = file('no-result-formula.xlsx');
  assert.deepEqual([a.lost, rows(a)], [1, [['Tea', null], ['Milk', 4]]]);
  assert.deepEqual([b.lost, b.zeros, rows(b)], [1, 1, [['Tea', null], ['Milk', 0]]]); // the real 0 stays
});
