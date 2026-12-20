// Reads spreadsheets and joins their rows into one sheet. Runs in the visitor's browser (see worker.js) and in the tests.
import { CFB, read, SSF, utils, write } from 'xlsx';

const MAX_ROWS = 1048576; // the most rows one Excel sheet can hold
const filled = c => c && c.v !== undefined && c.v !== null && String(c.v).trim() !== '';
const text = c => (filled(c) ? String(c.t === 'n' ? c.w ?? c.v : c.v).replace(/\s+/g, ' ').trim() : '');
const isDate = c => c?.t === 'n' && !!c.z && SSF.is_date(c.z);
// "Order No." and "order_no" are the same heading. "Discount" and "Discount %" aren't.
const keyOf = name => name.toLowerCase().replace(/[\s._:\-]+/g, '') || name;

function decode(bytes) {
  if (bytes[0] === 0xff && bytes[1] === 0xfe) return new TextDecoder('utf-16le').decode(bytes);
  if (bytes[0] === 0xfe && bytes[1] === 0xff) return new TextDecoder('utf-16be').decode(bytes);
  if (bytes.subarray(0, 4000).includes(0) || String.fromCharCode(...bytes.subarray(0, 4)) === '%PDF') throw new Error("This isn't an Excel or CSV file.");
  try { return new TextDecoder('utf-8', { fatal: true }).decode(bytes); } catch { return new TextDecoder('windows-1252').decode(bytes); }
}

// Finds the headings, skipping title lines above them: the first nearly full row that is all text.
function findHead(rows) {
  const top = rows.slice(0, 25).map(r => (r ?? []).filter(filled)), most = Math.max(0, ...top.map(r => r.length));
  const full = r => r.length && r.length >= most * 0.6, i = top.findIndex(r => full(r) && r.every(c => c.t === 's'));
  return i >= 0 ? i : Math.max(0, top.findIndex(full));
}

// The library gives 0 both for a formula that equals 0 and for one that was saved without a result. This finds the second kind, as one set of cells for each sheet.
function noResult(bytes) {
  const zip = CFB.read(bytes, { type: 'array' }), get = path => { const f = CFB.find(zip, `/${path}`)?.content; return f ? new TextDecoder().decode(Uint8Array.from(f)) : ''; };
  const attr = (tag, name) => tag.match(new RegExp(`(?:^|\\s)${name}="([^"]*)"`))?.[1], paths = {}, found = [];
  for (const [tag] of get('xl/_rels/workbook.xml.rels').matchAll(/<(?:\w+:)?Relationship\s[^>]*>/g)) paths[attr(tag, 'Id')] = attr(tag, 'Target').replace(/^\/?(xl\/)?/, 'xl/');
  for (const [tag] of get('xl/workbook.xml').matchAll(/<(?:\w+:)?sheet\s[^>]*>/g)) {
    const cells = new Set(); found.push(cells);
    for (const [, open, inside] of get(paths[attr(tag, 'r:id')]).matchAll(/<(?:\w+:)?c\s([^>]*[^/])>(.*?)<\/(?:\w+:)?c>/gs)) if (/<(?:\w+:)?f[\s/>]/.test(inside) && !/<(?:\w+:)?v[\s/>]/.test(inside)) cells.add(attr(open, 'r'));
  }
  return found;
}

export function load(name, bytes) {
  if (!bytes.length) throw new Error('This file is empty.');
  const real = (bytes[0] === 0x50 && bytes[1] === 0x4b) || (bytes[0] === 0xd0 && bytes[1] === 0xcf); // .xlsx or .xls
  let book;
  if (real) {
    try { book = read(bytes, { type: 'array', cellNF: true, dense: true, sheetStubs: true }); }
    catch (e) { throw new Error(/password|encrypt/i.test(e.message) ? 'This file has a password. Remove it in Excel, then try again.' : "I couldn't read this file. It may be damaged."); }
  } else book = read(decode(bytes), { type: 'string', raw: true, dense: true }); // raw: keeps 00123 and 03/11/26 exactly as written
  const shift = real && book.Workbook?.WBProps?.date1904 ? 1462 : 0; // some old Mac files count days from 1904
  const zero = c => c?.f && c.t === 'n' && c.v === 0, unsure = real && bytes[0] === 0x50 && book.SheetNames.some(n => (book.Sheets[n]['!data'] ?? []).some(row => row?.some(zero)));
  const missing = unsure ? noResult(bytes) : [];
  const sheets = book.SheetNames.map((sheet, i) => {
    let lost = 0, formulas = 0, zeros = 0;
    const rows = Array.from(book.Sheets[sheet]['!data'] ?? [], (row, y) => Array.from(row ?? [], (c, x) => {
      if (!c) return;
      if (c.f) { if (c.v === undefined || c.t === 'z' || (zero(c) && missing[i]?.has(utils.encode_cell({ r: y, c: x })))) { lost++; return; } formulas++; if (zero(c)) zeros++; }
      if (c.t === 'z') return;
      if (!filled(c)) return;
      if (!real) { const v = String(c.v).trim(); return /^-?(0|[1-9]\d{0,14})(\.\d+)?$/.test(v) ? { t: 'n', v: Number(v) } : { t: 's', v: String(c.v) }; }
      const out = { t: c.t, v: c.v, w: c.w };
      if (c.z && c.z !== 'General') out.z = c.z;
      if (shift && isDate(out)) out.v += shift;
      return out;
    }));
    return { name: sheet, rows, head: findHead(rows), hidden: !!book.Workbook?.Sheets?.[i]?.Hidden, lost, zeros: zeros === formulas ? zeros : 0 };
  }).filter(s => s.rows.some(r => r.some(filled)));
  if (!sheets.length) throw new Error('This file is empty.');
  // Tick the first sheet that isn't hidden, and any other that has mostly the same headings.
  const first = sheets.find(s => !s.hidden) ?? sheets[0], mine = new Set(heads(first, first.head).map(h => h.key));
  sheets.forEach(s => { const h = heads(s, s.head); s.on = s === first || (!s.hidden && h.filter(x => mine.has(x.key)).length >= Math.max(h.length, mine.size) / 2); });
  return { name, sheets };
}

// The columns of one sheet. Empty ones are left out, and a repeated heading gets a number.
function heads(sheet, head) {
  const seen = {}, row = sheet.rows[head] ?? [], used = [];
  for (let r = head; r < sheet.rows.length; r++) sheet.rows[r].forEach((c, i) => { if (filled(c)) used[i] = true; });
  return Array.from(used, (u, i) => {
    if (!u) return;
    const base = text(row[i]) || `Column ${utils.encode_col(i)}`, k = keyOf(base), n = (seen[k] = (seen[k] ?? 0) + 1);
    return { at: i, name: n > 1 ? `${base} (${n})` : base, key: n > 1 ? `${k}#${n}` : k };
  }).filter(Boolean);
}

const isTotal = row => { const c = row.find(filled); return c?.t === 's' && /^(grand|sub)?[\s-]*totals?[\s:.=-]*$/i.test(c.v.trim()); };

// parts: [{ file, sheet, head }]. same: { heading key: key of the column it belongs to }.
export function combine(parts, { same = {}, addFile = true, skipTotals = false } = {}) {
  const all = new Map(), each = parts.map(p => heads(p.sheet, p.head));
  each.forEach((hs, i) => hs.forEach(h => { if (!all.has(h.key)) all.set(h.key, { key: h.key, name: h.name, in: [] }); all.get(h.key).in.push(i); }));
  // Two headings can be joined only if no sheet has both.
  const taken = new Map([...all].map(([k, c]) => [k, new Set(c.in)])), to = {};
  for (const [from, into] of Object.entries(same)) {
    if (from === into || !all.has(from) || !all.has(into) || to[into] || Object.values(to).includes(from) || all.get(from).in.some(i => taken.get(into).has(i))) continue;
    to[from] = into; all.get(from).in.forEach(i => taken.get(into).add(i));
  }
  const columns = [...all.values()].filter(c => !to[c.key]), place = new Map(columns.map((c, i) => [c.key, i])), pad = addFile ? 1 : 0;
  const names = [], body = [], counts = [], preview = [], kinds = columns.map(() => ({ n: 0, s: 0 }));
  if (addFile) names.push('From file');
  columns.forEach(c => { let name = c.name; for (let n = 2; names.some(x => x.toLowerCase() === name.toLowerCase()); n++) name = `${c.name} (${n})`; names.push(name); });
  let totals = 0;
  parts.forEach((p, i) => {
    const several = parts.some((q, j) => j !== i && q.file === p.file), from = { t: 's', v: several ? `${p.file} (${p.sheet.name})` : p.file };
    const spots = each[i].map(h => [h.at, place.get(to[h.key] ?? h.key)]);
    let rows = 0, shown = 0;
    for (let r = p.head + 1; r < p.sheet.rows.length; r++) {
      const row = p.sheet.rows[r];
      if (!row.some(filled)) continue;
      const total = isTotal(row); if (total) totals++;
      if (total && skipTotals) continue;
      const out = new Array(names.length); if (addFile) out[0] = from;
      for (const [a, b] of spots) { const c = row[a]; if (filled(c)) { out[b + pad] = c; kinds[b][c.t === 'n' ? 'n' : 's']++; } }
      body.push(out); rows++;
      if (shown++ < 3) preview.push(out);
    }
    counts.push(rows);
  });
  return { names, body, counts, totals, all: [...all.values()], same: to, preview: preview.slice(0, 15).map(r => Array.from(r, show)), mixed: columns.map((c, i) => ({ name: names[i + pad], ...kinds[i] })).filter(c => c.n && c.s), tooMany: body.length + 1 > MAX_ROWS };
}

// How a cell looks in the preview. Dates are spelled out, so day and month can't be confused.
export function show(c) {
  if (!filled(c)) return { text: '' };
  if (isDate(c)) { const d = SSF.parse_date_code(c.v), two = n => String(n).padStart(2, '0'); return { text: [d.y > 1900 || d.d ? `${d.d} ${'Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec'.split(' ')[d.m - 1]} ${d.y}` : '', c.v % 1 ? `${two(d.H)}:${two(d.M)}` : ''].filter(Boolean).join(' '), num: true }; }
  return { text: c.t === 'e' ? c.w ?? '#ERROR' : c.t === 'b' ? (c.v ? 'TRUE' : 'FALSE') : String(c.t === 'n' ? c.w ?? c.v : c.v), num: c.t === 'n' };
}

export function save({ names, body }) {
  const data = [names.map(v => ({ t: 's', v })), ...body], sheet = { '!data': data, '!ref': utils.encode_range({ s: { r: 0, c: 0 }, e: { r: data.length - 1, c: names.length - 1 } }) };
  sheet['!cols'] = names.map((n, i) => ({ wch: Math.min(42, Math.max(10, n.length + 4, ...data.slice(1, 200).map(r => show(r[i]).text.length + 2))) }));
  sheet['!autofilter'] = { ref: sheet['!ref'] };
  const book = utils.book_new(); utils.book_append_sheet(book, sheet, 'Combined');
  return new Uint8Array(write(book, { type: 'array', bookType: 'xlsx', compression: true }));
}
