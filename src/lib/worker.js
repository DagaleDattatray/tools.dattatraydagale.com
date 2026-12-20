// Does the heavy work away from the page, so the page never freezes. Files are read here and go nowhere else.
import { combine, load, save } from './combine.js';
const files = new Map(); let result, loaded = 0;
const brief = ({ body, ...rest }) => ({ ...rest, total: body.length });
onmessage = async ({ data: { id, job, ...d } }) => {
  try {
    if (job === 'add') {
      const f = load(d.name, new Uint8Array(await d.file.arrayBuffer())), key = ++loaded; files.set(key, f);
      postMessage({ id, ok: { key, name: f.name, sheets: f.sheets.map(({ rows, ...s }) => ({ ...s, lines: rows.length })) } });
    } else if (job === 'drop') { files.delete(d.key); postMessage({ id, ok: true }); }
    else if (job === 'combine') { result = combine(d.parts.map(p => ({ file: files.get(p.key).name, sheet: files.get(p.key).sheets[p.sheet], head: p.head })), d.options); postMessage({ id, ok: brief(result) }); }
    else if (job === 'save') { const bytes = save(result); postMessage({ id, ok: bytes }, [bytes.buffer]); }
  } catch (e) { postMessage({ id, no: e.message }); }
};
