import * as XLSX from 'xlsx';
const clean = (v) => String(v == null ? '' : v).replace(/\s+/g, ' ').trim();
const norm = (t) => clean(t).replace(/[\u064B-\u065F\u0670\u0640]/g, '').replace(/[أإآ]/g, 'ا').replace(/ى/g, 'ي').replace(/ة/g, 'ه');
const p2 = (n) => String(n).padStart(2, '0');
export const iso = (d) => d.getFullYear() + '-' + p2(d.getMonth() + 1) + '-' + p2(d.getDate());
export const addDays = (s, n) => { const [y, m, d] = s.split('-').map(Number); const t = new Date(y, m - 1, d + n); return iso(t); };
function toISO(v) {
  if (v instanceof Date && !isNaN(v)) return iso(new Date(v.getTime() + 12 * 3600e3));
  const t = clean(v).replace(/[٠-٩]/g, (c) => c.charCodeAt(0) - 1632); let m = t.match(/^(\d{4})[-\/.](\d{1,2})[-\/.](\d{1,2})$/); if (m) return m[1] + '-' + p2(m[2]) + '-' + p2(m[3]);
  m = t.match(/^(\d{1,2})[-\/.](\d{1,2})[-\/.](\d{4})$/); if (m) return m[3] + '-' + p2(m[2]) + '-' + p2(m[1]); return null;
}
const weekOf = (v) => { const t = norm(v).replace(/[٠-٩]/g, (c) => c.charCodeAt(0) - 1632); const m = t.match(/^(?:الاسبوع\s*)?(\d{1,2})$/); return m && +m[1] >= 1 && +m[1] <= 40 ? +m[1] : null; };
export function parsePlanRows(rows) {
  const hdr = rows.findIndex((r) => r.some((c) => /(درس|عنوان|موضوع|وحده)/.test(norm(c))));
  let ti = -1, di = -1, wi = -1, ki = -1, start = 0;
  if (hdr >= 0) { start = hdr + 1; rows[hdr].forEach((c, j) => { const n = norm(c); if (ti < 0 && /(درس|عنوان|موضوع)/.test(n)) ti = j; else if (di < 0 && /(تاريخ|date)/.test(n)) di = j; else if (wi < 0 && /(اسبوع|week)/.test(n)) wi = j; else if (ki < 0 && /(ادا|تقويم|تقييم)/.test(n)) ki = j; }); if (ti < 0) ti = rows[hdr].findIndex((c) => /وحده/.test(norm(c))); }
  if (ti < 0) { const len = []; rows.forEach((r) => r.forEach((c, j) => { const t = clean(c); if (t.length > 3 && !toISO(c) && isNaN(+t)) len[j] = (len[j] || 0) + t.length; })); let best = 0; len.forEach((l, j) => { if (l > best) { best = l; ti = j; } }); }
  if (ti < 0) return [];
  const out = []; rows.slice(start).forEach((r) => { const title = clean(r[ti]); if (!title || title.length < 2 || /^\d+$/.test(title)) return;
    out.push({ title, week: wi >= 0 ? weekOf(r[wi]) : null, date: di >= 0 ? toISO(r[di]) : null, tool: ki >= 0 ? clean(r[ki]) || null : null }); });
  return out;
}
export function parsePlanXlsx(buf) {
  const wb = XLSX.read(buf, { type: 'array', cellDates: true });
  for (const sn of wb.SheetNames) { const rows = XLSX.utils.sheet_to_json(wb.Sheets[sn], { header: 1, defval: '' }); const r = parsePlanRows(rows); if (r.length) return r; }
  return [];
}
// PDF: text items -> table rows -> lessons (best effort; the preview sheet lets the teacher fix it)
const AR = /[\u0600-\u06FF]/;
const fixStr = (t) => String(t).normalize('NFKC').replace(/[\u200e\u200f\u202a-\u202e\u2066-\u2069]/g, '');
// some PDFs store Arabic in visual (reversed) order: detect by "ال" at word starts vs "لا" at word ends
const looksReversed = (strs) => { let st = 0, en = 0; strs.forEach((t) => t.split(/\s+/).forEach((w) => { if (w.length > 2 && AR.test(w)) { if (w.startsWith('ال')) st++; if (w.endsWith('لا')) en++; } })); return en > st && en >= 2; };
export function rowsFromItems(items) {
  const its = items.map((i) => ({ s: fixStr(i.s), x: i.x, y: i.y, w: i.w || 0, h: i.h || 0 })).filter((i) => i.s !== '');
  const rows = []; its.sort((a, b) => b.y - a.y).forEach((i) => { const r = rows.find((q) => Math.abs(q.y - i.y) <= 3); if (r) r.it.push(i); else rows.push({ y: i.y, it: [i] }); });
  const out = rows.sort((a, b) => b.y - a.y).map((r) => {
    const txt = r.it.filter((i) => clean(i.s)); if (!txt.length) return [];
    const rtl = txt.filter((i) => AR.test(i.s)).length * 2 >= txt.length; const rowH = Math.max(8, ...txt.map((i) => i.h)); const sp = r.it.filter((i) => !clean(i.s) && i.w > 0);
    const spW = sp.length ? sp.reduce((a, i) => a + i.w, 0) / sp.length : 0; const cut = spW ? spW * 1.6 : rowH * 0.8;
    const it = r.it.sort((a, b) => (rtl ? b.x - a.x : a.x - b.x)); const cells = []; let last = null;
    it.forEach((i) => {
      if (!clean(i.s)) { if (last && !/ $/.test(last.s)) last.s += ' '; return; }
      const gap = last ? (rtl ? last.edge - (i.x + i.w) : i.x - last.edge) : 0;
      if (last && gap > cut) { last = null; }
      if (!last) { last = { s: i.s, edge: rtl ? i.x : i.x + i.w }; cells.push(last); }
      else { if (!/ $/.test(last.s) && gap > rowH * 0.25 && !spW) last.s += ' '; last.s += i.s; last.edge = rtl ? i.x : i.x + i.w; }
    });
    return cells.map((c) => clean(c.s));
  }).filter((r) => r.length);
  const all = out.flat(); if (looksReversed(all)) return out.map((r) => r.map((c) => [...c].reverse().join('')));
  return out;
}
export async function parsePlanPdf(file, onProgress) {
  const base = 'https://cdn.jsdelivr.net/npm/pdfjs-dist@4.10.38/build/';
  const pdfjs = await import(/* @vite-ignore */ base + 'pdf.min.mjs'); pdfjs.GlobalWorkerOptions.workerSrc = base + 'pdf.worker.min.mjs';
  const doc = await pdfjs.getDocument({ data: new Uint8Array(await file.arrayBuffer()) }).promise; let rows = [];
  for (let p = 1; p <= doc.numPages; p++) { onProgress && onProgress(p / doc.numPages); const tc = await (await doc.getPage(p)).getTextContent();
    rows = rows.concat(rowsFromItems(tc.items.map((it) => ({ s: it.str, x: it.transform[4], y: it.transform[5], w: it.width, h: it.height || Math.abs(it.transform[3]) })))); }
  const out = parsePlanRows(rows); const num = /^(\d{1,2}|[٠-٩]{1,2})[\s.\-)]+(.{3,})$/;
  return out.map((l) => { const m = l.title.match(num); return m ? { ...l, title: clean(m[2]) } : l; });
}
export const dueOf = (l, termStart) => l.date || (l.week && termStart ? addDays(termStart, (l.week - 1) * 7) : null);
export function planStats(plan, today) {
  const ls = (plan && plan.lessons) || []; const ts = plan && plan.termStart;
  const late = ls.filter((l) => !l.done && dueOf(l, ts) && dueOf(l, ts) < today); const toolLate = ls.filter((l) => l.tool && !l.toolDone && l.done);
  const next = ls.find((l) => !l.done); return { total: ls.length, done: ls.filter((l) => l.done).length, late, toolLate, next };
}
