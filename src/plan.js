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
// Some ministry PDFs store lam ligatures reversed (احلركة = الحركة): repair them when the whole document shows it
const LIG_BAD = /ا[حخجم]ل|ا[جحخ]مل|األ|اإل|اآل|اال|[^\s]الت(?=\s|$)/g, LIG_OK = /ال[حخجم]/g;
export const needsLigRepair = (txt) => { const bad = (txt.match(LIG_BAD) || []).length, ok = (txt.match(LIG_OK) || []).length; return bad >= 3 && bad > ok * 2; };
const FIXW = { حتت: 'تحت', متثيل: 'تمثيل', املالهي: 'الملاهي', المالهي: 'الملاهي', منوذج: 'نموذج', يف: 'في' };
export const repairLig = (t) => t.replace(/(^|[\s(\-\/وفب])ا([جحخ])مل/g, '$1الم$2').replace(/(^|[\s(\-\/وفب])ا([حخجم])ل/g, '$1ال$2').replace(/اإل/g, 'الإ').replace(/اآل/g, 'الآ').replace(/األ/g, 'الأ').replace(/اال/g, 'الا')
  .replace(/(\S)الت(?=\s|$|[)،.؟])/g, '$1لات').split(/(\s+)/).map((w) => FIXW[w] || w).join('');
const digits = (t) => String(t).replace(/[٠-٩]/g, (c) => c.charCodeAt(0) - 1632);
// The date cell is mixed-direction ("2026/9/10-6" = 6–10 Sep ; "2026/10/1-9/27" = 27 Sep – 1 Oct) and the glyph order of
// separators is unreliable, so read the digits only: Y + end(M,D) + [start M] + start D, where start..end is one school week.
export function weekEnd(t) {
  const S = digits(t).replace(/\D/g, ''); const Y = +S.slice(0, 4); if (!(Y >= 2020 && Y <= 2040)) return null; const R = S.slice(4); let best = null;
  const ok = (m, d) => m >= 1 && m <= 12 && d >= 1 && d <= 31; const T = (y, m, d) => Date.UTC(y, m - 1, d) / 864e5;
  for (let ml = 1; ml <= 2; ml++) for (let dl = 1; dl <= 2; dl++) { const M = +R.slice(0, ml), D = +R.slice(ml, ml + dl), r = R.slice(ml + dl); if (!ok(M, D) || R[ml] === '0' || !r || r[0] === '0') continue;
    const tries = []; if (r.length <= 2) tries.push([M, +r]); for (let m2l = 1; m2l <= 2; m2l++) { const d2 = r.slice(m2l); if (d2 && d2.length <= 2 && d2[0] !== '0') tries.push([+r.slice(0, m2l), +d2]); }
    tries.forEach(([M2, D2]) => { if (!ok(M2, D2)) return; const Y2 = M2 > M ? Y - 1 : Y; const diff = T(Y, M, D) - T(Y2, M2, D2); if (diff < 0 || diff > 6) return; const sc = diff === 4 ? 0 : 1 + Math.abs(diff - 4); if (!best || sc < best.sc) best = { sc, v: Y + '-' + p2(M) + '-' + p2(D) }; }); }
  return best ? best.v : null;
}
// Ministry "النشرة التوجيهية" table: weeks as rows, lessons as bullet lines vertically centred on each week's row
export function bulletinPage(items0) {
  const its = items0.map((i) => ({ s: clean(fixStr(i.s)), x: i.x, y: i.y, w: i.w || 0, h: i.h || 0 })).filter((i) => i.s);
  const hd = (re) => its.find((i) => re.test(norm(i.s))); const hL = hd(/^الدروس$/), hU = hd(/^الوحدات$/), hD = hd(/^التاريخ$/), hW = hd(/^الاسبوع$/); if (!hL || !hU || !hD || !hW) return null;
  const dcx = hD.x + hD.w / 2, ucx = hU.x + hU.w / 2; const grp = (arr) => { const rows = []; arr.slice().sort((a, b) => b.y - a.y).forEach((i) => { const r = rows.find((q) => Math.abs(q.y - i.y) <= 3); if (r) r.it.push(i); else rows.push({ y: i.y, it: [i] }); }); return rows; };
  const dateIts = its.filter((i) => /^[\d٠-٩\/\-\s]+$/.test(i.s) && i.x >= dcx - 60 && i.x + i.w <= dcx + 60 && i.y < hD.y - 8);
  const weeks = grp(dateIts).map((r) => ({ y: r.y, end: weekEnd(r.it.sort((a, b) => a.x - b.x).map((i) => i.s).join('')) })).filter((w) => w.end);
  if (!weeks.length) return null; const firstY = weeks[0].y;
  const hdr = its.filter((i) => !/^[\d٠-٩\/\-\s+]+$/.test(i.s) && i.x + i.w < hL.x - 20 && i.y > hL.y - 70 && i.y < hL.y + 50); const per = hdr.reduce((m, i) => Math.max(m, i.x + i.w), 0); const hBot = hdr.reduce((m, i) => Math.min(m, i.y), hL.y);
  const body = its.filter((i) => i.y < hBot - 4 && i.x >= per - 2 && i.x + i.w <= ucx - 12 && !/^[\d٠-٩\/\-\s]+$/.test(i.s));
  const lines = grp(body).map((r) => ({ y: r.y, text: clean((rowsFromItems(r.it)[0] || []).join(' ')), h: Math.max(...r.it.map((i) => i.h || 0)) })).filter((l) => l.text);
  if (!lines.length) return { lessons: [], weeks: weeks.length };
  // lines of one table cell sit at a fixed pitch; a bigger jump means the next week's cell
  const hs = lines.map((l) => l.h).sort((a, b) => a - b), h = hs[Math.floor(hs.length / 2)] || 12;
  // paragraphs = a bullet line + its wrapped lines; weeks own consecutive paragraphs, centred (roughly) on the week's row
  const paras = []; lines.forEach((l) => { if (/^[-–−]/.test(l.text)) paras.push({ t: clean(l.text.replace(/^[-–−]\s*/, '')), ys: [l.y] }); else if (paras.length) { const p = paras[paras.length - 1]; p.t = clean(p.t + ' ' + l.text); p.ys.push(l.y); } });
  const W = weeks.length, P = paras.length, EMP = 40, pitch = h * 1.5;
  const cen = (k, l) => { let t = 0, n = 0; for (let i = k; i < l; i++) paras[i].ys.forEach((y) => { t += y; n++; }); return n ? t / n : 0; };
  const gapPen = (k, l) => { let t = 0; for (let i = k; i + 1 < l; i++) t += Math.max(0, paras[i].ys[paras[i].ys.length - 1] - paras[i + 1].ys[0] - pitch); return t; };
  const f = Array.from({ length: W + 1 }, () => Array(P + 1).fill(Infinity)), back = Array.from({ length: W + 1 }, () => Array(P + 1).fill(0)); f[0][0] = 0;
  for (let w = 1; w <= W; w++) for (let l = 0; l <= P; l++) for (let k = 0; k <= l; k++) { if (f[w - 1][k] === Infinity) continue; const c = k === l ? EMP : Math.abs(cen(k, l) - weeks[w - 1].y) + gapPen(k, l); if (f[w - 1][k] + c < f[w][l]) { f[w][l] = f[w - 1][k] + c; back[w][l] = k; } }
  const spans = []; let e = P; for (let w = W; w >= 1; w--) { const k = back[w][e]; spans[w - 1] = [k, e]; e = k; }
  const out = []; weeks.forEach((wk, wi) => { const [k, l] = spans[wi]; for (let i = k; i < l; i++) { const t = paras[i].t; if (/^\(.*\)$/.test(t) || /عيد/.test(t)) continue; out.push({ title: t, date: wk.end, wi }); } });
  return { lessons: out, weeks: weeks.length };
}
export async function parsePlanPdf(file, onProgress) {
  const base = 'https://cdn.jsdelivr.net/npm/pdfjs-dist@4.10.38/build/';
  const pdfjs = await import(/* @vite-ignore */ base + 'pdf.min.mjs'); pdfjs.GlobalWorkerOptions.workerSrc = base + 'pdf.worker.min.mjs';
  const doc = await pdfjs.getDocument({ data: new Uint8Array(await file.arrayBuffer()) }).promise; const pages = [];
  for (let p = 1; p <= doc.numPages; p++) { onProgress && onProgress(p / doc.numPages); const tc = await (await doc.getPage(p)).getTextContent();
    pages.push(tc.items.map((it) => ({ s: it.str, x: it.transform[4], y: it.transform[5], w: it.width, h: it.height || Math.abs(it.transform[3]) }))); }
  return planFromPages(pages);
}
export function planFromPages(pages) {
  const fix = needsLigRepair(pages.flat().map((i) => fixStr(i.s)).join(' ')) ? repairLig : (t) => t; pages = pages.map((pg) => pg.map((i) => ({ ...i, s: fix(fixStr(i.s)) })));
  const subj = []; let prev = null; pages.forEach((pg) => { const t = norm(pg.map((i) => i.s).join(' ')); const m = /فيزياء/.test(t) ? 'phys' : /كيمياء|احياء|رياضيات|علوم الارض/.test(t) ? 'other' : prev; subj.push(m); prev = m; });
  if (subj.includes('phys')) pages = pages.filter((_, i) => subj[i] !== 'other'); // a combined bulletin: keep the physics pages only
  const bl = []; let wk = 0; pages.forEach((pg) => { const r = bulletinPage(pg); if (r) { r.lessons.forEach((l) => bl.push({ title: l.title, week: wk + l.wi + 1, date: l.date, tool: null })); wk += r.weeks; } });
  if (bl.length >= 3) { const m = new Map(); bl.forEach((l) => { const k = norm(l.title); const e = m.get(k); if (e) e.date = l.date; else m.set(k, { ...l }); }); return [...m.values()]; } // a lesson spread over several weeks is one lesson, due at the end of its last week
  const rows = pages.flatMap((pg) => rowsFromItems(pg)); const out = parsePlanRows(rows); const num = /^(\d{1,2}|[٠-٩]{1,2})[\s.\-)]+(.{3,})$/;
  return out.map((l) => { const m = l.title.match(num); return m ? { ...l, title: clean(m[2]) } : l; });
}
export const dueOf = (l, termStart) => l.date || (l.week && termStart ? addDays(termStart, (l.week - 1) * 7) : null);
export function planStats(plan, today) {
  const ls = (plan && plan.lessons) || []; const ts = plan && plan.termStart;
  const late = ls.filter((l) => !l.done && dueOf(l, ts) && dueOf(l, ts) < today); const toolLate = ls.filter((l) => l.tool && !l.toolDone && l.done);
  const next = ls.find((l) => !l.done); return { total: ls.length, done: ls.filter((l) => l.done).length, late, toolLate, next };
}
