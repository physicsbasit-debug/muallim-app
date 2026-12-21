import * as XLSX from 'xlsx';
const clean = (v) => String(v == null ? '' : v).replace(/\s+/g, ' ').trim();
const AI = '٠١٢٣٤٥٦٧٨٩';
export const normAr = (t) => String(t == null ? '' : t).replace(/[٠-٩]/g, (d) => AI.indexOf(d)).replace(/[أإآٱ]/g, 'ا').replace(/ة/g, 'ه').replace(/ى/g, 'ي').replace(/[\u064B-\u0652\u0640]/g, '').trim();
const BIDI = /[\u200e\u200f\u202a-\u202e\u2066-\u2069]/g;
const rev = (t) => Array.from(t).reverse().join('');
const lev = (a, b) => { const d = Array.from({ length: a.length + 1 }, (_, i) => [i]); for (let j = 1; j <= b.length; j++) d[0][j] = j; for (let i = 1; i <= a.length; i++) for (let j = 1; j <= b.length; j++) d[i][j] = Math.min(d[i - 1][j] + 1, d[i][j - 1] + 1, d[i - 1][j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1)); return d[a.length][b.length]; };
const arOnly = (t) => normAr(String(t == null ? '' : t).replace(BIDI, '')).replace(/[^\u0600-\u06FF]/g, '').replace(/^ال/, '');
// OCR may return Arabic words letter-reversed, so every Arabic test tries both directions
const both = (t) => { const n = arOnly(t); return n ? [n, rev(n)].map((x) => x.replace(/^ال/, '')) : []; };
const DAYW = ['احد', 'اثنين', 'ثلاثاء', 'اربعاء', 'خميس'];
export function dayOf(text) {
  for (const n of both(text)) {
    if (n.length < 2 || n.length > 9) continue;
    if (/خمي/.test(n)) return 4; if (/(ثلاثا|لاثاء)/.test(n)) return 2; if (/(ربع|اربع)/.test(n)) return 3; if (/(ثنين|اثن)/.test(n)) return 1; if (/^(احد|حد)$/.test(n)) return 0;
    const i = DAYW.findIndex((w, k) => k > 0 && n.length >= 4 && lev(n, w) <= 1); if (i > 0) return i;
  }
  return -1;
}
const STEMS = ['اول', 'ثاني', 'ثالث', 'رابع', 'خامس', 'سادس', 'سابع', 'ثامن'];
export function periodOf(text) {
  const raw = String(text == null ? '' : text).replace(BIDI, ''); if (/[\/\\]/.test(raw)) return null;
  const n0 = normAr(raw).replace(/[^\u0600-\u06FFa-z0-9 ]/gi, ' ').replace(/\s+/g, ' ').trim(); if (!n0 || n0.length > 14) return null;
  const m = n0.match(/^(?:الحصه |حصه )?([1-8])$/); if (m) return +m[1];
  for (const a0 of both(raw)) { const a = a0.replace(/^(?:ال)?حصه\s*/, '').replace(/^ال(?=[اثرسخ])/, ''); const i = STEMS.findIndex((s) => a === s || a === s + 'ه' || a === s + 'ي' || a === s + 'ة' || (a.length >= 3 && a.length <= s.length + 2 && lev(a.replace(/[هةيى]$/, ''), s) <= (s.length >= 5 ? 1 : 0))); if (i >= 0) return i + 1; }
  return null;
}
export function classToken(text) { const m = normAr(text).match(/(\d{1,2})\s*[\/\-_.\\|]\s*(\d{1,2})/); return m ? +m[1] + '/' + +m[2] : null; }
const GR = [[/ثامن/, 8], [/تاسع/, 9], [/عاشر/, 10], [/حادي\s*عشر/, 11], [/ثاني\s*عشر/, 12], [/سابع/, 7], [/سادس/, 6]];
// "9-4" / "9/4" / "التاسع أساسي/4" / "9 أ" -> "9/4" (grade/section) when both can be found
export function classKey(text) {
  const t = normAr(text); const tok = classToken(text); if (tok) return tok;
  let g = null; for (const [re, n] of GR) if (re.test(t)) { g = n; break; }
  const nums = (t.match(/\d{1,2}/g) || []).map(Number);
  if (g == null && nums.length >= 2) return nums[0] + '/' + nums[nums.length - 1];
  if (g != null && nums.length) return g + '/' + nums[nums.length - 1];
  return null;
}
export function matchClass(text, classes) {
  const k = classKey(text); const flat = normAr(text).replace(/\s+/g, '');
  return classes.find((c) => { const kc = classKey(c.name); return (k && kc && k === kc) || normAr(c.name).replace(/\s+/g, '') === flat; }) || null;
}
// ---- Excel: grid with days as columns (periods in rows) or days as rows (periods in columns)
export function parseTimetableXlsx(buf) {
  const wb = XLSX.read(buf, { type: 'array' });
  for (const sn of wb.SheetNames) {
    const rows = XLSX.utils.sheet_to_json(wb.Sheets[sn], { header: 1, defval: '' }); if (!rows.length) continue;
    const cells = [];
    const hi = rows.findIndex((r) => r.filter((c) => dayOf(c) >= 0).length >= 3);
    if (hi >= 0) { // days across the top
      const dc = {}; rows[hi].forEach((c, j) => { const d = dayOf(c); if (d >= 0 && dc[j] == null) dc[j] = d; });
      rows.slice(hi + 1).forEach((r) => {
        let p = null; r.forEach((c, j) => { if (p == null && dc[j] == null) p = periodOf(c); }); if (p == null) return;
        Object.keys(dc).forEach((j) => { const t = clean(r[j]); if (t) cells.push({ d: dc[j], p, text: t }); });
      });
    } else { // days down the side
      const ci = (() => { for (let j = 0; j < 30; j++) if (rows.filter((r) => dayOf(r[j]) >= 0).length >= 3) return j; return -1; })();
      if (ci >= 0) {
        const hr = rows.find((r) => r.filter((c, j) => j !== ci && periodOf(c) != null).length >= 3);
        if (hr) { const pc = {}; hr.forEach((c, j) => { const p = periodOf(c); if (j !== ci && p != null && pc[j] == null) pc[j] = p; });
          rows.forEach((r) => { const d = dayOf(r[ci]); if (d < 0) return; Object.keys(pc).forEach((j) => { const t = clean(r[j]); if (t) cells.push({ d, p: pc[j], text: t }); }); }); }
      }
    }
    if (cells.length) return { cells, note: '' };
  }
  return null;
}
// ---- Image: OCR words -> grid
const avg = (a) => a.reduce((x, y) => x + y, 0) / a.length;
const std = (a) => { const m = avg(a); return Math.sqrt(avg(a.map((x) => (x - m) ** 2))); };
const median = (a) => { const s = a.slice().sort((x, y) => x - y); return s[Math.floor(s.length / 2)]; };
export function gridFromWords(words, classes) {
  const W = words.filter((w) => clean(w.t)).map((w) => ({ ...w, cx: (w.x0 + w.x1) / 2, cy: (w.y0 + w.y1) / 2 }));
  const byDay = {}; W.forEach((w) => { const d = dayOf(w.t); if (d >= 0) (byDay[d] = byDay[d] || []).push(w); });
  const dk = Object.keys(byDay).map(Number); if (dk.length < 2) return null;
  let obs = dk.map((d) => ({ d, cx: avg(byDay[d].map((w) => w.cx)), cy: avg(byDay[d].map((w) => w.cy)) }));
  // real day labels sit on one line (same row or same column); drop look-alike words elsewhere (e.g. «الثالثة» read as «الثلاثاء»)
  const hh = median(W.map((w) => w.y1 - w.y0)) * 1.3 + 4; let best = [];
  ['cx', 'cy'].forEach((k) => obs.forEach((o) => { const g = obs.filter((x) => Math.abs(x[k] - o[k]) <= hh); if (g.length > best.length) best = g; }));
  obs = best; if (obs.length < 2) return null;
  const fit = (k) => { const md = avg(obs.map((o) => o.d)), mv = avg(obs.map((o) => o[k])); const den = obs.reduce((a, o) => a + (o.d - md) ** 2, 0); const b = obs.reduce((a, o) => a + (o.d - md) * (o[k] - mv), 0) / den; return { b, a: mv - b * md }; };
  const fx = fit('cx'), fy = fit('cy'); const cols = Math.abs(fx.b) > Math.abs(fy.b); const mj = cols ? 'cx' : 'cy', mn = cols ? 'cy' : 'cx'; const f = cols ? fx : fy;
  const meanMn = avg(obs.map((o) => o[mn])); const pts = [0, 1, 2, 3, 4].map((d) => ({ d, [mj]: f.a + f.b * d, [mn]: meanMn })); // missed day labels are placed by the even spacing
  const sp = Math.abs(f.b); const ds = pts.map((p) => p[mj]).sort((a, b) => a - b);
  const isDay = new Set(W.filter((w) => dayOf(w.t) >= 0)); const lo = ds[0] - sp / 2, hi = ds[ds.length - 1] + sp / 2;
  const toks = W.filter((w) => !isDay.has(w) && (classToken(w.t) || matchClass(w.t, classes)));
  const labs = W.filter((w) => !isDay.has(w) && !toks.includes(w) && (w[mj] < lo || w[mj] > hi) && periodOf(w.t) != null).map((w) => ({ p: periodOf(w.t), pos: w[mn] }));
  const seen = new Set(); const labels = labs.filter((l) => (seen.has(l.p) ? false : seen.add(l.p)));
  let note = ''; let periodOfTok;
  if (labels.length >= 3) { const lp = labels.map((l) => l.pos).sort((a, b) => a - b); const tol = median(lp.slice(1).map((v, i) => v - lp[i])) * 0.6; periodOfTok = (w) => { const b = labels.reduce((m, l) => (Math.abs(l.pos - w[mn]) < Math.abs(m.pos - w[mn]) ? l : m)); return Math.abs(b.pos - w[mn]) <= tol ? b.p : null; }; }
  else { const hdr = avg(pts.map((p) => p[mn])); const ds2 = toks.map((w) => Math.abs(w[mn] - hdr)).sort((x, y) => x - y); const cl = []; ds2.forEach((v) => { const g = cl[cl.length - 1]; if (g && v - g[g.length - 1] <= ds2[0] * 0.35) g.push(v); else cl.push([v]); }); const cs = cl.map(avg);
    const gaps = cs.slice(1).map((v, i) => v - cs[i]); const rh = gaps.length ? Math.min(...gaps) : cs[0]; const unit = Math.min(rh, cs[0] * 1.4 + 1);
    periodOfTok = (w) => Math.max(1, Math.round(Math.abs(w[mn] - hdr) / unit)); note = 'لم أتعرّف على أرقام الحصص في الصورة فقدّرتها من موضع كل خانة. راجع أرقام الحصص قبل التطبيق.'; }
  const cells = []; toks.forEach((w) => { const near = pts.reduce((m, p) => (Math.abs(p[mj] - w[mj]) < Math.abs(m[mj] - w[mj]) ? p : m)); if (Math.abs(near[mj] - w[mj]) > sp * 0.6) return; const p = periodOfTok(w); if (!p || p > 8) return; cells.push({ d: near.d, p, text: classToken(w.t) || clean(w.t) }); });
  return cells.length ? { cells, note } : null;
}
// ---- Image: run OCR in the browser (Tesseract.js from a CDN, Arabic + English)
// scale up, grey, and erase the table's ruling lines so the OCR sees loose words instead of a grid
async function prep(file) {
  const bmp = await createImageBitmap(file); const mx = Math.max(bmp.width, bmp.height); const sc = mx >= 1000 ? 1 : Math.min(2.5, 1400 / mx); const c = document.createElement('canvas'); c.width = Math.round(bmp.width * sc); c.height = Math.round(bmp.height * sc);
  const g = c.getContext('2d', { willReadFrequently: true }); g.fillStyle = '#fff'; g.fillRect(0, 0, c.width, c.height); g.drawImage(bmp, 0, 0, c.width, c.height);
  const im = g.getImageData(0, 0, c.width, c.height), d = im.data, w = c.width, h = c.height; const dark = new Uint8Array(w * h);
  for (let i = 0; i < w * h; i++) dark[i] = 0.299 * d[i * 4] + 0.587 * d[i * 4 + 1] + 0.114 * d[i * 4 + 2] < 140 ? 1 : 0;
  const mark = new Uint8Array(w * h); const minH = Math.max(60, Math.round(w * 0.04)), minV = Math.max(60, Math.round(h * 0.04));
  for (let y = 0; y < h; y++) { let x = 0; while (x < w) { if (dark[y * w + x]) { let k = x; while (k < w && dark[y * w + k]) k++; if (k - x >= minH) for (let q = x; q < k; q++) mark[y * w + q] = 1; x = k; } else x++; } }
  for (let x = 0; x < w; x++) { let y = 0; while (y < h) { if (dark[y * w + x]) { let k = y; while (k < h && dark[k * w + x]) k++; if (k - y >= minV) for (let q = y; q < k; q++) mark[q * w + x] = 1; y = k; } else y++; } }
  const out = new Uint8Array(w * h); for (let y = 0; y < h; y++) for (let x = 0; x < w; x++) { if (!mark[y * w + x]) continue; for (let dy = -2; dy <= 2; dy++) for (let dx = -2; dx <= 2; dx++) { const yy = y + dy, xx = x + dx; if (yy >= 0 && yy < h && xx >= 0 && xx < w) out[yy * w + xx] = 1; } }
  for (let i = 0; i < w * h; i++) { const v = out[i] ? 255 : (dark[i] ? 0 : 255); d[i * 4] = d[i * 4 + 1] = d[i * 4 + 2] = v; d[i * 4 + 3] = 255; }
  g.putImageData(im, 0, 0); return c;
}
export async function ocrWords(file, onProgress) {
  const T = await import(/* @vite-ignore */ 'https://cdn.jsdelivr.net/npm/tesseract.js@5/dist/tesseract.esm.min.js'); const Tess = T.default || T;
  const worker = await Tess.createWorker(['ara', 'eng'], 1, { logger: (m) => onProgress && m.progress != null && onProgress(m) });
  try { await worker.setParameters({ tessedit_pageseg_mode: '11' }); const { data } = await worker.recognize(await prep(file), {}, { blocks: true }); const ws = data.words || (data.blocks || []).flatMap((b) => b.paragraphs.flatMap((p) => p.lines.flatMap((l) => l.words)));
    return ws.map((w) => ({ t: w.text, x0: w.bbox.x0, y0: w.bbox.y0, x1: w.bbox.x1, y1: w.bbox.y1 })); } finally { await worker.terminate(); }
}
