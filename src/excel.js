import * as XLSX from 'xlsx';
const clean = (v) => String(v == null ? '' : v).replace(/\s+/g, ' ').trim();
const AR = /[\u0600-\u06FF]/;
// keep only the Arabic words of a cell (drops English transliterations and numbers)
const arName = (v) => clean(v).split(' ').filter((w) => AR.test(w)).join(' ');
const isName = (s) => !!s && s.length >= 2;
export function parseWorkbook(buf, fallbackClass) {
  const wb = XLSX.read(buf, { type: 'array' });
  const map = new Map();
  const add = (cls, name) => { const c = clean(cls) || fallbackClass; if (!map.has(c)) map.set(c, []); const arr = map.get(c); if (arr.indexOf(name) < 0) arr.push(name); };
  for (const sn of wb.SheetNames) {
    const rows = XLSX.utils.sheet_to_json(wb.Sheets[sn], { header: 1, defval: '' });
    if (!rows.length) continue;
    const hi = rows.findIndex((r) => r.some((c) => /اسم|name/i.test(clean(c))));
    const start = hi >= 0 ? hi + 1 : 0;
    const arCount = (col) => rows.slice(start).reduce((a, r) => a + (isName(arName(r[col])) ? 1 : 0), 0);
    let nameCol = -1, clsCol = -1;
    if (hi >= 0) {
      const cands = [];
      rows[hi].forEach((c, i) => { const t = clean(c); if (/اسم|name/i.test(t)) cands.push(i); if (clsCol < 0 && /شعب|صف|class/i.test(t)) clsCol = i; });
      // prefer the candidate column that actually holds the most Arabic names
      nameCol = cands.reduce((b, i) => (b < 0 || arCount(i) > arCount(b) ? i : b), -1);
      if (nameCol >= 0 && arCount(nameCol) === 0) nameCol = -1;
    }
    if (nameCol < 0) { // no usable header: the column with the most Arabic text cells
      const counts = []; rows.slice(start).forEach((r) => r.forEach((c, i) => { if (isName(arName(c))) counts[i] = (counts[i] || 0) + 1; }));
      nameCol = counts.reduce((b, v, i) => (v > (counts[b] || 0) ? i : b), 0);
    }
    for (let i = start; i < rows.length; i++) { const n = arName(rows[i][nameCol]); if (isName(n)) add(clsCol >= 0 ? rows[i][clsCol] : '', n); }
  }
  return [...map.entries()].map(([name, students]) => ({ name, students }));
}
export function templateBlob() {
  const ws = XLSX.utils.aoa_to_sheet([['الاسم', 'الشعبة'], ['اكتب اسم الطالب هنا', '9/1']]);
  ws['!cols'] = [{ wch: 30 }, { wch: 10 }];
  const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, 'الطلاب');
  return new Blob([XLSX.write(wb, { type: 'array', bookType: 'xlsx' })], { type: 'application/octet-stream' });
}

export function xlsxBlob(sheetName, aoa, widths) {
  const ws = XLSX.utils.aoa_to_sheet(aoa); if (widths) ws['!cols'] = widths.map((w) => ({ wch: w }));
  const wb = XLSX.utils.book_new(); wb.Workbook = { Views: [{ RTL: true }] }; XLSX.utils.book_append_sheet(wb, ws, sheetName.replace(/[\\/?*\[\]:]/g, '-').slice(0, 30));
  return new Blob([XLSX.write(wb, { type: 'array', bookType: 'xlsx' })], { type: 'application/octet-stream' });
}

const num = (v) => { if (typeof v === 'number') return v; const t = clean(v).replace(/[٠-٩]/g, (d) => '٠١٢٣٤٥٦٧٨٩'.indexOf(d)).replace('٫', '.'); return /^\d+(\.\d+)?$/.test(t) ? parseFloat(t) : null; };
const SKIP = /^(م|#|no\.?|الرقم|رقم|التسلسل|المجموع|المجموع الكلي|الإجمالي|المتوسط|النسبة|الشعبة|الصف|التقدير|المستوى|ملاحظات)/i;
const MAXROW = /^(الدرجة\s*العظمى|النهاية\s*العظمى|الدرجة\s*الكلية|الدرجة\s*الكبرى|العظمى|الدرجة|من)$/;
// Reads a grade record: one name column + one numeric column per assessment (title in header, max in "(20)", "/20", "من 20" or in a "الدرجة العظمى" row).
export function parseGrades(buf) {
  const wb = XLSX.read(buf, { type: 'array' });
  for (const sn of wb.SheetNames) {
    const rows = XLSX.utils.sheet_to_json(wb.Sheets[sn], { header: 1, defval: '' });
    const hi = rows.findIndex((r) => r.some((c) => /اسم|name/i.test(clean(c)))); if (hi < 0) continue;
    const head = rows[hi]; const body = rows.slice(hi + 1);
    const cands = []; head.forEach((c, i) => { if (/اسم|name/i.test(clean(c))) cands.push(i); });
    const arCount = (col) => body.reduce((a, r) => a + (isName(arName(r[col])) ? 1 : 0), 0);
    const nameCol = cands.reduce((b, i) => (b < 0 || arCount(i) > arCount(b) ? i : b), -1); if (nameCol < 0 || arCount(nameCol) === 0) continue;
    const maxRow = body.find((r) => MAXROW.test(clean(r[nameCol])));
    const students = body.filter((r) => r !== maxRow && !MAXROW.test(clean(r[nameCol]))).map((r) => ({ r, name: arName(r[nameCol]) })).filter((x) => isName(x.name));
    const cols = [];
    head.forEach((c, j) => {
      const h = clean(c); if (j === nameCol || !h || SKIP.test(h)) return;
      const vals = students.map((x) => num(x.r[j])); if (!vals.some((v) => v != null)) return;
      let max = null, title = h; const m = h.match(/(?:\(|\[|\/|من\s*)\s*(\d+(?:\.\d+)?)\s*\)?\]?/);
      if (m) { max = parseFloat(m[1]); title = clean(h.replace(m[0], ' ').replace(/[()[\]\/]/g, ' ')) || h; }
      if (max == null && maxRow) max = num(maxRow[j]);
      cols.push({ title, max, top: Math.max(...vals.filter((v) => v != null)), vals });
    });
    if (cols.length) return { names: students.map((x) => x.name), cols };
  }
  return null;
}
export function gradesTemplate(names) {
  const tools = [['اختبار قصير 1', 20], ['اختبار قصير 2', 20], ['نشاط 1', 10], ['نشاط 2', 10], ['مهمة أدائية', 10], ['مشروع', 20], ['مشاركة صفية', 10]];
  const aoa = [['الاسم', ...tools.map((t) => t[0])], ['الدرجة العظمى', ...tools.map((t) => t[1])], ...names.map((n) => [n, ...tools.map(() => '')])];
  return xlsxBlob('الدرجات', aoa, [30, ...tools.map(() => 14)]);
}
