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
