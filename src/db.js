import Dexie from 'dexie';
export const db = new Dexie('muallim');
db.version(1).stores({
  classes: '++id,name',
  students: '++id,classId,name',
  sessions: '++id,[classId+date+period],classId,date',
  attendance: '++id,[sessionId+studentId],sessionId,studentId',
  evals: '++id,studentId,sessionId,date',
  settings: 'key'
});
db.version(2).stores({
  assignments: '++id,classId,date',
  submissions: '++id,[assignmentId+studentId],assignmentId,studentId',
  assessments: '++id,classId,date',
  scores: '++id,[assessmentId+studentId],assessmentId,studentId'
});
db.version(3).stores({ quick: '++id,sessionId,classId,date' });
db.version(4).stores({ follow: '++id,studentId,date' });
export const TABLES = ['classes', 'students', 'sessions', 'attendance', 'evals', 'settings', 'assignments', 'submissions', 'assessments', 'scores', 'quick', 'follow'];
export const DEF_PHASES = [{ n: 'تهيئة', m: 5 }, { n: 'شرح', m: 15 }, { n: 'نشاط', m: 15 }, { n: 'تقويم', m: 10 }];
export const DEF_TH = { en: 90, ma: 70, su: 50 };
export function classify(pcts, th) {
  if (!pcts.length) return null;
  const m = pcts.reduce((a, b) => a + b, 0) / pcts.length;
  const k = m >= th.en ? 'en' : m >= th.ma ? 'ma' : m >= th.su ? 'su' : 're';
  let tr = 'st';
  if (pcts.length >= 4) { const f = (pcts[0] + pcts[1]) / 2, l = (pcts[pcts.length - 1] + pcts[pcts.length - 2]) / 2; tr = l - f >= 5 ? 'up' : l - f <= -5 ? 'down' : 'st'; }
  return { mean: Math.round(m), k, tr };
}
export const KIND = { en: ['إثرائي', 'k-en'], ma: ['متمكن', 'k-ma'], su: ['يحتاج دعمًا', 'k-su'], re: ['علاجي', 'k-re'] };
export const TREND = { up: 'في تحسّن', down: 'في تراجع', st: 'مستقر' };
export const DEF_POS = ['مشاركة ممتازة', 'مساعدة زميل', 'التزام بالهدوء', 'واجب كامل', 'تفوّق في النشاط'];
export const DEF_NEG = ['نسي الكتاب', 'واجب غير مكتمل', 'تشويش على الحصة', 'استخدام الجوال', 'عدم الالتزام بالتعليمات'];
export async function getSetting(key, def) { const r = await db.settings.get(key); return r ? r.value : def; }
export const setSetting = (key, value) => db.settings.put({ key, value });
export const todayISO = () => { const d = new Date(); const p = (n) => String(n).padStart(2, '0'); return d.getFullYear() + '-' + p(d.getMonth() + 1) + '-' + p(d.getDate()); };
export async function exportAll() {
  const out = { app: 'muallim', v: 1, at: new Date().toISOString() };
  for (const t of TABLES) out[t] = await db[t].toArray();
  return out;
}
export async function importAll(o) {
  if (!o || o.app !== 'muallim') throw new Error('الملف ليس نسخة احتياطية من هذا التطبيق');
  await db.transaction('rw', TABLES.map((t) => db[t]), async () => {
    for (const t of TABLES) { await db[t].clear(); if (o[t] && o[t].length) await db[t].bulkAdd(o[t]); }
  });
}
export async function wipeAll() { await db.delete(); await db.open(); }
