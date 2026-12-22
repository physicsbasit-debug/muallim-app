import { useState, useEffect, useRef } from 'preact/hooks';
import { liveQuery } from 'dexie';
import { db, DEF_PHASES, DEF_POS, DEF_NEG, DEF_TH, classify, KIND, TREND, getSetting, setSetting, todayISO, exportAll, importAll, wipeAll, TABLES } from './db.js';
import { parseWorkbook, templateBlob, xlsxBlob, parseGrades, gradesTemplate } from './excel.js';
import { parsePlanXlsx, parsePlanPdf, planStats, dueOf } from './plan.js';
// Class labels are read right to left (grade on the right, section on the left): RLM marks around the separator.
// Display only: stored names stay plain ("9/2") so matching and import keep working.
const clsLbl = (t) => String(t == null ? '' : t).replace(/(\d+)\s*([\/\-_])\s*(\d+)/g, '$1\u200F$2\u200F$3');
const unLbl = (t) => String(t).replace(/\u200F/g, '');
const byName = (a, b) => a.name.localeCompare(b.name, 'en', { numeric: true });
import { parseTimetableXlsx, gridFromWords, ocrCells, resolveCells, matchClass, classKey } from './ttimport.js';
import { Welcome, About } from './welcome.jsx';

const P = {
  cal: 'M4 6h16v14H4zM4 10h16M8 3v4M16 3v4', users: 'M9 11a3.5 3.5 0 100-7 3.5 3.5 0 000 7zM2 20a7 7 0 0114 0M17 4.5a3.5 3.5 0 010 6.5M19 20a6 6 0 00-3-5.2',
  grid: 'M4 4h7v7H4zM13 4h7v7h-7zM4 13h7v7H4zM13 13h7v7h-7z', search: 'M11 18a7 7 0 100-14 7 7 0 000 14zM21 21l-5-5', more: 'M5 12h.01M12 12h.01M19 12h.01',
  back: 'M15 5l-7 7 7 7', check: 'M5 12l5 5 9-10', x: 'M6 6l12 12M18 6L6 18', clock: 'M12 7v5l3 2M12 3a9 9 0 100 18 9 9 0 000-18z',
  play: 'M7 4l13 8-13 8z', down: 'M12 4v12M7 11l5 5 5-5M5 20h14', alert: 'M12 8v5M12 16.5v.01M12 3a9 9 0 100 18 9 9 0 000-18z', book: 'M5 4h11a3 3 0 013 3v13H8a3 3 0 01-3-3zM5 17a3 3 0 013-3h11', doc: 'M7 3h8l4 4v14H7zM14 3v5h5M10 13h6M10 17h6', chart: 'M4 20V10M10 20V4M16 20v-7M22 20H2', shuf: 'M16 3h5v5M4 20L21 3M21 16v5h-5M15 15l6 6M4 4l5 5', ask: 'M9.5 9a2.5 2.5 0 115 .5c0 1.5-2.5 2-2.5 3.5M12 17.5v.01M12 3a9 9 0 100 18 9 9 0 000-18z', flag: 'M5 21V4M5 4h12l-2 4 2 4H5', pause: 'M8 5v14M16 5v14', next: 'M5 5l9 7-9 7zM18 5v14', redo: 'M4 12a8 8 0 108-8M4 4v5h5', trash: 'M4 7h16M9 7V4h6v3M6 7l1 13h10l1-13'
};
const Icon = ({ d, size = 24, sw = 2 }) => <svg width={size} height={size} viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width={sw} stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d={d} /></svg>;
const AV = [['#0A4F4A', '#D3EBE8'], ['#1B4B9B', '#DCE7FA'], ['#7A4A00', '#FBE6C4'], ['#8F2236', '#F8DCE0'], ['#4B3396', '#E6DFF7'], ['#14623A', '#D9F0DF']];
const AVD = [['#9FE0D8', '#12403C'], ['#AFC8FF', '#1B2C52'], ['#F5CE8B', '#43300C'], ['#FFB8C4', '#4A1824'], ['#CDBEFF', '#2F2459'], ['#A6E3BC', '#123524']];
const isDark = () => document.documentElement.dataset.theme === 'dark';
function Avatar({ name, id, size = 48 }) {
  const c = (isDark() ? AVD : AV)[Math.abs(id || 0) % 6];
  return <span class="av" aria-hidden="true" style={'width:' + size + 'px;height:' + size + 'px;font-size:' + Math.round(size * 0.38) + 'px;color:' + c[0] + ';background:' + c[1]}>{name.trim().slice(0, 2)}</span>;
}
async function lastAttendance(cid) {
  const ss = (await db.sessions.where('classId').equals(cid).toArray()).sort((a, b) => (a.date + a.period < b.date + b.period ? 1 : -1)); if (!ss.length) return null;
  const at = await db.attendance.where('sessionId').equals(ss[0].id).toArray(); if (!at.length) return null; return Math.round((at.filter((a) => a.status !== 1).length / at.length) * 100);
}
const cnt = (n) => (n === 1 ? 'طالب واحد' : n === 2 ? 'طالبان' : n <= 10 ? n + ' طلاب' : n + ' طالبًا');
const cnt2 = (n) => (n === 1 ? 'تقويم واحد' : n === 2 ? 'تقويمين' : n <= 10 ? n + ' تقويمات' : n + ' تقويمًا');
const short = (n) => n.trim().split(/\s+/).slice(0, 2).join(' ');
const norm = (x) => x.replace(/[أإآ]/g, 'ا').replace(/ة/g, 'ه').replace(/ى/g, 'ي').replace(/\s+/g, '');
function useLive(fn, deps = [], init) {
  const [v, setV] = useState(init);
  useEffect(() => { const s = liveQuery(fn).subscribe({ next: setV, error: () => {} }); return () => s.unsubscribe(); }, deps);
  return v;
}
async function shareBackup(notify) {
  const blob = new Blob([JSON.stringify(await exportAll())], { type: 'application/json' }); const name = 'نسخة-مرافق-الحصة-' + todayISO() + '.json';
  try { const file = new File([blob], name, { type: 'application/json' });
    if (navigator.canShare && navigator.canShare({ files: [file] })) await navigator.share({ files: [file], title: name }); else download(blob, name);
  } catch (e) { if (e && e.name === 'AbortError') return false; download(blob, name); }
  await setSetting('lastBackup', todayISO()); notify('حُفظت النسخة الاحتياطية'); return true;
}
const daysSince = (iso) => (iso ? Math.floor((new Date(todayISO()) - new Date(iso)) / 86400000) : null);
function BackupNudge({ settings, notify, total }) {
  const ds = daysSince(settings.lastBackup); const snoozed = settings.bkSnooze && settings.bkSnooze > todayISO();
  if (!total || snoozed || (ds != null && ds < 7)) return null;
  const later = () => { const d = new Date(); d.setDate(d.getDate() + 3); const p = (n) => String(n).padStart(2, '0'); setSetting('bkSnooze', d.getFullYear() + '-' + p(d.getMonth() + 1) + '-' + p(d.getDate())); };
  return <section class="card" role="alert" style="gap:8px;background:var(--selbg)"><b>احفظ نسخة احتياطية</b><span class="muted" style="margin:0;font-size:14px">{ds == null ? 'لم تحفظ نسخة بعد.' : 'آخر نسخة قبل ' + ds + ' يومًا.'} بياناتك على هذا الهاتف فقط، وتضيع إن فُقد أو مُسحت بيانات المتصفح.</span>
    <div style="display:flex;gap:8px"><button class="btn sm press grow" onClick={() => shareBackup(notify)}>حفظ نسخة الآن</button><button class="btn alt sm press" onClick={later}>لاحقًا</button></div></section>;
}
function download(blob, name) { const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = name; document.body.appendChild(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(a.href), 4000); }
const dateLabel = () => new Date().toLocaleDateString('ar-OM-u-nu-latn', { weekday: 'long', day: 'numeric', month: 'long' });


async function exportClassExcel(cid, th) {
  const cls = await db.classes.get(cid); const students = await db.students.where('classId').equals(cid).sortBy('id');
  const ass = (await db.assessments.where('classId').equals(cid).toArray()).sort((a, b) => (a.date + a.id < b.date + b.id ? -1 : 1));
  const hws = await db.assignments.where('classId').equals(cid).toArray(); const hid = new Set(hws.map((x) => x.id));
  const sc = ass.length ? await db.scores.where('assessmentId').anyOf(ass.map((x) => x.id)).toArray() : []; const by = {}; sc.forEach((x) => { by[x.studentId + '|' + x.assessmentId] = x.score; });
  const aob = await db.attendance.toArray(); const sessIds = new Set((await db.sessions.where('classId').equals(cid).toArray()).map((s) => s.id));
  const subs = (await db.submissions.toArray()).filter((s) => hid.has(s.assignmentId) && s.done); const evs = await db.evals.toArray();
  const head = ['#', 'الاسم', 'حاضر', 'غائب', 'متأخر', 'واجبات مسلّمة', ...ass.map((x) => x.title + ' (من ' + x.max + ')'), 'المتوسط %', 'التصنيف', 'تقييم إيجابي', 'تقييم سلبي'];
  const rows = students.map((s, i) => {
    const at = aob.filter((x) => x.studentId === s.id && sessIds.has(x.sessionId)); const p = ass.filter((x) => by[s.id + '|' + x.id] != null).map((x) => (by[s.id + '|' + x.id] / x.max) * 100); const c = classify(p, th); const ev = evs.filter((x) => x.studentId === s.id);
    return [i + 1, s.name, at.filter((x) => x.status === 0).length, at.filter((x) => x.status === 1).length, at.filter((x) => x.status === 2).length, subs.filter((x) => x.studentId === s.id).length + ' من ' + hws.length, ...ass.map((x) => (by[s.id + '|' + x.id] != null ? by[s.id + '|' + x.id] : '')), c ? c.mean : '', c ? KIND[c.k][0] : '', ev.filter((x) => x.type === 'p').length, ev.filter((x) => x.type === 'n').length];
  });
  download(xlsxBlob('الشعبة ' + cls.name, [head, ...rows], [5, 28, 8, 8, 8, 14, ...ass.map(() => 16), 11, 14, 11, 11]), 'تقرير-الشعبة-' + cls.name.replace(/[^\w\u0600-\u06FF-]+/g, '-') + '-' + todayISO() + '.xlsx');
}
function buildReport(kind, name, gender, d) {
  const first = name.trim().split(/\s+/)[0]; const f = gender === 'f'; const word = f ? 'الطالبة' : 'الطالب';
  const tot = d.att.length; const pr = d.att.filter((a) => a.status === 0).length, ab = d.att.filter((a) => a.status === 1).length, la = d.att.filter((a) => a.status === 2).length;
  const np = d.evs.filter((e) => e.type === 'p'), nn = d.evs.filter((e) => e.type === 'n');
  const top = (arr) => { const m = {}; arr.forEach((e) => { m[e.label] = (m[e.label] || 0) + 1; }); return Object.entries(m).sort((x, y) => y[1] - x[1]).slice(0, 3).map((x) => x[0]).join('، '); };
  const L = [];
  if (kind === 'parent') L.push('السلام عليكم ورحمة الله وبركاته، ولي أمر ' + word + ' ' + name + '.', 'أفيدكم بمتابعة ' + (f ? 'ابنتكم' : 'ابنكم') + ' ' + first + ' في مادة الفيزياء:');
  else L.push('تقرير متابعة ' + word + ': ' + name + ' (الشعبة ' + d.cls + ')');
  if (d.cl) L.push('• المستوى: ' + KIND[d.cl.k][0] + ' بمتوسط ' + d.cl.mean + '%، وهو ' + TREND[d.cl.tr] + '.');
  if (d.cl && d.cl.k === 'su' || d.cl && d.cl.k === 're') L.push('• ' + (kind === 'parent' ? 'نحتاج لتعاونكم في المراجعة المنزلية لرفع مستواه.' : 'يُنصح بخطة دعم وتقوية.').replace('مستواه', f ? 'مستواها' : 'مستواه'));
  if (tot) L.push('• الحضور: حضر ' + pr + ' من ' + tot + ' حصة، وغاب ' + ab + '، وتأخّر ' + la + '.');
  if (d.hw) L.push('• الواجبات: سلّم ' + d.sub + ' من ' + d.hw + '.');
  if (np.length) L.push('• ما يُحمد له: ' + top(np) + '.');
  if (nn.length) L.push('• ما يحتاج إلى تحسين: ' + top(nn) + '.');
  if (L.length <= 2) L.push('لا توجد بيانات مسجّلة كافية بعد لإعداد التقرير.');
  if (kind === 'parent') L.push('شاكرين لكم حسن تعاونكم.', 'معلم المادة'); 
  return L.join('\n');
}

const COL = ['#3B6EA8', '#247A70', '#A55A16', '#7A5AA6', '#4F7A3E'];
const colOf = (id) => COL[Math.abs(id || 0) % COL.length];
function Ring({ pct, size = 68, color, label }) {
  const r = (size - 10) / 2, c = 2 * Math.PI * r, m = size / 2;
  return <div class="ring" role="img" aria-label={label + ' ' + pct + '%'} style={'width:' + size + 'px;height:' + size + 'px'}><svg width={size} height={size} viewBox={'0 0 ' + size + ' ' + size} aria-hidden="true"><circle cx={m} cy={m} r={r} fill="none" stroke="var(--ln)" stroke-width="7" /><circle cx={m} cy={m} r={r} fill="none" stroke={color} stroke-width="7" stroke-linecap="round" stroke-dasharray={c} stroke-dashoffset={c * (1 - pct / 100)} transform={'rotate(-90 ' + m + ' ' + m + ')'} /></svg><b>{pct}%</b></div>;
}
function Top({ title, sub, back, right, children, big, compact }) {
  return <header class={'hero' + (big ? ' big' : '') + (compact ? ' compact' : '')}><div class="hero-r">{back && <button class="iconbtn press" aria-label="رجوع" onClick={back}><span style="transform:scaleX(-1);display:flex"><Icon d={P.back} sw={2.2} /></span></button>}
    <div class="grow"><h1>{title}</h1>{sub && <div class="sub">{sub}</div>}</div>{right}</div>{children}</header>;
}
function Sheet({ children, onClose }) {
  return <div class="sheet" onClick={(e) => e.target === e.currentTarget && onClose()}><div role="dialog" aria-modal="true">{children}</div></div>;
}

/* ---------------- Today ---------------- */
function Today({ go, settings, notify }) {
  const classes = useLive(async () => { const cs = (await db.classes.toArray()).sort(byName); for (const c of cs) { c.n = await db.students.where('classId').equals(c.id).count(); c.last = await lastAttendance(c.id); } return cs; }, [], []);
  const todayN = useLive(() => db.sessions.where('date').equals(todayISO()).count(), [], 0);
  const needs = useLive(async () => {
    const students = await db.students.toArray(); const cl = Object.fromEntries((await db.classes.toArray()).map((c) => [c.id, c.name]));
    const d = new Date(); d.setDate(d.getDate() - 14); const p = (n) => String(n).padStart(2, '0'); const since = d.getFullYear() + '-' + p(d.getMonth() + 1) + '-' + p(d.getDate());
    const neg = {}; (await db.evals.where('date').aboveOrEqual(since).toArray()).filter((e) => e.type === 'n').forEach((e) => { neg[e.studentId] = (neg[e.studentId] || 0) + 1; });
    const sk = Object.fromEntries((await db.sessions.toArray()).map((s) => [s.id, s.date + '|' + String(s.period).padStart(2, '0')]));
    const by = {}; (await db.attendance.toArray()).forEach((a) => { (by[a.studentId] = by[a.studentId] || []).push({ k: sk[a.sessionId] || '', s: a.status }); });
    const out = [];
    for (const st of students) {
      const rec = (by[st.id] || []).sort((a, b) => (a.k < b.k ? 1 : -1)).slice(0, 5); const abs = rec.filter((r) => r.s === 1).length; const why = [];
      if ((neg[st.id] || 0) >= 2) why.push(neg[st.id] + ' تقييمات سلبية في آخر أسبوعين');
      if (abs >= 2) why.push('غاب ' + abs + ' من آخر ' + rec.length + ' حصص');
      if (why.length) out.push({ st, cls: cl[st.classId], why });
    }
    return out.sort((a, b) => b.why.length - a.why.length).slice(0, 5);
  }, [], []);
  const name = settings.teacherName; const total = classes.reduce((a, c) => a + c.n, 0);
  return <>
    <Top big title={name ? 'أهلًا أستاذ ' + name : 'أهلًا بك'} sub={dateLabel()} right={<button class="iconbtn press" aria-label="الإعدادات" onClick={() => go('settings')}><Icon d={P.more} sw={3} /></button>}>
      <button class="hero-search press" onClick={() => go('search')}><Icon d={P.search} size={22} sw={2.2} /><span>ابحث عن طالب باسمه</span></button>
      <div class="hstats"><div><b>{classes.length}</b><span>شعب</span></div><div><b>{total}</b><span>طلاب</span></div><div><b>{todayN}</b><span>حصص اليوم</span></div></div>
    </Top>
    <div class="body">
      <BackupNudge settings={settings} notify={notify} total={total} />
      {classes.length > 0 && <TodayPlan go={go} settings={settings} classes={classes} />}
      {classes.length > 0 && <PlanAlert go={go} settings={settings} classes={classes} />}
      {classes.length === 0 ? <div class="card empty"><div class="mini-seats" aria-hidden="true"><i class="p" /><i class="p" /><i class="a" /><i class="p" /><i class="t" /></div><h2 class="h2">ابدأ بإضافة شعبتك</h2><p class="muted" style="margin:0">لا توجد بيانات بعد. استورد قائمة طلاب شعبة من ملف Excel، وتبقى القائمة على هذا الهاتف وحده.</p><button class="btn acc press" onClick={() => go('classes')}><Icon d={P.down} size={22} /><span>استيراد قائمة شعبة</span></button></div>
        : <section class="sec"><h2 class="h2">ابدأ حصة</h2>
          <div class="cgrid">{classes.slice().map((c) => <button key={c.id} class="ccard press" style={'--cc:' + colOf(c.id)} onClick={() => go('session', { classId: c.id })}><span class="cname">{clsLbl(c.name)}</span><span class="cn">{cnt(c.n)}</span>{c.last != null ? <span class="clast">حضور آخر حصة {c.last}%</span> : <span class="clast ph" aria-hidden="true">&nbsp;</span>}<span class="go" aria-hidden="true"><Icon d={P.play} size={18} /></span></button>)}</div></section>}
      <TodayFollow go={go} />
      <section class="sec"><div><h2 class="h2">من يحتاجني اليوم؟</h2><div class="muted">من واقع ما سجّلته في حصصك</div></div>
        {needs.length === 0 ? <div class="card"><span class="muted" style="margin:0">لا توجد مؤشرات بعد. تظهر هنا أسماء من تتكرر غيباتهم أو تقييماتهم السلبية حين تسجّل حصصًا.</span></div>
          : needs.map((n) => <button key={n.st.id} class="card row-card press" onClick={() => go('student', { id: n.st.id })}><Avatar name={n.st.name} id={n.st.id} size={52} /><div class="grow"><div class="rn">{short(n.st.name)}</div><div class="muted">{clsLbl(n.cls)}</div><div class="why">{n.why.map((w) => <span key={w} class="chip k-su">{w}</span>)}</div></div></button>)}</section>
    </div></>;
}

/* ---------------- Classes + import ---------------- */
function Classes({ go, notify }) {
  const classes = useLive(async () => { const cs = (await db.classes.toArray()).sort(byName); for (const c of cs) { c.n = await db.students.where('classId').equals(c.id).count(); c.last = await lastAttendance(c.id); } return cs; }, [], []);
  const [preview, setPreview] = useState(null); const [del, setDel] = useState(null); const [adding, setAdding] = useState(null); const [nm, setNm] = useState(''); const [lst, setLst] = useState(null);
  const fileRef = useRef();
  async function onFile(e) {
    const f = e.target.files[0]; e.target.value = ''; if (!f) return;
    try { const res = parseWorkbook(await f.arrayBuffer(), f.name.replace(/\.[^.]+$/, '')); if (!res.length) { notify('لم أجد أسماء طلاب في الملف'); return; } setPreview(res); }
    catch (err) { notify('تعذّرت قراءة الملف'); }
  }
  async function confirmImport() {
    let added = 0;
    for (const c of preview) {
      const name = c.name.trim(); if (!name) continue;
      let cls = await db.classes.where('name').equals(name).first(); const cid = cls ? cls.id : await db.classes.add({ name });
      const have = new Set((await db.students.where('classId').equals(cid).toArray()).map((s) => s.name));
      for (const s of c.students) if (!have.has(s)) { await db.students.add({ classId: cid, name: s }); added++; }
    }
    setPreview(null); notify(added ? 'أُضيف ' + cnt(added) : 'لا أسماء جديدة، كلها موجودة');
  }
  async function delClass(c) {
    await db.transaction('rw', TABLES.map((t) => db[t]), async () => {
      const sids = (await db.students.where('classId').equals(c.id).toArray()).map((s) => s.id);
      const ses = (await db.sessions.where('classId').equals(c.id).toArray()).map((s) => s.id);
      await db.evals.where('studentId').anyOf(sids).delete(); await db.follow.where('studentId').anyOf(sids).delete(); await db.settings.delete('seats_' + c.id); await db.attendance.where('sessionId').anyOf(ses).delete();
      await db.sessions.where('classId').equals(c.id).delete();
      const as = (await db.assignments.where('classId').equals(c.id).toArray()).map((x) => x.id); const ms = (await db.assessments.where('classId').equals(c.id).toArray()).map((x) => x.id);
      await db.submissions.where('assignmentId').anyOf(as).delete(); await db.assignments.where('classId').equals(c.id).delete(); await db.scores.where('assessmentId').anyOf(ms).delete(); await db.assessments.where('classId').equals(c.id).delete(); await db.students.where('classId').equals(c.id).delete(); await db.classes.delete(c.id);
    }); setDel(null); notify('حُذفت الشعبة');
  }
  async function addStudent(c) { const n = nm.trim(); if (n.length < 2) return; await db.students.add({ classId: c.id, name: n }); setNm(''); setAdding(null); notify('أُضيف ' + n); }
  return <>
    <Top title="الصفوف" sub="قوائمك أنت، وتبقى على هاتفك">
      <input ref={fileRef} type="file" accept=".xlsx,.xls,.csv" onChange={onFile} hidden />
      <div class="hero-act"><button class="btn acc press" onClick={() => fileRef.current.click()}><Icon d={P.down} size={22} sw={2.2} /><span>استيراد Excel</span></button><button class="btn ghost press" onClick={() => download(templateBlob(), 'نموذج-قائمة-طلاب.xlsx')}>نموذج Excel</button></div></Top>
    <div class="body">
      {classes.map((c) => <div key={c.id} class="card cls" style={'--cc:' + colOf(c.id)}>
        <div class="row"><span class="badge" aria-hidden="true"><Icon d={P.users} size={28} /></span><div class="grow"><div style="font-size:24px;font-weight:800">{clsLbl(c.name)}</div><div class="muted">{cnt(c.n)}</div></div>
          {c.last != null && <Ring pct={c.last} color="var(--cc)" label="حضور آخر حصة" />}</div>
        <button class="btn acc sm press" onClick={() => go('session', { classId: c.id })}><Icon d={P.play} size={18} /> ابدأ حصة</button>
        {adding === c.id ? <div class="row"><label class="field grow" style="min-height:52px"><input aria-label="اسم الطالب" placeholder="اسم الطالب" value={nm} onInput={(e) => setNm(e.target.value)} /></label><button class="btn sm press" onClick={() => addStudent(c)}>إضافة</button></div>
          : <div class="row"><button class="btn alt sm press grow" disabled={!c.n} onClick={async () => setLst({ c, st: await db.students.where('classId').equals(c.id).sortBy('id') })}>الطلاب</button><button class="btn alt sm press grow" onClick={() => { setAdding(c.id); setNm(''); }}>إضافة طالب</button><button class="iconbtn press" aria-label={'حذف الشعبة ' + clsLbl(c.name)} onClick={() => setDel(c)} style="color:var(--re-f)"><Icon d={P.trash} /></button></div>}
      </div>)}
      {classes.length === 0 && <p class="muted">لا شعب بعد. الملف يكفي أن يحوي عمودًا باسم «الاسم»، ويمكن إضافة عمود «الشعبة» لاستيراد عدة شعب معًا.</p>}
    </div>
    {lst && <Sheet onClose={() => setLst(null)}><h2 class="h2">طلاب الشعبة {clsLbl(lst.c.name)}</h2><div class="muted" style="margin:0">اضغط اسم الطالب لفتح ملفه وتعديل بياناته.</div>
      {lst.st.map((x) => <button key={x.id} class="card press" onClick={() => go('student', { id: x.id, back: 'classes' })} style="flex-direction:row;align-items:center;text-align:start;padding:8px 14px"><Avatar name={x.name} id={x.id} size={38} /><span class="grow" style="font-weight:700">{x.name}</span></button>)}
      <button class="btn alt sm press" onClick={() => setLst(null)}>إغلاق</button></Sheet>}
    {preview && <Sheet onClose={() => setPreview(null)}><h2 class="h2">تأكيد الاستيراد</h2><p class="muted" style="margin:0">راجع الأسماء قبل الإضافة. يمكنك تعديل اسم الشعبة.</p>
      {preview.map((c, i) => <div key={i} class="card"><label class="field" style="min-height:52px"><input aria-label="اسم الشعبة" value={clsLbl(c.name)} onInput={(e) => { const p = preview.slice(); p[i] = { ...c, name: unLbl(e.target.value) }; setPreview(p); }} /></label>
        <div class="muted">{cnt(c.students.length)}: {c.students.slice(0, 4).map(short).join('، ')}{c.students.length > 4 ? '…' : ''}</div></div>)}
      <button class="btn press" onClick={confirmImport}>تأكيد وإضافة</button><button class="btn alt sm press" onClick={() => setPreview(null)}>إلغاء</button></Sheet>}
    {del && <Sheet onClose={() => setDel(null)}><h2 class="h2">حذف الشعبة {clsLbl(del.name)}؟</h2><p class="muted" style="margin:0">سيُحذف طلابها وحضورهم وتقييماتهم من هذا الهاتف، ولا يمكن التراجع.</p>
      <button class="btn press" style="background:var(--re-f);color:#fff" onClick={() => delClass(del)}>نعم، احذف</button><button class="btn alt sm press" onClick={() => setDel(null)}>إلغاء</button></Sheet>}
  </>;
}

/* ---------------- Session ---------------- */
const ST = [['حاضر', P.check], ['غائب', P.x], ['متأخر', P.clock]];
/* ---------------- Timetable ---------------- */
const DAYS = ['الأحد', 'الاثنين', 'الثلاثاء', 'الأربعاء', 'الخميس'];
const ICS_DAY = ['SU', 'MO', 'TU', 'WE', 'TH'];
const DEF_TIMES = [['07:30', '08:10'], ['08:10', '08:50'], ['08:50', '09:30'], ['09:50', '10:30'], ['10:30', '11:10'], ['11:10', '11:50'], ['11:50', '12:30'], ['12:30', '13:10']].map(([s, e]) => ({ s, e }));
const toMin = (t) => { const [h, m] = String(t).split(':').map(Number); return h * 60 + (m || 0); };
const p2 = (n) => String(n).padStart(2, '0');
function todayLessons(settings, classes) {
  const tt = settings.timetable || {}; const times = settings.periodTimes || DEF_TIMES; const d = new Date().getDay(); if (d > 4) return [];
  const out = []; for (let n = 1; n <= 8; n++) { const cid = tt[d + '-' + n]; const c = cid && classes.find((x) => x.id === cid); if (c) out.push({ n, c, ...times[n - 1] }); }
  return out;
}
function buildICS(settings, classes, alertMin, until) {
  const tt = settings.timetable || {}; const times = settings.periodTimes || DEF_TIMES; const now = new Date(); const stamp = now.toISOString().replace(/[-:]/g, '').replace(/\.\d+/, '');
  const esc = (x) => String(x).replace(/\\/g, '\\\\').replace(/;/g, '\\;').replace(/,/g, '\\,');
  const fold = (l) => { const a = Array.from(l); if (a.length <= 28) return l; const o = []; for (let i = 0; i < a.length; i += 28) o.push((i ? ' ' : '') + a.slice(i, i + 28).join('')); return o.join('\r\n'); };
  const L = ['BEGIN:VCALENDAR', 'VERSION:2.0', 'PRODID:-//Muallim//Class companion//AR', 'CALSCALE:GREGORIAN', 'X-WR-CALNAME:' + esc('جدول الحصص'), 'X-WR-TIMEZONE:Asia/Muscat',
    'BEGIN:VTIMEZONE', 'TZID:Asia/Muscat', 'BEGIN:STANDARD', 'DTSTART:19700101T000000', 'TZOFFSETFROM:+0400', 'TZOFFSETTO:+0400', 'TZNAME:GST', 'END:STANDARD', 'END:VTIMEZONE'];
  const un = until.replace(/-/g, '') + 'T195959Z'; let n = 0;
  Object.keys(tt).forEach((k) => {
    const [d, pn] = k.split('-').map(Number); const c = classes.find((x) => x.id === tt[k]); const t = times[pn - 1]; if (!c || !t || d > 4) return;
    const first = new Date(); first.setHours(0, 0, 0, 0); first.setDate(first.getDate() + ((d - first.getDay() + 7) % 7));
    const ds = first.getFullYear() + p2(first.getMonth() + 1) + p2(first.getDate()); const hm = (x) => x.replace(':', '') + '00';
    L.push('BEGIN:VEVENT', 'UID:muallim-' + d + '-' + pn + '-' + c.id + '@muallim', 'DTSTAMP:' + stamp, 'DTSTART;TZID=Asia/Muscat:' + ds + 'T' + hm(t.s), 'DTEND;TZID=Asia/Muscat:' + ds + 'T' + hm(t.e),
      'RRULE:FREQ=WEEKLY;BYDAY=' + ICS_DAY[d] + ';UNTIL=' + un, fold('SUMMARY:' + esc('حصة ' + clsLbl(c.name) + ' (الحصة ' + pn + ')')), fold('DESCRIPTION:' + esc('مرافق الحصة: شعبة ' + clsLbl(c.name))));
    if (alertMin > 0) L.push('BEGIN:VALARM', 'ACTION:DISPLAY', fold('DESCRIPTION:' + esc('حصة ' + clsLbl(c.name) + ' بعد ' + alertMin + ' دقائق')), 'TRIGGER:-PT' + alertMin + 'M', 'END:VALARM');
    L.push('END:VEVENT'); n++;
  });
  L.push('END:VCALENDAR'); return { text: L.join('\r\n') + '\r\n', n };
}
function Timetable({ go, notify, settings }) {
  const classes = useClasses(); const tt = settings.timetable || {}; const times = settings.periodTimes || DEF_TIMES;
  const [day, setDay] = useState(() => { const d = new Date().getDay(); return d > 4 ? 0 : d; }); const [edT, setEdT] = useState(false); const [imp, setImp] = useState(null); const [busy, setBusy] = useState(null); const xl = useRef(); const im = useRef();
  const alertMin = settings.alertMin == null ? 5 : settings.alertMin; const until = settings.ttUntil || '2027-06-30';
  const setCell = (n, v) => { const t = { ...tt }; if (v) t[day + '-' + n] = +v; else delete t[day + '-' + n]; setSetting('timetable', t); };
  const total = Object.keys(tt).filter((k) => classes.some((c) => c.id === tt[k])).length;
  async function onXl(e) { const f = e.target.files[0]; e.target.value = ''; if (!f) return; try { const r = parseTimetableXlsx(await f.arrayBuffer()); if (!r) { notify('لم أجد جدولًا بأيام الأسبوع وأرقام الحصص في الملف'); return; } setImp(r); } catch (err) { notify('تعذّرت قراءة الملف'); } }
  async function onImg(e) {
    const f = e.target.files[0]; e.target.value = ''; if (!f) return; setBusy({ p: 0 });
    try { const o = await ocrCells(f, (m) => setBusy({ p: m.progress })); const rc = o.raw && o.raw.length >= 3 ? resolveCells(o.raw, classes) : null; const r = rc && rc.cells.length >= 3 ? rc : gridFromWords(o.words, classes); if (!r) { notify('لم أتمكن من قراءة أيام الأسبوع في الصورة. جرّب صورة أوضح أو ملف Excel'); return; } setImp(r); }
    catch (err) { notify('تعذّر تشغيل قراءة الصور. تأكد من اتصالك بالإنترنت ثم أعد المحاولة'); } finally { setBusy(null); }
  }
  function exportIcs() {
    if (!total) { notify('أضف حصصًا إلى الجدول أولًا'); return; }
    const { text, n } = buildICS(settings, classes, alertMin, until); download(new Blob([text], { type: 'text/calendar;charset=utf-8' }), 'جدول-مرافق-الحصة.ics'); notify('نُزّل ملف التقويم (' + n + ' حصة أسبوعيًا)');
  }
  return <><Top title="الجدول الدراسي" sub="حصصك الأسبوعية" back={() => go('today')} />
    <div class="body">
      {classes.length === 0 ? <div class="card"><p class="muted" style="margin:0">أضف شعبة أولًا من تبويب «الصفوف».</p><button class="btn press" onClick={() => go('classes')}>الذهاب إلى الصفوف</button></div> : <>
        <TTGrid tt={tt} classes={classes} times={times} onSet={(d, n, v) => { const t = { ...tt }; if (v) t[d + '-' + n] = +v; else delete t[d + '-' + n]; setSetting('timetable', t); }} />
        <input ref={xl} type="file" accept=".xlsx,.xls,.csv" hidden onChange={onXl} /><input ref={im} type="file" accept="image/*" hidden onChange={onImg} />
        <div style="display:flex;gap:8px"><button class="btn alt sm press grow" onClick={() => xl.current.click()}><Icon d={P.down} size={20} /><span>استيراد من Excel</span></button><button class="btn alt sm press grow" onClick={() => im.current.click()}><Icon d={P.down} size={20} /><span>استيراد من صورة</span></button></div>
        <button class="btn alt sm press" onClick={() => setEdT(true)}><Icon d={P.clock} size={20} /><span>تعديل أوقات الحصص</span></button>
        <section class="card" style="gap:10px"><h2 class="h2">تصدير إلى تقويم الهاتف</h2>
          <p class="muted" style="margin:0;font-size:14px">يُنشئ ملفًا فيه حصصك الأسبوعية المتكررة مع تنبيه قبل كل حصة. افتحه بعد التنزيل ليُضاف إلى تقويم هاتفك، وتصلك التنبيهات حتى والتطبيق مغلق.</p>
          <label class="row" style="gap:10px"><span class="grow" style="font-weight:700">التنبيه قبل الحصة</span><select aria-label="التنبيه" value={String(alertMin)} onChange={(e) => setSetting('alertMin', +e.target.value)}>{[[0, 'بدون'], [2, '2 دقيقة'], [5, '5 دقائق'], [10, '10 دقائق'], [15, '15 دقيقة']].map(([v, l]) => <option key={v} value={v}>{l}</option>)}</select></label>
          <label class="row" style="gap:10px"><span class="grow" style="font-weight:700">يتكرر حتى</span><input type="date" aria-label="تاريخ نهاية التكرار" value={until} onInput={(e) => e.target.value && setSetting('ttUntil', e.target.value)} /></label>
          <button class="btn press" disabled={!total} onClick={exportIcs}><Icon d={P.down} size={22} /><span>تنزيل ملف التقويم ({total} حصة)</span></button></section></>}
    </div>
    {edT && <TimesSheet times={times} close={() => setEdT(false)} />}
    {busy && <Sheet onClose={() => {}}><h2 class="h2">جارٍ قراءة الصورة…</h2><div class="pickbar" aria-hidden="true"><i style={'width:' + Math.round((busy.p || 0) * 100) + '%'} /></div><div class="muted" style="margin:0">قد يستغرق الأمر دقيقة. تحتاج هذه الخطوة إلى اتصال بالإنترنت.</div></Sheet>}
    {imp && <TTImport res={imp} classes={classes} close={() => setImp(null)} notify={notify} />}</>;
}
const PAL = ['#2F6FD0', '#D6452F', '#1E9E6A', '#9B4FD0', '#E08A00', '#0E9BB0', '#C2307F', '#6A8F1E', '#7A5A3A', '#4455C8', '#B8A000', '#D05A8F'];
function shortName(c) { return classKey(c.name) || (c.name.length > 5 ? c.name.slice(0, 5) : c.name); }
function TTGrid({ tt, classes, times, onSet, un = {}, today }) {
  const [pick, setPick] = useState(null); const keyOf = (t) => classKey(t) || t;
  const keys = [...new Set([...classes.map((c) => keyOf(c.name)), ...Object.values(un).map(keyOf)])].sort((x, y) => { const f = (k) => k.split('/').map(Number); const [a1, a2] = f(x), [b1, b2] = f(y); return (a1 - b1) || (a2 - b2) || (x < y ? -1 : 1); });
  const colOf = (k) => PAL[keys.indexOf(k) % PAL.length]; const byId = Object.fromEntries(classes.map((c) => [c.id, { c, col: colOf(keyOf(c.name)) }]));
  return <><div class="ttg" role="table" aria-label="الجدول الأسبوعي">
    <div class="ttr ttrh" role="row"><div class="ttd" role="columnheader" />{times.map((t, i) => <div key={i} class="ttc ttph" role="columnheader"><b>{i + 1}</b><span>{t.s}</span></div>)}</div>
    {DAYS.map((dn, d) => <div key={d} class={'ttr' + (today === d ? ' tt-today' : '')} role="row"><div class="ttd" role="rowheader">{dn}</div>
      {times.map((_, i) => { const n = i + 1, k = d + '-' + n, v = tt[k], o = v && byId[v]; const u = !o && un[k]; const col = o ? o.col : (u ? colOf(keyOf(u)) : null);
        return <button key={n} role="cell" class={'ttc ttcell press' + (col ? ' on' : '')} style={col ? 'background:' + col + '26;border-color:' + col + ';border-inline-start:6px solid ' + col : ''} aria-label={dn + ' الحصة ' + n + (o ? ' ' + clsLbl(o.c.name) : ' فارغة')} onClick={() => setPick({ d, n })}>{o ? clsLbl(shortName(o.c)) : (u ? clsLbl(keyOf(u)) : '')}</button>; })}</div>)}
  </div>
  {pick && <Sheet onClose={() => setPick(null)}><h2 class="h2">{DAYS[pick.d]} — الحصة {pick.n}</h2>
    <div class="grid2">{classes.map((c) => <button key={c.id} class={'btn alt press' + (tt[pick.d + '-' + pick.n] === c.id ? ' sel' : '')} onClick={() => { onSet(pick.d, pick.n, c.id); setPick(null); }}>{clsLbl(c.name)}</button>)}</div>
    <button class="btn alt press" onClick={() => { onSet(pick.d, pick.n, null); setPick(null); }}>إفراغ الحصة</button></Sheet>}</>;
}
function TTImport({ res, classes, close, notify }) {
  const un0 = {}; const init = {}; res.cells.forEach((c) => { const k = c.d + '-' + c.p; const cl = matchClass(c.text, classes); if (cl) { if (!init[k]) init[k] = cl.id; } else if (!un0[k]) un0[k] = c.text; });
  const [draft, setDraft] = useState(init); const un = un0; const times = DEF_TIMES; const cl = useLive(() => db.classes.toArray(), [], classes);
  const pend = Object.keys(un).filter((k) => !draft[k]); const names = [...new Set(pend.map((k) => classKey(un[k]) || un[k]))];
  const total = Object.keys(draft).length + pend.length;
  async function apply() {
    const d = { ...draft }; for (const nm of names) { const ex = (await db.classes.toArray()).find((c) => classKey(c.name) === nm); const id = ex ? ex.id : await db.classes.add({ name: nm }); pend.forEach((k) => { if ((classKey(un[k]) || un[k]) === nm) d[k] = id; }); }
    await setSetting('timetable', d); notify('طُبّق الجدول (' + Object.keys(d).length + ' حصة)' + (names.length ? '، وأُنشئت ' + names.length + ' شعبة جديدة' : '')); close();
  }
  return <Sheet onClose={close}><h2 class="h2">مراجعة الجدول المستورد</h2>
    <div class="muted" style="margin:0">قُرئت {total} حصة. {names.length > 0 ? 'الشعب التي لا تطابق شعبك (' + names.map(clsLbl).join('، ') + ') ستُنشأ تلقائيًا عند التطبيق، ويمكنك تعديل أي خانة بالضغط عليها.' : 'اضغط أي خانة لتعديلها.'}</div>
    {res.note && <div class="card" style="padding:10px;font-size:14px">{res.note}</div>}
    <TTGrid tt={draft} classes={cl} times={times} un={un} onSet={(d, n, v) => { const t = { ...draft }; if (v) t[d + '-' + n] = +v; else delete t[d + '-' + n]; setDraft(t); }} />
    <div class="muted" style="margin:0;font-size:13px">التطبيق يحلّ محل جدولك الحالي بالكامل.</div>
    <button class="btn press" disabled={total === 0} onClick={apply}>{names.length ? 'إنشاء الشعب وتطبيق الجدول' : 'تطبيق على الجدول'}</button></Sheet>;
}
function TimesSheet({ times, close }) {
  const [v, setV] = useState(times.map((t) => ({ ...t })));
  const set = (i, k, x) => setV(v.map((t, j) => (j === i ? { ...t, [k]: x } : t)));
  async function save() { for (const t of v) if (!t.s || !t.e || toMin(t.e) <= toMin(t.s)) return; await setSetting('periodTimes', v); close(); }
  const bad = v.some((t) => !t.s || !t.e || toMin(t.e) <= toMin(t.s));
  return <Sheet onClose={close}><h2 class="h2">أوقات الحصص</h2><div class="muted" style="margin:0;font-size:13px">عدّل البداية والنهاية لتطابق جدول مدرستك.</div>
    {v.map((t, i) => <div key={i} class="row" style="gap:8px"><b style="min-width:62px">الحصة {i + 1}</b><input type="time" aria-label={'بداية الحصة ' + (i + 1)} value={t.s} onInput={(e) => set(i, 's', e.target.value)} class="grow" /><span>–</span><input type="time" aria-label={'نهاية الحصة ' + (i + 1)} value={t.e} onInput={(e) => set(i, 'e', e.target.value)} class="grow" /></div>)}
    {bad && <div class="muted" style="margin:0;color:var(--re-f)">نهاية كل حصة يجب أن تكون بعد بدايتها.</div>}
    <button class="btn press" disabled={bad} onClick={save}>حفظ الأوقات</button></Sheet>;
}
function PlanAlert({ go, settings, classes }) {
  const plans = settings.plans || {}; const today = todayISO();
  const rows = classes.map((c) => ({ c, st: planStats(plans[c.id], today) })).filter((x) => x.st.total > 0);
  if (!rows.length) return <section class="sec"><button class="card row-card press" onClick={() => go('plan')}><div class="grow"><div class="rn">خطة الدروس</div><div class="muted">استورد خطتك لتتابع التقدّم وتصلك تنبيهات التأخر</div></div></button></section>;
  const late = rows.filter((x) => x.st.late.length);
  return <section class="sec"><div class="row"><div class="grow"><h2 class="h2">خطة الدروس</h2></div><button class="btn alt sm press" onClick={() => go('plan')}>فتح الخطة</button></div>
    {late.map(({ c, st }) => <button key={c.id} role="alert" class="card press" style="background:var(--re-b);color:var(--re-f);text-align:start" onClick={() => go('plan', { classId: c.id })}><b>⚠ {clsLbl(c.name)}: متأخر {st.late.length} {st.late.length > 2 ? 'دروس' : st.late.length === 2 ? 'درسان' : 'درس'}</b><span style="font-size:14px">أقدمها: {st.late[0].title}</span></button>)}
    {late.length === 0 && <div class="card"><span class="muted" style="margin:0">لا تأخر في خطتك حتى اليوم 👍</span></div>}
    <div class="pchips">{rows.map(({ c, st }) => <button key={c.id} class="pchip press" onClick={() => go('plan', { classId: c.id })} aria-label={clsLbl(c.name) + ': أُنجز ' + st.done + ' من ' + st.total}><span class="pn">{clsLbl(c.name)}</span><span class="pb"><i style={'width:' + Math.round(st.done / st.total * 100) + '%'} /></span><span class="pc"><bdi>{st.done}</bdi> من <bdi>{st.total}</bdi></span></button>)}</div></section>;
}
function PlanScreen({ go, notify, settings, classId }) {
  const classes = useClasses(); const plans = settings.plans || {}; const [cid, setCid] = useState(classId || null); const id = cid || (classes[0] && classes[0].id);
  const plan = (id && plans[id]) || { termStart: null, lessons: [] }; const today = todayISO(); const st = planStats(plan, today);
  const [imp, setImp] = useState(null); const [busy, setBusy] = useState(false); const [nt, setNt] = useState(''); const xl = useRef(); const pf = useRef();
  const save = (p) => setSetting('plans', { ...plans, [id]: p });
  const upd = (lid, o) => save({ ...plan, lessons: plan.lessons.map((l) => (l.id === lid ? { ...l, ...o } : l)) });
  async function onFile(e, pdf) { const f = e.target.files[0]; e.target.value = ''; if (!f) return; setBusy(true); try { const rows = pdf ? await parsePlanPdf(f) : parsePlanXlsx(await f.arrayBuffer()); if (!rows.length) { notify('لم أجد دروسًا في الملف'); return; } setImp(rows); } catch (err) { notify(pdf ? 'تعذّرت قراءة الـPDF (يحتاج اتصالًا بالإنترنت). جرّب ملف Excel' : 'تعذّرت قراءة الملف'); } finally { setBusy(false); } }
  const add = () => { const t = nt.trim(); if (!t) return; save({ ...plan, lessons: [...plan.lessons, { id: Date.now(), title: t, week: null, date: null, tool: null, done: false }] }); setNt(''); };
  if (!classes.length) return <><Top title="خطة الدروس" sub="تقدّمك في المنهج" back={() => go('today')} /><div class="body"><div class="card"><p class="muted" style="margin:0">أضف شعبة أولًا من تبويب «الصفوف».</p></div></div></>;
  const usesWeek = plan.lessons.some((l) => l.week && !l.date);
  return <><Top title="خطة الدروس" sub="تقدّمك في المنهج" back={() => go('today')} />
    <div class="body">
      <label class="row" style="gap:10px"><span class="grow" style="font-weight:800">الشعبة</span><select aria-label="الشعبة" value={String(id)} onChange={(e) => setCid(+e.target.value)}>{classes.map((c) => <option key={c.id} value={c.id}>{clsLbl(c.name)}</option>)}</select></label>
      <input ref={xl} type="file" accept=".xlsx,.xls,.csv" hidden onChange={(e) => onFile(e, false)} /><input ref={pf} type="file" accept="application/pdf" hidden onChange={(e) => onFile(e, true)} />
      <div style="display:flex;gap:8px"><button class="btn alt sm press grow" disabled={busy} onClick={() => xl.current.click()}><Icon d={P.down} size={20} /><span>استيراد من Excel</span></button><button class="btn alt sm press grow" disabled={busy} onClick={() => pf.current.click()}><Icon d={P.down} size={20} /><span>{busy ? 'جارٍ القراءة…' : 'استيراد من PDF'}</span></button></div>
      {plan.lessons.length > 0 && <section class="card" style="gap:6px"><div style="font-weight:800">{st.done} من {st.total} نُفِّذ</div><div class="pickbar" aria-hidden="true"><i style={'width:' + Math.round(100 * st.done / Math.max(1, st.total)) + '%'} /></div>
        {st.late.length > 0 ? <div style="color:var(--re-f);font-weight:800">⚠ متأخر {st.late.length} من دروسك عن موعده</div> : <div class="muted" style="margin:0">لا تأخر حتى اليوم</div>}</section>}
      {usesWeek && <label class="row" style="gap:10px"><span class="grow" style="font-weight:700">بداية الأسبوع 1</span><input type="date" aria-label="تاريخ بداية الأسبوع الأول" value={plan.termStart || ''} onInput={(e) => save({ ...plan, termStart: e.target.value || null })} /></label>}
      {plan.lessons.length === 0 && <div class="card"><p class="muted" style="margin:0">لا خطة لهذه الشعبة بعد. استورد خطتك من Excel أو PDF، أو أضف الدروس يدويًا بالأسفل. يلزم عمود لعنوان الدرس، وأعمدة اختيارية للتاريخ أو الأسبوع وأداة التقويم.</p></div>}
      {plan.lessons.map((l) => { const due = dueOf(l, plan.termStart); const late = !l.done && due && due < today;
        return <div key={l.id} class="card" style={'gap:6px;padding:10px 12px;' + (late ? 'border:2px solid var(--re-f)' : l.done ? 'opacity:.7' : '')}>
          <div class="row" style="gap:10px"><button class={'tag press' + (l.done ? ' on p' : '')} aria-pressed={l.done} aria-label={'تنفيذ ' + l.title} onClick={() => upd(l.id, { done: !l.done, doneDate: !l.done ? today : null })} style="min-width:44px;justify-content:center">{l.done ? '✓' : ''}</button>
            <div class="grow" style="font-weight:800">{l.title}</div><button class="iconbtn press" aria-label="حذف الدرس" onClick={() => save({ ...plan, lessons: plan.lessons.filter((x) => x.id !== l.id) })}>×</button></div>
          <div style="display:flex;gap:6px;flex-wrap:wrap;font-size:13px">{due && <span class={'chip ' + (late ? 'k-re' : 'k-su')}>{late ? 'متأخر · ' : ''}{l.date ? due : 'أسبوع ' + l.week + ' · ' + due}</span>}{l.done && l.doneDate && <span class="chip k-ma">نُفِّذ {l.doneDate}</span>}
            {l.tool && <button class={'tag press' + (l.toolDone ? ' on p' : '')} style="min-height:30px;font-size:12px" aria-pressed={!!l.toolDone} onClick={() => upd(l.id, { toolDone: !l.toolDone })}>{l.toolDone ? '✓ ' : ''}تقويم: {l.tool}</button>}</div></div>; })}
      <div class="row" style="gap:8px"><label class="field grow"><input aria-label="درس جديد" placeholder="أضف درسًا" value={nt} onInput={(e) => setNt(e.target.value)} onKeyDown={(e) => e.key === 'Enter' && add()} /></label><button class="btn sm press" onClick={add}>إضافة</button></div>
      {plan.lessons.length > 0 && <button class="btn alt sm press" style="color:var(--re-f)" onClick={() => { if (confirm('حذف خطة هذه الشعبة؟')) save({ termStart: null, lessons: [] }); }}>حذف الخطة</button>}
    </div>
    {imp && <PlanImport rows={imp} classes={classes} plans={plans} cur={id} close={() => setImp(null)} notify={notify} />}</>;
}
function PlanImport({ rows, classes, plans, cur, close, notify }) {
  const [rs, setRs] = useState(rows); const curKey = classKey((classes.find((c) => c.id === cur) || {}).name || '');
  const [sel, setSel] = useState(() => classes.filter((c) => c.id === cur || (curKey && classKey(c.name) && classKey(c.name).split('/')[0] === curKey.split('/')[0])).map((c) => c.id));
  const hasWeek = rs.some((r) => r.week && !r.date); const [ts, setTs] = useState('');
  async function apply() { const np = { ...plans }; sel.forEach((cid) => { const old = (plans[cid] || {}).lessons || []; np[cid] = { termStart: ts || (plans[cid] || {}).termStart || null, lessons: rs.map((r, i) => { const o = old.find((x) => x.title === r.title); return { id: Date.now() + i, ...r, done: o ? o.done : false, doneDate: o ? o.doneDate : null, toolDone: o ? o.toolDone : false }; }) }; }); await setSetting('plans', np); notify('استُوردت ' + rs.length + ' درسًا إلى ' + sel.length + ' شعبة'); close(); }
  return <Sheet onClose={close}><h2 class="h2">مراجعة الخطة المستوردة</h2>
    <div class="muted" style="margin:0">{rs.length} درسًا. احذف ما لا يلزم بالضغط على ×. ما نُفِّذ سابقًا من الدروس نفسها يبقى منفّذًا.</div>
    <div style="max-height:34vh;overflow:auto;display:flex;flex-direction:column;gap:4px">{rs.map((r, i) => <div key={i} class="row" style="gap:8px;font-size:14px"><span class="grow">{r.title}{r.week && !r.date ? ' · أسبوع ' + r.week : ''}{r.date ? ' · ' + r.date : ''}{r.tool ? ' · ' + r.tool : ''}</span><button class="iconbtn press" aria-label="حذف" onClick={() => setRs(rs.filter((_, j) => j !== i))}>×</button></div>)}</div>
    {hasWeek && <label class="row" style="gap:10px"><span class="grow" style="font-weight:700">بداية الأسبوع 1</span><input type="date" aria-label="بداية الأسبوع الأول" value={ts} onInput={(e) => setTs(e.target.value)} /></label>}
    <div style="font-weight:800">تطبيق على الشعب</div><div style="display:flex;gap:6px;flex-wrap:wrap">{classes.map((c) => <button key={c.id} class={'tag press' + (sel.includes(c.id) ? ' on p' : '')} aria-pressed={sel.includes(c.id)} onClick={() => setSel(sel.includes(c.id) ? sel.filter((x) => x !== c.id) : [...sel, c.id])}>{clsLbl(c.name)}</button>)}</div>
    <button class="btn press" disabled={!rs.length || !sel.length} onClick={apply}>اعتماد الخطة</button></Sheet>;
}
function TodayPlan({ go, settings, classes }) {
  const [now, setNow] = useState(() => new Date()); useEffect(() => { const t = setInterval(() => setNow(new Date()), 20000); return () => clearInterval(t); }, []);
  const lessons = todayLessons(settings, classes); const m = now.getHours() * 60 + now.getMinutes(); const am = settings.alertMin == null ? 5 : settings.alertMin;
  const st = (l) => (m >= toMin(l.e) ? 'done' : m >= toMin(l.s) ? 'now' : 'next'); const nextIdx = lessons.findIndex((l) => st(l) !== 'done');
  const mins = (l) => toMin(l.s) - m;
  const lbl = (l, i) => { const k = st(l); if (k === 'done') return 'انتهت'; if (k === 'now') return 'جارية الآن'; const d = mins(l); return i === nextIdx ? 'تبدأ بعد ' + (d >= 60 ? Math.floor(d / 60) + ' س و' + (d % 60) + ' د' : d + ' دقيقة') : 'تبدأ ' + l.s; };
  const soon = nextIdx >= 0 && st(lessons[nextIdx]) === 'next' && mins(lessons[nextIdx]) <= Math.max(am, 5);
  return <section class="sec"><div class="row"><div class="grow"><h2 class="h2">حصص اليوم</h2><div class="muted">من جدولك الدراسي</div></div><button class="btn alt sm press" onClick={() => go('timetable')}>الجدول</button></div>
    {soon && <div class="card" role="alert" style="background:var(--okb,var(--selbg));font-weight:800">⏰ حصة {clsLbl(lessons[nextIdx].c.name)} تبدأ بعد {mins(lessons[nextIdx])} دقيقة</div>}
    {lessons.length === 0 ? <div class="card"><span class="muted" style="margin:0">{new Date().getDay() > 4 ? 'اليوم إجازة.' : 'لم تضف حصصًا لهذا اليوم بعد.'}</span><button class="btn alt sm press" onClick={() => go('timetable')}>ضبط الجدول الدراسي</button></div>
      : lessons.map((l, i) => { const k = st(l); return <button key={l.n} class="card row-card press" style={k === 'done' ? 'opacity:.55' : k === 'now' ? 'outline:2px solid var(--acc,var(--pr))' : ''} onClick={() => go('session', { classId: l.c.id, period: l.n })}>
        <div class="grow"><div class="rn">{clsLbl(l.c.name)} · الحصة {l.n}</div><div class="muted">{l.s} – {l.e}</div></div><span class={'chip ' + (k === 'now' ? 'k-ma' : k === 'next' && i === nextIdx ? 'k-en' : 'k-su')}>{lbl(l, i)}</span></button>; })}
  </section>;
}

function Session({ classId, period, go, notify, settings }) {
  const [gp, setGp] = useState(null);
  useEffect(() => { setGp(null); if (!classId || period) return; let off = false; guessPeriod(classId, settings).then((n) => { if (!off) setGp({ classId, n }); }); return () => { off = true; }; }, [classId, period]);
  const classes = useLive(async () => { const cs = (await db.classes.toArray()).sort(byName); for (const c of cs) c.n = await db.students.where('classId').equals(c.id).count(); return cs; }, [], []);
  if (!classId) return <>
    <Top title="الحصة" sub="اختر الشعبة" /><div class="body">
      {classes.length === 0 ? <div class="card"><p class="muted" style="margin:0">أضف شعبة أولًا من تبويب «الصفوف».</p><button class="btn press" onClick={() => go('classes')}>الذهاب إلى الصفوف</button></div>
        : <div class="cgrid">{classes.map((c) => <button key={c.id} class="ccard press" style={'--cc:' + colOf(c.id)} onClick={() => go('session', { classId: c.id })}><span class="cname">{clsLbl(c.name)}</span><span class="cn">{cnt(c.n)}</span><span class="go" aria-hidden="true"><Icon d={P.play} size={18} /></span></button>)}</div>}</div></>;
  const p0 = period || (gp && gp.classId === classId ? gp.n : null); if (!p0) return <Top compact title="" back={() => go('session')} />;
  return <SessionRun key={classId + '_' + p0} classId={classId} period0={p0} go={go} notify={notify} settings={settings} />;
}
const inTime = (t, m) => t && m >= toMin(t.s) && m < toMin(t.e);
// which period is this class in now? timetable first; without one: the clock, then today's last recorded period
async function guessPeriod(classId, settings) {
  const now = new Date(); const m = now.getHours() * 60 + now.getMinutes(); const times = settings.periodTimes || DEF_TIMES; const tt = settings.timetable || {};
  const ls = times.map((t, i) => ({ n: i + 1, ...t })).filter((t) => tt[now.getDay() + '-' + t.n] === classId);
  if (ls.length) {
    const cur = ls.find((t) => inTime(t, m)); if (cur) return cur.n;
    const nx = ls.find((t) => toMin(t.s) > m); const past = ls.filter((t) => toMin(t.e) <= m).pop();
    return nx && (!past || toMin(nx.s) - m <= 10) ? nx.n : past.n;
  }
  const k = times.findIndex((t) => inTime(t, m)); if (k >= 0 && now.getDay() <= 4) return k + 1;
  const ss = await db.sessions.where('classId').equals(classId).toArray(); const td = ss.filter((x) => x.date === todayISO()).map((x) => x.period);
  return td.length ? Math.max(...td) : 1;
}
const TOOLS = [['att', 'الحضور', P.check], ['tmr', 'المؤقّت', P.clock], ['pick', 'اختيار', P.shuf], ['grp', 'مجموعات', P.users], ['end', 'الختام', P.flag]];
const vib = () => { try { navigator.vibrate && navigator.vibrate([220, 120, 220]); } catch (e) {} };
const mmss = (t) => String(Math.floor(t / 60)).padStart(2, '0') + ':' + String(t % 60).padStart(2, '0');
const calm = () => window.matchMedia && window.matchMedia('(prefers-reduced-motion: reduce)').matches;

// today's lesson from the plan, always visible in the session: tap to mark it taught
function LessonBar({ classId, settings, upMeta, notify }) {
  const pl = (settings.plans || {})[classId]; if (!pl || !pl.lessons || !pl.lessons.length) return null; const today = todayISO();
  const doneToday = pl.lessons.filter((l) => l.done && l.doneDate === today).pop(); const nx = pl.lessons.find((l) => !l.done); const l = doneToday || nx; if (!l) return <div class="lbar"><span class="muted" style="margin:0">أنهيت كل دروس الخطة 🎉</span></div>;
  const due = dueOf(l, pl.termStart); const late = !l.done && due && due < today;
  const mark = async (v) => { await setSetting('plans', { ...settings.plans, [classId]: { ...pl, lessons: pl.lessons.map((x) => (x.id === l.id ? { ...x, done: v, doneDate: v ? today : null } : x)) } }); if (upMeta) upMeta(v ? { topic: l.title, done: 1 } : { done: 0 }); notify(v ? 'سُجّل «' + l.title + '» منفَّذًا' : 'أُلغي تنفيذ «' + l.title + '»'); };
  return <div class={'lbar' + (l.done ? ' ok' : late ? ' late' : '')}><div class="grow"><div class="lk">{l.done ? '✓ نُفِّذ اليوم' : late ? '⚠ درس متأخر' : 'درس اليوم'}</div><div class="lt">{l.title}</div>{l.tool && <div class="lk">تقويم: {l.tool}</div>}</div>
    <button class="btn sm press" onClick={() => mark(!l.done)}>{l.done ? 'تراجع' : 'تم'}</button></div>;
}
// The timer is kept by its end time, so it goes on while another tool or screen is open.
const tmrLoad = (id, sig) => { try { const o = JSON.parse(localStorage.getItem('mhTimer') || 'null'); return o && o.id === id && o.sig === sig ? o : null; } catch (e) { return null; } };
const tmrSave = (o) => { try { localStorage.setItem('mhTimer', JSON.stringify(o)); } catch (e) {} };
// moves a running timer to "now", passing over every phase that has ended
function tmrAt(phases, i, end) {
  let l = Math.ceil((end - Date.now()) / 1000);
  while (l <= 0 && i < phases.length - 1) { i++; end += phases[i].m * 60000; l = Math.ceil((end - Date.now()) / 1000); }
  return { i, end, rem: Math.max(0, l), run: l > 0 };
}
function Timer({ phases, onEdit, id, hidden, notify }) {
  const sig = JSON.stringify(phases);
  const [init] = useState(() => { const o = tmrLoad(id, sig); return !o ? { i: 0, rem: phases[0].m * 60, run: false } : o.run ? tmrAt(phases, o.i, o.end) : o; });
  const [i, setI] = useState(init.i); const [rem, setRem] = useState(init.rem); const [run, setRun] = useState(init.run); const [msg, setMsg] = useState('');
  const end = useRef(init.end || 0); const lock = useRef(null); const hid = useRef(hidden); hid.current = hidden;
  const keep = (o) => tmrSave({ id, sig, i, rem, run, end: end.current, ...o });
  useEffect(() => {
    if (!run) return;
    const t = setInterval(() => {
      const n = tmrAt(phases, i, end.current); end.current = n.end; setRem(n.rem);
      if (n.i !== i || !n.run) { vib(); const m = n.run ? 'انتهت مرحلة ' + phases[n.i - 1].n + '. بدأت مرحلة ' + phases[n.i].n : 'انتهى وقت الحصة'; setMsg(m); if (hid.current) notify(m); setI(n.i); setRun(n.run); tmrSave({ id, sig, ...n }); }
    }, 250);
    return () => clearInterval(t);
  }, [run, i]);
  useEffect(() => {
    if (run && navigator.wakeLock) navigator.wakeLock.request('screen').then((l) => { lock.current = l; }).catch(() => {});
    return () => { if (lock.current) { lock.current.release().catch(() => {}); lock.current = null; } };
  }, [run]);
  const ph = phases[i]; const total = ph.m * 60; const col = COL[i % COL.length];
  const r = 96, c = 2 * Math.PI * r;
  const goTo = (k, r = run) => { const x = phases[k].m * 60; end.current = Date.now() + x * 1000; setI(k); setRem(x); setRun(r); setMsg(''); keep({ i: k, rem: x, run: r, end: end.current }); };
  const reset = () => goTo(0, false);
  const toggle = () => { if (!run && rem <= 0) { goTo(0, true); return; } setMsg(''); end.current = Date.now() + rem * 1000; setRun(!run); keep({ run: !run, end: end.current }); };
  const all = phases.reduce((a, p) => a + p.m, 0);
  return <section class="card tmr" aria-label="مؤقّت مراحل الحصة">
    <div class="phases" role="group" aria-label="مراحل الحصة">{phases.map((p, k) => <button key={k} class={'phase press' + (k === i ? ' on' : '') + (k < i ? ' done' : '')} style={'--pc:' + COL[k % COL.length]} aria-pressed={k === i} onClick={() => goTo(k, false)}><span>{p.n}</span><b>{p.m} د</b></button>)}</div>
    <div class="tring" role="timer" aria-label={'المتبقي من مرحلة ' + ph.n + ' ' + mmss(rem)}>
      <svg viewBox="0 0 220 220" aria-hidden="true"><circle class="tk" cx="110" cy="110" r="106" fill="none" stroke-width="5" stroke-dasharray="1.5 9.6" /><circle cx="110" cy="110" r={r} fill="none" stroke="var(--ln)" stroke-width="14" /><circle cx="110" cy="110" r={r} fill="none" stroke={col} stroke-width="14" stroke-linecap="round" stroke-dasharray={c} stroke-dashoffset={c * (1 - rem / total)} transform="rotate(-90 110 110)" style="transition:stroke-dashoffset 300ms linear" /></svg>
      <div class="tin"><span class="tph">{ph.n}</span><b class="ttime">{mmss(rem)}</b></div>
    </div>
    <div class="live" role="status" aria-live="polite">{msg}</div>
    <div class="tctl">
      <button class="btn acc press grow" onClick={toggle}><Icon d={run ? P.pause : P.play} size={22} /><span>{run ? 'إيقاف مؤقت' : rem < total || i > 0 ? 'متابعة' : 'ابدأ'}</span></button>
      <button class="iconbtn press" style="width:56px;height:56px" aria-label="المرحلة التالية" disabled={i >= phases.length - 1} onClick={() => { goTo(i + 1); }}><Icon d={P.next} /></button>
      <button class="iconbtn press" style="width:56px;height:56px" aria-label="إعادة من البداية" onClick={reset}><Icon d={P.redo} /></button>
    </div>
    <div class="tfoot"><span class="muted" style="margin:0">مدة الحصة {all} دقيقة</span><button class="btn alt sm press" onClick={onEdit}>تعديل المراحل</button></div>
  </section>;
}

function PhasesSheet({ phases, close }) {
  const [ps, setPs] = useState(phases.map((p) => ({ ...p })));
  const upd = (k, f, v) => setPs(ps.map((p, j) => (j === k ? { ...p, [f]: v } : p)));
  const ok = ps.length > 0 && ps.every((p) => p.n.trim() && p.m >= 1 && p.m <= 90);
  return <Sheet onClose={close}><h2 class="h2">مراحل الحصة</h2>
    {ps.map((p, k) => <div class="row" key={k}><label class="field grow" style="min-height:52px"><input aria-label={'اسم المرحلة ' + (k + 1)} value={p.n} onInput={(e) => upd(k, 'n', e.target.value)} /></label>
      <label class="field" style="width:96px;min-height:52px;padding:0 10px"><input aria-label={'دقائق ' + p.n} type="number" inputmode="numeric" min="1" max="90" value={p.m} onInput={(e) => upd(k, 'm', +e.target.value)} style="text-align:center" /></label>
      <button class="iconbtn press" aria-label={'حذف ' + p.n} disabled={ps.length <= 1} onClick={() => setPs(ps.filter((_, j) => j !== k))}><Icon d={P.trash} size={20} /></button></div>)}
    <button class="btn alt sm press" disabled={ps.length >= 8} onClick={() => setPs([...ps, { n: 'مرحلة جديدة', m: 5 }])}>إضافة مرحلة</button>
    <button class="btn press" disabled={!ok} onClick={async () => { await setSetting('phases', ps.map((p) => ({ n: p.n.trim(), m: Math.round(p.m) }))); close(); }}>حفظ</button></Sheet>;
}

function Pick({ classId, students, status, rec }) {
  const key = 'picked_' + classId + '_' + todayISO();
  const [picked, setPicked] = useState([]); const [cur, setCur] = useState(null); const [spin, setSpin] = useState(null); const [done, setDone] = useState(false);
  useEffect(() => { getSetting(key, []).then(setPicked); }, [classId]);
  const pool = students.filter((s) => (status[s.id] || 0) !== 1);
  const left = pool.filter((s) => !picked.includes(s.id));
  async function go() {
    let base = picked; let cand = left;
    if (cand.length === 0) { base = []; cand = pool; }
    if (!cand.length) return;
    const ch = cand[Math.floor(Math.random() * cand.length)]; setDone(false);
    const fin = async () => { setSpin(null); setCur(ch); setDone(false); const np = [...base, ch.id]; setPicked(np); await setSetting(key, np); };
    if (calm()) { fin(); return; }
    let n = 0; const t = setInterval(() => { setSpin(pool[Math.floor(Math.random() * pool.length)]); n++; if (n >= 11) { clearInterval(t); fin(); } }, 80);
  }
  const shown = spin || cur;
  return <section class="card pickc" aria-label="اختيار طالب">
    <div class="muted" style="margin:0">دور الصف الحالي: {Math.min(picked.length, pool.length)} من {pool.length} طالبًا حاضرًا</div>
    <div class="pickbar" aria-hidden="true"><i style={'width:' + (pool.length ? Math.min(100, Math.round(picked.length / pool.length * 100)) : 0) + '%'} /></div>
    <div class={'pickname' + (spin ? ' spin' : '')} role="status" aria-live="polite">{shown ? <><Avatar name={shown.name} id={shown.id} size={84} /><b>{shown.name}</b></> : <span class="muted" style="margin:0">اضغط «اختر طالبًا»</span>}</div>
    <button class="btn acc press" disabled={pool.length === 0 || !!spin} onClick={go}><Icon d={P.shuf} size={22} /><span>{left.length === 0 && picked.length ? 'ابدأ دورًا جديدًا' : 'اختر طالبًا'}</span></button>
    {cur && !spin && <div class="seg" style="grid-template-columns:1fr 1fr" role="group" aria-label={'تقييم مشاركة ' + cur.name}>
      <button class="press" style={done === 'p' ? 'background:var(--ma-b);color:var(--ma-f);border-color:var(--ma-f)' : ''} aria-pressed={done === 'p'} onClick={() => { rec(cur.id, 'p', 'مشاركة إيجابية', 'pick'); setDone('p'); }}>{done === 'p' ? '✓ ' : ''}مشاركة إيجابية</button>
      <button class="press" style={done === 'n' ? 'background:var(--re-b);color:var(--re-f);border-color:var(--re-f)' : ''} aria-pressed={done === 'n'} onClick={() => { rec(cur.id, 'n', 'مشاركة غير إيجابية', 'pick'); setDone('n'); }}>{done === 'n' ? '✓ ' : ''}مشاركة غير إيجابية</button></div>}
    {cur && !spin && done && <div class="muted" style="margin:0;font-size:13px;text-align:center">سُجّلت في سجل {cur.name.split(' ')[0]}. الضغط مجددًا يسجّل مشاركة أخرى.</div>}
    <div class="muted" style="margin:0;font-size:13px">لا يتكرر الاختيار حتى يأخذ كل حاضر دوره. الغائبون مستثنون.</div>
  </section>;
}

/* ---------------- Board display: names and roles only, large, for the class to read (no levels or marks) ---------------- */
function Board({ onClose, title, groups }) {
  useEffect(() => { const k = (e) => e.key === 'Escape' && onClose(); window.addEventListener('keydown', k); return () => window.removeEventListener('keydown', k); }, []);
  const many = groups.length > 4;
  return <div class="board" role="dialog" aria-label={'عرض على السبورة: ' + title}><button class="bx press" onClick={onClose} aria-label="إغلاق">✕</button><h2 class="bt">{title}</h2>
    <div class={'bg' + (many ? ' many' : '')}>{groups.map((m, i) => <div key={i} class="bc"><div class="bh">المجموعة {i + 1}</div>{m.map((x, j) => <div key={j} class="bn"><span>{x.name}</span>{x.role && x.role !== 'عضو' && <small>{x.role}</small>}</div>)}</div>)}</div></div>;
}
/* ---------------- Balanced groups ---------------- */
const ROLES = ['قائد المجموعة', 'المقرِّر', 'المتحدّث', 'مراقب الوقت', 'مسؤول الأدوات'];
function perms(a) { if (a.length <= 1) return [a]; const out = []; a.forEach((x, i) => perms(a.slice(0, i).concat(a.slice(i + 1))).forEach((p) => out.push([x].concat(p)))); return out; }
function giveRoles(members, last) { // members sorted strongest first; returns roles aligned with members
  const n = members.length; const roles = ROLES.slice(0, n); while (roles.length < n) roles.push('عضو');
  if (n > 7) return roles; let best = null, bc = Infinity;
  perms(roles.map((_, i) => i)).forEach((pm) => { // pm[i] = role index for member i
    let c = 0; pm.forEach((ri, i) => { const r = roles[ri]; if (last[members[i].id] === r) c += 10; if (r === ROLES[0]) c += i * 1.5; if (r === ROLES[2]) c += i * 0.4; });
    if (c < bc) { bc = c; best = pm; }
  });
  return members.map((_, i) => roles[best[i]]);
}
function Groups({ classId, students, status, th, notify, rec }) {
  const day = 'groups_' + classId + '_' + todayISO(); const lastKey = 'lastRoles_' + classId;
  const [size, setSize] = useState(4); const [gs, setGs] = useState(null); const [sel, setSel] = useState(null); const [board, setBoard] = useState(false);
  const lv = useLive(async () => { const ass = await db.assessments.where('classId').equals(classId).toArray(); const sc = ass.length ? await db.scores.where('assessmentId').anyOf(ass.map((x) => x.id)).toArray() : []; const mx = {}; ass.forEach((x) => { mx[x.id] = x.max; }); const by = {}; sc.forEach((x) => { (by[x.studentId] = by[x.studentId] || []).push((x.score / mx[x.assessmentId]) * 100); }); return by; }, [classId], {});
  useEffect(() => { getSetting(day, null).then((v) => { if (v) { setGs(v.groups); setSize(v.size || 4); } }); }, [classId]);
  const info = (id) => { const p = lv[id]; const c = p && p.length ? classify(p, th) : null; return c ? { m: c.mean, k: c.k } : { m: null, k: null }; };
  const byId = Object.fromEntries(students.map((x) => [x.id, x]));
  const pool = students.filter((x) => (status[x.id] || 0) !== 1);
  const rated = pool.map((x) => info(x.id).m).filter((m) => m != null).sort((a, b) => a - b); const mid = rated.length ? rated[Math.floor(rated.length / 2)] : 60;
  const score = (id) => { const m = info(id).m; return m == null ? mid : m; };
  async function store(g, sz) { setGs(g); await setSetting(day, { groups: g, size: sz }); }
  async function make() {
    if (pool.length < 2) { notify('لا يكفي عدد الحاضرين'); return; }
    const last = await getSetting(lastKey, {}); const G = Math.max(2, Math.ceil(pool.length / size));
    const order = pool.map((x) => ({ x, v: score(x.id) + (Math.random() * 6 - 3) })).sort((a, b) => b.v - a.v).map((o) => o.x);
    const bins = Array.from({ length: G }, () => []);
    order.forEach((x, i) => { const r = Math.floor(i / G), c = i % G; bins[r % 2 === 0 ? c : G - 1 - c].push(x); });
    const g = bins.map((m) => { m.sort((a, b) => score(b.id) - score(a.id)); const rl = giveRoles(m, last); return m.map((x, i) => ({ id: x.id, role: rl[i] })); });
    (gs || []).forEach((m) => m.forEach((e) => { if (e.ok) rec(e.id, null, '', 'grp', true); }));
    setSel(null); await store(g, size);
  }
  function tap(gi, mi) {
    if (!sel) { setSel([gi, mi]); return; }
    if (sel[0] === gi && sel[1] === mi) { setSel(null); return; }
    const g = gs.map((m) => m.map((e) => ({ ...e }))); const a = g[sel[0]][sel[1]], b = g[gi][mi]; if (a.ok) rec(a.id, null, '', 'grp', true); if (b.ok) rec(b.id, null, '', 'grp', true); const t = a.id; a.id = b.id; b.id = t; a.ok = 0; b.ok = 0; setSel(null); store(g, size);
  }
  function rate(gi, mi, v) {
    const g = gs.map((m) => m.map((e) => ({ ...e }))); const e = g[gi][mi]; e.ok = e.ok === v ? 0 : v;
    rec(e.id, e.ok === 1 ? 'p' : e.ok === 2 ? 'n' : null, e.ok === 1 ? 'قام بدوره في المجموعة' : 'لم يقم بدوره في المجموعة', 'grp', true); store(g, size);
  }
  async function approve() { const last = await getSetting(lastKey, {}); gs.forEach((m) => m.forEach((e) => { last[e.id] = e.role; })); await setSetting(lastKey, last); notify('اعتُمدت الأدوار، ولن تتكرر لنفس الطالب في التشكيل القادم'); }
  const present = (id) => byId[id] && (status[id] || 0) !== 1;
  const unrated = pool.filter((x) => info(x.id).m == null).length;
  return <section class="card grpc" aria-label="مجموعات متوازنة">
    <div class="muted" style="margin:0">{pool.length} طالبًا حاضرًا{unrated > 0 && pool.length > 0 ? '، منهم ' + unrated + ' بلا درجات يُعاملون كمتوسطي المستوى' : ''}</div>
    <div class="muted" style="margin:0;font-weight:700">عدد الطلاب في المجموعة</div>
    <div class="seg" role="group" aria-label="حجم المجموعة">{[3, 4, 5].map((n) => <button key={n} class="press" aria-pressed={size === n} onClick={() => setSize(n)}>{n}</button>)}</div>
    <button class="btn acc press" disabled={pool.length < 2} onClick={make}><Icon d={P.shuf} size={22} /><span>{gs ? 'أعد التشكيل' : 'كوِّن المجموعات'}</span></button>
    {gs && <>
      <div class="muted" style="margin:0;font-size:13px">اضغط اسم طالب ثم اسم آخر لتبديلهما بين المجموعات. قيِّم قيام كل طالب بدوره، ويُحفظ التقييم في سجله.</div>
      {gs.map((m, gi) => { const mem = m.filter((e) => present(e.id)); const av = mem.length ? Math.round(mem.reduce((a, e) => a + score(e.id), 0) / mem.length) : null;
        return <div class="grp" key={gi}><div class="row"><b class="grow">المجموعة {gi + 1}</b>{av != null && <span class="chip k-en">متوسط المستوى {av}%</span>}</div>
          {m.map((e, mi) => { const st = byId[e.id]; if (!st) return null; const k = info(e.id).k; const on = sel && sel[0] === gi && sel[1] === mi; const ab = (status[e.id] || 0) === 1;
            return <div key={e.id} class="gm"><button class={'grow-r press' + (on ? ' on' : '')} aria-pressed={on} onClick={() => tap(gi, mi)} style={ab ? 'opacity:.5' : ''}><Avatar name={st.name} id={st.id} size={34} /><span class="grow nm">{st.name}</span>{k && <span class={'chip ' + KIND[k][1]}>{KIND[k][0]}</span>}<span class="role">{e.role}</span></button>
              {!ab && <div class="seg rt" style="grid-template-columns:1fr 1fr" role="group" aria-label={'تقييم دور ' + st.name}>
                <button class="press" style={e.ok === 1 ? 'background:var(--ma-b);color:var(--ma-f);border-color:var(--ma-f)' : ''} aria-pressed={e.ok === 1} onClick={() => rate(gi, mi, 1)}>{e.ok === 1 ? '✓ ' : ''}قام بدوره</button>
                <button class="press" style={e.ok === 2 ? 'background:var(--re-b);color:var(--re-f);border-color:var(--re-f)' : ''} aria-pressed={e.ok === 2} onClick={() => rate(gi, mi, 2)}>{e.ok === 2 ? '✓ ' : ''}لم يقم بدوره</button></div>}</div>; })}
        </div>; })}
      <button class="btn alt press" onClick={approve}>اعتماد الأدوار لهذه الحصة</button>
      <button class="btn alt press" onClick={() => setBoard(true)}>عرض المجموعات على السبورة</button>
    </>}
    {board && gs && <Board onClose={() => setBoard(false)} title="المجموعات" groups={gs.map((m) => m.filter((e) => present(e.id) && byId[e.id]).map((e) => ({ name: short(byId[e.id].name), role: e.role })))} />}
    <div class="muted" style="margin:0;font-size:13px">توزيع متعرّج حسب مستوى كل طالب فتتقارب متوسطات المجموعات. القائد من أقوى أعضاء المجموعة، والأدوار تتبدّل عن آخر تشكيل معتمد.</div>
  </section>;
}

function Quick({ students, status, qs, setQs, qi, setQi }) {
  const q = qs[qi]; const pool = students.filter((s) => (status[s.id] || 0) !== 1);
  const setR = (id, v) => { const r = { ...q.r }; if (r[id] === v) delete r[id]; else r[id] = v; setQs(qs.map((x, j) => (j === qi ? { ...x, r } : x))); };
  const ans = pool.filter((s) => q.r[s.id]); const okc = ans.filter((s) => q.r[s.id] === 1).length; const pct = ans.length ? Math.round(okc / ans.length * 100) : null;
  const wrong = ans.filter((s) => q.r[s.id] === 2);
  const verdict = pct == null ? '' : pct >= 80 ? 'فهم جيد. تابع' : pct >= 50 ? 'يحتاج مراجعة سريعة' : 'أعد الشرح';
  const vk = pct == null ? '' : pct >= 80 ? 'k-ma' : pct >= 50 ? 'k-su' : 'k-re';
  return <section class="card" aria-label="التقويم السريع">
    <div class="qtabs" role="group" aria-label="الأسئلة">{qs.map((x, j) => <button key={j} class={'phase press' + (j === qi ? ' on' : '')} style="--pc:var(--pr)" aria-pressed={j === qi} onClick={() => setQi(j)}><span>سؤال {j + 1}</span></button>)}
      <button class="phase press" style="--pc:var(--pr)" disabled={qs.length >= 10} onClick={() => { setQs([...qs, { q: '', r: {} }]); setQi(qs.length); }}><span>+ سؤال</span></button></div>
    <label class="field"><input aria-label="نص السؤال (اختياري)" placeholder="نص السؤال (اختياري)" value={q.q} onInput={(e) => setQs(qs.map((x, j) => (j === qi ? { ...x, q: e.target.value } : x)))} /></label>
    {pct != null && <div class="qsum" role="status"><b>{pct}%</b><span>أجابوا صوابًا ({okc} من {ans.length})</span><span class={'chip ' + vk}>{verdict}</span></div>}
    {pool.length === 0 ? <p class="muted" style="margin:0">لا طلاب حاضرون.</p> : <div class="qlist">{pool.map((s) => { const v = q.r[s.id];
      return <div class="qrow" key={s.id}><Avatar name={s.name} id={s.id} size={40} /><span class="grow nm2">{short(s.name)}</span>
        <button class={'qb ok press' + (v === 1 ? ' on' : '')} aria-pressed={v === 1} aria-label={short(s.name) + ': إجابة صحيحة'} onClick={() => setR(s.id, 1)}><Icon d={P.check} size={22} sw={2.8} /></button>
        <button class={'qb no press' + (v === 2 ? ' on' : '')} aria-pressed={v === 2} aria-label={short(s.name) + ': إجابة خاطئة'} onClick={() => setR(s.id, 2)}><Icon d={P.x} size={22} sw={2.8} /></button></div>; })}</div>}
    {wrong.length > 0 && <div><div style="font-size:14px;font-weight:800;margin-bottom:6px">يحتاجون دعمًا في هذا السؤال</div><div style="display:flex;gap:6px;flex-wrap:wrap">{wrong.map((s) => <span key={s.id} class="chip k-re">{short(s.name)}</span>)}</div></div>}
  </section>;
}

/* ---------------- Follow-ups, last lesson, missing marks, seating ---------------- */
const dayLbl = (iso) => new Date(iso + 'T00:00').toLocaleDateString('ar-OM-u-nu-latn', { weekday: 'long', day: 'numeric', month: 'long' });
const DONE_LBL = { 1: 'نُفِّذ كاملًا', 2: 'نُفِّذ جزئيًا', 3: 'لم يُنفَّذ' };
const FCHIPS = ['أعد اختباره', 'تواصل مع ولي أمره', 'راجع دفتره', 'اسأله في الدرس الماضي'];
const someNames = (a, n = 6) => a.slice(0, n).map((x) => short(x.name)).join('، ') + (a.length > n ? ' و' + (a.length - n) + ' غيرهم' : '');
const doneFollow = (x) => db.follow.update(x.id, x.done ? { done: 0, doneDate: null } : { done: 1, doneDate: todayISO() });
function FollowRow({ x, name, sub, onName }) {
  return <div class={'fl' + (x.done ? ' dn' : '')}><button class="grow flt" disabled={!onName} onClick={onName}>{name && <b>{name}</b>}<span>{x.text}</span>{sub && <small>{sub}</small>}</button>
    <button class="btn alt sm press" onClick={() => doneFollow(x)}>{x.done ? 'تراجع' : 'تم'}</button></div>;
}
function FollowSheet({ students, sid0, sess, close, notify }) {
  const [sid, setSid] = useState(sid0); const [t, setT] = useState('');
  const add = async () => { const v = t.trim(); if (!v || !sid) return; await db.follow.add({ studentId: sid, text: v, date: todayISO(), done: 0, sess: sess || null }); notify(sess ? 'ستظهر في الحصة التالية' : 'أُضيفت المتابعة'); close(); };
  return <Sheet onClose={close}><h2 class="h2">متابعة جديدة</h2>
    {students.length > 1 && <label class="row" style="gap:10px"><span style="font-weight:700">الطالب</span><select class="grow" style="min-width:0" aria-label="الطالب" value={String(sid)} onChange={(e) => setSid(+e.target.value)}>{students.map((s) => <option key={s.id} value={s.id}>{s.name}</option>)}</select></label>}
    <label class="field"><input aria-label="نص المتابعة" placeholder="ماذا تريد أن تتذكر؟" value={t} onInput={(e) => setT(e.target.value)} /></label>
    <div style="display:flex;gap:6px;flex-wrap:wrap">{FCHIPS.map((c) => <button key={c} class="tag press" onClick={() => setT(c)}>{c}</button>)}</div>
    <button class="btn press" disabled={!t.trim()} onClick={add}>إضافة</button></Sheet>;
}
function TodayFollow({ go }) {
  const [all, setAll] = useState(false);
  const rows = useLive(async () => { const td = todayISO(); const fs = (await db.follow.toArray()).filter((x) => !x.done || x.doneDate === td); const cl = Object.fromEntries((await db.classes.toArray()).map((c) => [c.id, c.name])); const out = [];
    for (const x of fs) { const st = await db.students.get(x.studentId); if (st) out.push({ x, st, cls: cl[st.classId] }); } return out.sort((a, b) => (a.x.done || 0) - (b.x.done || 0) || a.x.id - b.x.id); }, [], []);
  if (!rows.length) return null; const vis = all ? rows : rows.slice(0, 4);
  return <section class="sec"><div><h2 class="h2">متابعات مفتوحة</h2><div class="muted">ما نويت أن تفعله ولم تضغط «تم» عليه</div></div>
    <div class="card" style="gap:4px">{vis.map(({ x, st, cls }) => <FollowRow key={x.id} x={x} name={short(st.name)} sub={clsLbl(cls) + ' · ' + dayLbl(x.date)} onName={() => go('student', { id: st.id, back: 'today' })} />)}
      {rows.length > vis.length && <button class="btn alt sm press" onClick={() => setAll(true)}>عرض الكل ({rows.length})</button>}</div></section>;
}
// students without a mark in an assessment that already has marks (exempted ones are left out)
function missingOf(ass, students, by, ex) {
  return ass.filter((a) => students.some((s) => by[s.id + '|' + a.id] != null)).map((a) => ({ a, miss: students.filter((s) => by[s.id + '|' + a.id] == null && !ex[a.id + '|' + s.id]), exm: students.filter((s) => by[s.id + '|' + a.id] == null && ex[a.id + '|' + s.id]) })).filter((x) => x.miss.length || x.exm.length);
}
function MissingSheet({ data, ex, close, notify }) {
  const rows = missingOf(data.ass, data.students, data.by, ex); const set = (a, s, v) => { const n = { ...ex }; if (v) n[a.id + '|' + s.id] = 1; else delete n[a.id + '|' + s.id]; return setSetting('exempt', n); };
  const text = rows.filter((r) => r.miss.length).map((r) => r.a.title + ':\n' + r.miss.map((s) => '- ' + s.name).join('\n')).join('\n\n');
  return <Sheet onClose={close}><h2 class="h2">من لم يختبر</h2>
    {rows.length === 0 ? <p class="muted" style="margin:0">لكل طالب درجة في كل تقويم أدخلت درجاته.</p> : <>
      <div class="muted" style="margin:0">طلاب بلا درجة في تقويم أُدخلت درجاته. يذكّرك التطبيق بهم في الحصة، و«لا يلزمه» يوقف التذكير بالطالب.</div>
      {rows.map(({ a, miss, exm }) => <div key={a.id} class="card" style="gap:4px;padding:12px"><b>{a.title} · {miss.length}</b>
        {miss.map((s) => <div key={s.id} class="fl"><span class="grow" style="font-weight:700">{s.name}</span><button class="btn alt sm press" onClick={() => set(a, s, 1)}>لا يلزمه</button></div>)}
        {exm.map((s) => <div key={s.id} class="fl dn"><span class="grow">{s.name}</span><button class="btn alt sm press" onClick={() => set(a, s, 0)}>تراجع</button></div>)}</div>)}
      {text && <button class="btn press" onClick={async () => { try { await navigator.clipboard.writeText(text); notify('نُسخت القائمة'); } catch (e) { notify('تعذّر النسخ'); } }}>نسخ القائمة</button>}</>}</Sheet>;
}
// shown above the attendance grid: where the last lesson stopped, follow-ups that are due, and who still has no mark
function BeforeCard({ classId, date, period, students, status, ex }) {
  const [open, setOpen] = useState(true); const key = date + '|' + p2(period);
  const last = useLive(async () => { const ss = (await db.sessions.where('classId').equals(classId).toArray()).map((s) => ({ ...s, k: s.date + '|' + p2(s.period) })).filter((s) => s.k < key).sort((a, b) => (a.k < b.k ? 1 : -1)); if (!ss.length) return null;
    const ab = (await db.attendance.where('sessionId').equals(ss[0].id).toArray()).filter((a) => a.status === 1).map((a) => a.studentId); return { s: ss[0], ab }; }, [classId, key], null);
  const ids = students.map((s) => s.id); const fs = useLive(async () => (ids.length ? await db.follow.where('studentId').anyOf(ids).toArray() : []), [ids.join()], []);
  const miss = useLive(async () => { const ass = await db.assessments.where('classId').equals(classId).toArray(); const by = {}; if (ass.length) (await db.scores.where('assessmentId').anyOf(ass.map((a) => a.id)).toArray()).forEach((x) => { by[x.studentId + '|' + x.assessmentId] = x.score; }); return { ass, by }; }, [classId], null);
  const byId = Object.fromEntries(students.map((s) => [s.id, s])); const absent = last ? last.ab.map((i) => byId[i]).filter(Boolean) : [];
  const due = fs.filter((x) => x.sess !== key && (!x.done || x.doneDate === date)); const left = due.filter((x) => !x.done).length;
  const ms = miss ? missingOf(miss.ass, students, miss.by, ex).map((r) => ({ a: r.a, m: r.miss.filter((s) => (status[s.id] || 0) !== 1) })).filter((r) => r.m.length) : [];
  const L = last && last.s; const hasLast = L && (L.topic || L.done || L.note || absent.length); if (!hasLast && !due.length && !ms.length) return null;
  return <section class="card bfr" aria-label="قبل أن تبدأ"><button class="bfh press" aria-expanded={open} onClick={() => setOpen(!open)}><b class="grow">قبل أن تبدأ</b>{!open && left > 0 && <span class="chip k-su">متابعات: {left}</span>}<span aria-hidden="true">{open ? '▴' : '▾'}</span></button>
    {open && <>
      {hasLast && <div class="bfs"><small>الحصة الماضية · {dayLbl(L.date)}</small>{(L.topic || L.done > 0) && <div><b>{L.topic || 'الدرس'}</b>{L.done > 0 && ' · ' + DONE_LBL[L.done]}</div>}{L.note && <div class="bfn">{L.note}</div>}{absent.length > 0 && <div>غاب عنها: {someNames(absent, 8)}</div>}</div>}
      {due.length > 0 && <div class="bfs"><small>متابعات</small>{due.map((x) => <FollowRow key={x.id} x={x} name={short((byId[x.studentId] || {}).name || '')} sub={(status[x.studentId] || 0) === 1 ? 'غائب اليوم' : null} />)}</div>}
      {ms.length > 0 && <div class="bfs"><small>حاضرون لم يختبروا بعد</small>{ms.map((r) => <div key={r.a.id}><b>{r.a.title}:</b> {someNames(r.m)}</div>)}</div>}</>}
  </section>;
}
// seating: two room layouts of 38 desks, drawn with the board at the top. A slot number is a fixed desk; blocks fill right to left, front to back.
// Each layout keeps its own arrangement: { type, rows: [38 ids], u: [38 ids] }
const SEATS_N = 38;
const LAYOUTS = {
  rows: { name: 'طولي', main: [{ t: 'اليمين', cols: 2, from: 0, n: 10 }, { t: 'المنتصف', cols: 3, from: 10, n: 18 }, { t: 'اليسار', cols: 2, from: 28, n: 10 }], back: [] },
  u: { name: 'حرف U', main: [{ t: 'اليمين', cols: 1, from: 0, n: 9 }, { t: 'المنتصف', cols: 2, from: 28, n: 10, face: true }, { t: 'اليسار', cols: 1, from: 19, n: 9 }], back: [{ t: 'الخلف: النصف الأيمن', cols: 5, from: 9, n: 5 }, { t: 'الخلف: النصف الأيسر', cols: 5, from: 14, n: 5 }] }
};
const lng = (n) => (short(n).split(' ').some((w) => w.length > 7) ? ' lng' : '');
const noSeats = () => Array(SEATS_N).fill(null);
function readSeats(v, students) {
  const have = new Set(students.map((s) => s.id)); const ok = (a) => noSeats().map((_, i) => (a && have.has(a[i]) ? a[i] : null));
  if (v && v.slots) { // first version: a free grid, front row first; keep every student in the same row and column when that desk exists
    const out = noSeats(); const rest = []; v.slots.forEach((id, i) => { if (!have.has(id)) return; const r = Math.floor(i / v.cols), c = i % v.cols; const k = c < 2 ? (r < 5 ? r * 2 + c : -1) : c < 5 ? (r < 6 ? 10 + r * 3 + c - 2 : -1) : (r < 5 ? 28 + r * 2 + c - 5 : -1); if (k >= 0 && !out[k]) out[k] = id; else rest.push(id); });
    rest.forEach((id) => { const i = out.indexOf(null); if (i >= 0) out[i] = id; }); return { type: 'rows', rows: out, u: noSeats() };
  }
  return { type: v && v.type === 'u' ? 'u' : 'rows', rows: ok(v && v.rows), u: ok(v && v.u) };
}
function Room({ type, cell, labels }) {
  const L = LAYOUTS[type]; const Block = (b) => <div key={b.from} class="rb" style={'flex:' + (type === 'u' && b.cols === 2 ? 2.2 : b.cols) + ' 1 0'}><div class="rbg" style={'grid-template-columns:repeat(' + b.cols + ',minmax(0,1fr))'}>{Array.from({ length: b.n }, (_, k) => cell(b.from + k, b.face ? (k % 2 === 0 ? '←' : '→') : ''))}</div>{labels && <small>{b.t}</small>}</div>;
  return <div class={'room ' + type}><div class="brd">السبورة</div><div class="rmain">{L.main.map(Block)}</div>{L.back.map(Block)}</div>;
}
function SeatGrid({ seat, students, render }) {
  const st = readSeats(seat, students); const slots = st[st.type]; if (!slots.some(Boolean)) return <div class="seats">{students.map(render)}</div>;
  const byId = Object.fromEntries(students.map((s) => [s.id, s])); const rest = students.filter((s) => !slots.includes(s.id));
  return <><Room type={st.type} cell={(i) => (slots[i] ? render(byId[slots[i]]) : <span key={'e' + i} class="noseat" aria-hidden="true" />)} />
    {rest.length > 0 && <><div class="muted" style="margin:0;font-size:13px">بلا مقعد محدد</div><div class="seats">{rest.map(render)}</div></>}</>;
}
function SeatSheet({ classId, students, seat, close }) {
  const [st, setSt] = useState(() => readSeats(seat, students)); const slots = st[st.type]; const [sel, setSel] = useState(() => slots.indexOf(null));
  const byId = Object.fromEntries(students.map((s) => [s.id, s])); const tray = students.filter((s) => !slots.includes(s.id)); const full = !slots.includes(null);
  const store = (n) => { setSt(n); setSetting('seats_' + classId, n); }; const put = (sl) => store({ ...st, [st.type]: sl });
  const nextEmpty = (sl, from) => { for (let k = 1; k <= sl.length; k++) { const i = (from + k + sl.length) % sl.length; if (sl[i] == null) return i; } return -1; };
  const tap = (i) => { if (sel === i) { setSel(slots[i] ? -1 : nextEmpty(slots, i)); return; } if (sel >= 0 && slots[sel]) { const sl = slots.slice(); const t = sl[i]; sl[i] = sl[sel]; sl[sel] = t; put(sl); setSel(-1); } else setSel(i); };
  const place = (id) => { const sl = slots.slice(); const i = sel >= 0 && sl[sel] == null ? sel : sl.indexOf(null); if (i < 0) return; sl[i] = id; put(sl); setSel(nextEmpty(sl, i)); };
  useEffect(() => { const el = tray.length && document.querySelector('.sc.cur'); if (el) el.scrollIntoView({ block: 'nearest' }); }, [sel, st.type]);
  const held = sel >= 0 && slots[sel] ? byId[slots[sel]] : null;
  return <Sheet onClose={close}><h2 class="h2">ترتيب المقاعد</h2>
    <div class="seg" style="grid-template-columns:1fr 1fr" role="group" aria-label="شكل الصف">{['rows', 'u'].map((t) => <button key={t} class="press" aria-pressed={st.type === t} onClick={() => { if (t === st.type) return; store({ ...st, type: t }); setSel(st[t].indexOf(null)); }}>{LAYOUTS[t].name}</button>)}</div>
    <div class="muted" style="margin:0;font-size:14px">{held ? 'اختر مقعدًا لنقل ' + short(held.name) + ' إليه، أو طالبًا آخر لتبديلهما.' : tray.length && full ? 'امتلأت المقاعد الـ' + SEATS_N + '. يظهر الباقون أسفل المخطط في الحصة.' : tray.length ? 'حدّد مقعدًا ثم اضغط اسم الطالب من القائمة أسفل المخطط، وينتقل التحديد إلى المقعد التالي وحده.' : 'لتبديل طالبين اضغط الأول ثم الثاني.'}</div>
    <Room type={st.type} labels cell={(i, arrow) => { const id = slots[i]; return <button key={i} class={'sc press' + (id ? ' on' : '') + (sel === i ? ' cur' : '')} aria-pressed={sel === i} aria-label={id ? byId[id].name : 'مقعد فارغ ' + (i + 1)} onClick={() => tap(i)}>{id ? <span class={lng(byId[id].name)}>{short(byId[id].name)}</span> : <span class="arw">{arrow}</span>}</button>; }} />
    {held && <button class="btn alt sm press" onClick={() => { const sl = slots.slice(); sl[sel] = null; put(sl); }}>إخلاء مقعد {short(held.name)}</button>}
    {tray.length > 0 && <div class="stray"><b>بلا مقعد ({tray.length})</b><div style="display:flex;gap:6px;flex-wrap:wrap">{tray.map((s) => <button key={s.id} class="tag press" disabled={full} onClick={() => place(s.id)}>{short(s.name)}</button>)}</div></div>}
    <button class="btn alt sm press" disabled={tray.length === students.length} onClick={() => { if (confirm('إفراغ مقاعد شكل «' + LAYOUTS[st.type].name + '» لهذه الشعبة؟')) { put(noSeats()); setSel(0); } }}>إفراغ المقاعد</button>
    <button class="btn press" onClick={close}>تم</button></Sheet>;
}

function SessionRun({ classId, period0, go, notify, settings }) {
  const cls = useLive(() => db.classes.get(classId), [classId]);
  const students = useLive(() => db.students.where('classId').equals(classId).sortBy('id'), [classId], []);
  const pos = settings.posLabels || DEF_POS, neg = settings.negLabels || DEF_NEG; const phases = settings.phases || DEF_PHASES;
  const [period, setPeriod] = useState(period0 || 1); const date = todayISO(); const [tool, setTool] = useState('att'); const [ph, setPh] = useState(false);
  const [status, setStatus] = useState({}); const [evs, setEvs] = useState({}); const [sel, setSel] = useState(null); const [undo, setUndo] = useState(null); const [saved, setSaved] = useState(false); const [dirty, setDirty] = useState(0); const due = useRef(false); const saveRef = useRef(null); const perRef = useRef(period); perRef.current = period; const [ready, setReady] = useState(0); const touch = () => { due.current = true; setSaved(false); setDirty((d) => d + 1); }; const [add, setAdd] = useState(false); const [nl, setNl] = useState(''); const [nt, setNt] = useState('p');
  const [meta, setMeta] = useState({ done: 0, topic: '', note: '' }); const [qs, setQs] = useState([{ q: '', r: {} }]); const [qi, setQi] = useState(0);
  useEffect(() => { let off = false; (async () => {
    const s = await db.sessions.where('[classId+date+period]').equals([classId, date, period]).first(); const st = {}, ev = {}; let m = { done: 0, topic: '', note: '' }; let q = [{ q: '', r: {} }];
    if (s) { (await db.attendance.where('sessionId').equals(s.id).toArray()).forEach((a) => { st[a.studentId] = a.status; }); (await db.evals.where('sessionId').equals(s.id).toArray()).forEach((e) => { (ev[e.studentId] = ev[e.studentId] || []).push({ t: e.type, label: e.label }); });
      m = { done: s.done || 0, topic: s.topic || '', note: s.note || '' }; const rows = await db.quick.where('sessionId').equals(s.id).toArray(); if (rows.length) q = rows.map((r) => ({ q: r.q, r: r.r })); }
    if (off) return; setStatus(st); setEvs(ev); setMeta(m); setQs(q); setQi(0); setUndo(null); setSaved(!!s); setReady(period); })(); return () => { off = true; }; }, [classId, period]);
  const cur = sel != null && students.find((s) => s.id === sel) ? sel : (students[0] && students[0].id);
  const snap = (msg) => setUndo({ status, evs, msg });
  const cycle = (s) => { snap('تغيّرت حالة ' + short(s.name)); setStatus({ ...status, [s.id]: ((status[s.id] || 0) + 1) % 3 }); setSel(s.id); touch(); };
  const toggle = (t, label) => {
    const st = students.find((s) => s.id === cur); if (!st) return; snap('تحدّث تقييم ' + short(st.name));
    const list = (evs[cur] || []).slice(); const i = list.findIndex((e) => e.t === t && e.label === label); if (i >= 0) list.splice(i, 1); else list.push({ t, label });
    setEvs({ ...evs, [cur]: list }); touch();
  };
  const [taps, setTaps] = useState([]); const [seatS, setSeatS] = useState(false); const [fol, setFol] = useState(false);
  const evTap = (id) => { const list = (evs[id] || []).slice(); list.push({ t: actL.t, label: actL.label }); setEvs({ ...evs, [id]: list }); setTaps([...taps, { id, t: actL.t, label: actL.label }]); setSel(id); silent.current = true; setAuto((a) => a + 1); try { navigator.vibrate && navigator.vibrate(12); } catch (e) {} };
  const evUndo = () => { const l = taps[taps.length - 1]; if (!l) return; const list = (evs[l.id] || []).slice(); const i = list.map((e) => e.t + '|' + e.label).lastIndexOf(l.t + '|' + l.label); if (i >= 0) list.splice(i, 1); setEvs({ ...evs, [l.id]: list }); setTaps(taps.slice(0, -1)); silent.current = true; setAuto((a) => a + 1); };
  const good = (id) => { const list = (evs[id] || []).slice(); if (!list.some((e) => e.t === 'p' && e.label === pos[0])) list.push({ t: 'p', label: pos[0] }); setEvs({ ...evs, [id]: list }); touch(); };
  const has = (t, label) => (evs[cur] || []).some((e) => e.t === t && e.label === label);
  const count = (v) => students.filter((s) => (status[s.id] || 0) === v).length;
  const upMeta = (o) => { setMeta({ ...meta, ...o }); touch(); };
  const setQsS = (v) => { setQs(v); touch(); };
  const [auto, setAuto] = useState(0); const [delL, setDelL] = useState(false); const [mode, setMode] = useState('att'); const [actT, setActT] = useState('p'); const [selP, setSelP] = useState(null); const [selN, setSelN] = useState(null); const [pk, setPk] = useState(null); const silent = useRef(false);
  const actL = actT === 'p' ? { t: 'p', label: selP && pos.includes(selP) ? selP : pos[0] } : { t: 'n', label: selN && neg.includes(selN) ? selN : neg[0] };
  const rec = (id, t, label, src, replace) => { setEvs((prev) => { const list = (prev[id] || []).filter((e) => !(replace && e.src === src)); if (t) list.push({ t, label, src }); return { ...prev, [id]: list }; }); setAuto((a) => a + 1); };
  useEffect(() => { if (!dirty) return; const t = setTimeout(() => { if (due.current) save('silent'); }, 500); return () => clearTimeout(t); }, [dirty]);
  saveRef.current = save;
  // never lose the last tap: save at once when the screen closes or the phone is locked
  useEffect(() => { const flush = () => { if (due.current) saveRef.current('silent'); }; const hid = () => document.visibilityState === 'hidden' && flush();
    document.addEventListener('visibilitychange', hid); window.addEventListener('pagehide', flush); return () => { document.removeEventListener('visibilitychange', hid); window.removeEventListener('pagehide', flush); flush(); }; }, []);
  // a lesson where everybody came needs no tap: it is recorded by itself while the timetable says this class is in now
  useEffect(() => { if (saved || ready !== period || !students.length) return;
    const chk = () => { const n = new Date(); if ((settings.timetable || {})[n.getDay() + '-' + period] === classId && inTime((settings.periodTimes || DEF_TIMES)[period - 1], n.getHours() * 60 + n.getMinutes()) && !due.current) saveRef.current('silent'); };
    chk(); const t = setInterval(chk, 15000); return () => clearInterval(t); }, [saved, ready, period, students.length, settings.timetable, settings.periodTimes]);
  const changePeriod = async (n) => { if (due.current) await save('silent'); setPeriod(n); };
  useEffect(() => { if (auto) { const q = silent.current; silent.current = false; save(q ? 'silent' : true); } }, [auto]);
  async function save(quiet) {
    due.current = false;
    await db.transaction('rw', db.sessions, db.attendance, db.evals, db.quick, async () => {
      let s = await db.sessions.where('[classId+date+period]').equals([classId, date, period]).first(); let id; const extra = { done: meta.done, topic: meta.topic.trim(), note: meta.note.trim() };
      if (s) { id = s.id; await db.sessions.update(id, extra); await db.attendance.where('sessionId').equals(id).delete(); await db.evals.where('sessionId').equals(id).delete(); await db.quick.where('sessionId').equals(id).delete(); } else id = await db.sessions.add({ classId, date, period, ...extra });
      await db.attendance.bulkAdd(students.map((st) => ({ sessionId: id, studentId: st.id, status: status[st.id] || 0 })));
      const rows = []; Object.keys(evs).forEach((sid) => evs[sid].forEach((e) => rows.push({ studentId: +sid, sessionId: id, date, type: e.t, label: e.label }))); if (rows.length) await db.evals.bulkAdd(rows);
      const qr = qs.filter((x) => x.q.trim() || Object.keys(x.r).length).map((x) => ({ sessionId: id, classId, date, q: x.q.trim(), r: x.r })); if (qr.length) await db.quick.bulkAdd(qr);
    }); if (perRef.current === period && !due.current) setSaved(true); if (quiet !== 'silent') setUndo(null); if (quiet !== 'silent') notify(quiet === true ? 'حُفظ في سجل الطالب' : 'تم حفظ الحصة');
  }
  async function delLabel(t, l) { await setSetting(t === 'p' ? 'posLabels' : 'negLabels', (t === 'p' ? pos : neg).filter((x) => x !== l)); }
  async function addLabel() { const t = nl.trim(); if (!t) return; await setSetting(nt === 'p' ? 'posLabels' : 'negLabels', [...(nt === 'p' ? pos : neg), t]); setNl(''); setAdd(false); }
  const selSt = students.find((s) => s.id === cur);
  const DONE = [[1, 'نُفِّذ كاملًا'], [2, 'نُفِّذ جزئيًا'], [3, 'لم يُنفَّذ']];
  const np = Object.values(evs).reduce((a, l) => a + l.filter((e) => e.t === 'p').length, 0), nn = Object.values(evs).reduce((a, l) => a + l.filter((e) => e.t === 'n').length, 0);
  return <>
    <Top compact title={cls ? clsLbl(cls.name) : ''} sub={dateLabel()} back={() => go('session')} right={<label class="sub" style="display:flex;align-items:center;gap:6px;font-weight:700">الحصة<select value={period} onChange={(e) => changePeriod(+e.target.value)} aria-label="رقم الحصة">{[1, 2, 3, 4, 5, 6, 7, 8].map((n) => <option key={n} value={n}>{n}</option>)}</select></label>}>
      {students.length > 0 && <div role="status" class="hcount"><div class="g"><b>{count(0)}</b><span>حاضر</span></div><div class="r"><b>{count(1)}</b><span>غائب</span></div><div class="a"><b>{count(2)}</b><span>متأخر</span></div></div>}</Top>
    <div class="tools" role="tablist" aria-label="أدوات الحصة">{TOOLS.map(([k, l, d]) => <button key={k} role="tab" aria-selected={tool === k} class={'press' + (tool === k ? ' on' : '')} onClick={() => setTool(k)}><Icon d={d} size={22} /><span>{l}</span></button>)}</div>
    <div class="body">
      <LessonBar classId={classId} settings={settings} upMeta={upMeta} notify={notify} />
      {students.length === 0 ? <div class="card"><p class="muted" style="margin:0">لا طلاب في هذه الشعبة.</p></div> : <>
        {tool === 'att' && <>
          {mode === 'att' && ready === period && <BeforeCard key={period} classId={classId} date={date} period={period} students={students} status={status} ex={settings.exempt || {}} />}
          <div class="seg" style="grid-template-columns:1fr 1fr" role="tablist" aria-label="وضع الشاشة"><button class="press" aria-pressed={mode === 'att'} onClick={() => setMode('att')}>حضور</button><button class="press" aria-pressed={mode === 'ev'} onClick={() => setMode('ev')}>تقييم</button></div>
          {mode === 'ev' ? <div class="evbar" role="group" aria-label="التقييم الحالي">
            {[['p', pos, selP, '+'], ['n', neg, selN, '−']].map(([t, arr, sv, sg]) => { const lab = t === 'p' ? (sv && arr.includes(sv) ? sv : arr[0]) : (sv && arr.includes(sv) ? sv : arr[0]); const on = actT === t;
              return <button key={t} class={'evb press ' + t + (on ? ' on' : '')} aria-pressed={on} aria-label={(t === 'p' ? 'إيجابي: ' : 'سلبي: ') + lab} onClick={() => (on ? setPk(t) : setActT(t))}><b aria-hidden="true">{sg}</b><span class="grow">{lab || '—'}</span><span aria-hidden="true">▾</span></button>; })}
            <button class="evb undo press" disabled={!taps.length} aria-label="تراجع عن آخر تقييم" onClick={evUndo}>↶</button></div>
          : <div class="hint">اضغط على الطالب لتغيير حالته: حاضر ثم غائب ثم متأخر</div>}
          <SeatGrid seat={settings['seats_' + classId]} students={students} render={(s) => { const v = status[s.id] || 0; const e = evs[s.id] || []; const pp = e.filter((x) => x.t === 'p').length, qn = e.length - pp;
            return <button key={s.id} class={'seat press ' + (v === 1 ? 'absent' : v === 2 ? 'late' : '') + (s.id === cur ? ' sel' : '')} aria-label={mode === 'ev' ? s.name + ': تسجيل ' + actL.label : s.name + ': ' + ST[v][0] + '. اضغط لتغيير الحالة'} onClick={() => (mode === 'ev' ? evTap(s.id) : cycle(s))} style={mode === 'ev' && taps.length && taps[taps.length - 1].id === s.id ? 'outline:3px solid ' + (taps[taps.length - 1].t === 'p' ? 'var(--ma-f)' : 'var(--re-f)') : ''}>
              <Avatar name={s.name} id={s.id} size={38} /><span class={'nm' + lng(s.name)}>{short(s.name)}</span>
              {e.length > 0 && <span style="display:flex;gap:4px;font-size:12px;font-weight:800"><span class="k-ma" style="border-radius:8px;padding:0 6px">+{pp}</span><span class="k-re" style="border-radius:8px;padding:0 6px">−{qn}</span></span>}
              <span class="st"><Icon d={ST[v][1]} size={13} sw={2.8} />{ST[v][0]}</span></button>; }} />
          <div style="display:flex;gap:8px"><button class="btn alt sm press grow" onClick={() => setSeatS(true)}>ترتيب المقاعد</button><button class="btn alt sm press grow" onClick={() => setFol(true)}>+ متابعة لطالب</button></div>
          </>}
        <div style={tool === 'tmr' ? 'display:contents' : 'display:none'}><Timer key={period + JSON.stringify(phases)} id={classId + '|' + date + '|' + period} hidden={tool !== 'tmr'} notify={notify} phases={phases} onEdit={() => setPh(true)} /></div>
        {tool === 'pick' && <Pick classId={classId} students={students} status={status} rec={rec} />}
        {tool === 'grp' && <Groups key={classId} classId={classId} students={students} status={status} th={settings.th || DEF_TH} notify={notify} rec={rec} />}
        {tool === 'qa' && <Quick students={students} status={status} qs={qs} setQs={setQsS} qi={Math.min(qi, qs.length - 1)} setQi={setQi} />}
        {tool === 'end' && <section class="card" aria-label="ختام الحصة">
          {(() => { const pl = (settings.plans || {})[classId]; const nx = pl && !pl.lessons.some((l) => l.done && l.doneDate === todayISO()) && pl.lessons.find((l) => !l.done); return nx ? <div class="card" style="background:var(--selbg);gap:6px"><div class="muted" style="margin:0;font-size:13px">الدرس التالي في خطتك</div><div style="font-weight:800">{nx.title}</div>
            <button class="btn sm press" onClick={async () => { await setSetting('plans', { ...settings.plans, [classId]: { ...pl, lessons: pl.lessons.map((l) => (l.id === nx.id ? { ...l, done: true, doneDate: todayISO() } : l)) } }); upMeta({ topic: nx.title, done: 1 }); notify('سُجّل «' + nx.title + '» منفَّذًا في خطتك'); }}>نُفِّذ كاملًا اليوم ✓</button></div> : null; })()}
          <h2 class="h2">كيف سارت الحصة؟</h2>
          <div class="seg" role="group" aria-label="تنفيذ الدرس">{DONE.map(([v, l]) => <button key={v} aria-pressed={meta.done === v} onClick={() => upMeta({ done: meta.done === v ? 0 : v })}>{l}</button>)}</div>
          <label class="field"><input aria-label="عنوان الدرس" placeholder="عنوان الدرس (اختياري)" value={meta.topic} onInput={(e) => upMeta({ topic: e.target.value })} /></label>
          <label class="field" style="align-items:flex-start;padding:10px 16px"><textarea class="ta" aria-label="ملاحظة عن الحصة" rows="3" placeholder="ملاحظة سريعة عن الحصة (اختياري)" value={meta.note} onInput={(e) => upMeta({ note: e.target.value })} /></label>
          <div class="sumrow"><span>حاضر {count(0)} · غائب {count(1)} · متأخر {count(2)}</span><span>مشاركات +{np} · −{nn}</span></div>
        </section>}
      </>}
    </div>
    <div style="padding:4px 20px 10px;display:flex;flex-direction:column;gap:8px">
      {undo && <div class="undo" role="status" aria-live="polite"><span class="grow">{undo.msg}</span><button onClick={() => { setStatus(undo.status); setEvs(undo.evs); setUndo(null); touch(); }}>تراجع</button></div>}
      {students.length > 0 && ready === period && (!saved && !due.current ? <div class="row" style="gap:10px"><span class="muted grow" role="status" style="margin:0;font-size:13px">لم تُسجَّل الحصة {period} بعد. تُسجَّل مع أول تغيير.</span><button class="btn alt sm press" onClick={() => save('silent')}>الكل حاضر</button></div>
        : <div class="muted" role="status" style="margin:0;text-align:center;font-size:13px">{saved ? '✓ تُحفظ التغييرات تلقائيًا' : 'جارٍ الحفظ…'}</div>)}</div>
    {seatS && <SeatSheet classId={classId} students={students} seat={settings['seats_' + classId]} close={() => setSeatS(false)} />}
    {fol && <FollowSheet students={students} sid0={cur} sess={date + '|' + p2(period)} close={() => setFol(false)} notify={notify} />}
    {delL && <Sheet onClose={() => setDelL(false)}><h2 class="h2">حذف تقييم من القائمة</h2><div class="muted" style="margin:0">اضغط على التقييم لحذفه. ما سُجّل سابقًا للطلاب يبقى في سجلاتهم.</div>
      {[['p', pos, 'إيجابي'], ['n', neg, 'سلبي']].map(([t, arr, h]) => <div key={t}><div style={'font-size:13px;font-weight:800;margin:6px 0;color:var(--' + (t === 'p' ? 'ma' : 're') + '-f)'}>{h}</div><div style="display:flex;gap:6px;flex-wrap:wrap">{arr.length === 0 && <span class="muted" style="margin:0">لا توجد تقييمات</span>}{arr.map((l) => <button key={l} class={'tag press ' + t} aria-label={'حذف ' + l} onClick={() => delLabel(t, l)}><b aria-hidden="true" style="font-size:18px">×</b>{l}</button>)}</div></div>)}
      <button class="btn press" onClick={() => setDelL(false)}>تم</button></Sheet>}
    {add && <Sheet onClose={() => setAdd(false)}><h2 class="h2">تقييم جديد</h2><label class="field"><input aria-label="نص التقييم" placeholder="مثال: أنجز المهمة قبل زملائه" value={nl} onInput={(e) => setNl(e.target.value)} /></label>
      <div class="seg" style="grid-template-columns:1fr 1fr"><button aria-pressed={nt === 'p'} onClick={() => setNt('p')}>+ إيجابي</button><button aria-pressed={nt === 'n'} onClick={() => setNt('n')}>− سلبي</button></div>
      <button class="btn press" onClick={addLabel}>إضافة</button></Sheet>}
    {pk && <Sheet onClose={() => setPk(null)}><h2 class="h2">{pk === 'p' ? 'اختر التقييم الإيجابي' : 'اختر التقييم السلبي'}</h2>
      <div style="display:flex;gap:6px;flex-wrap:wrap">{(pk === 'p' ? pos : neg).map((l) => <button key={l} class={'tag press ' + pk + (actL.t === pk && actL.label === l ? ' on' : '')} onClick={() => { (pk === 'p' ? setSelP : setSelN)(l); setActT(pk); setPk(null); }}><b aria-hidden="true" style="font-size:18px">{pk === 'p' ? '+' : '−'}</b>{l}</button>)}</div>
      <div style="display:flex;gap:8px"><button class="btn alt sm press grow" onClick={() => { setNt(pk); setPk(null); setAdd(true); }}>+ تقييم جديد</button><button class="btn alt sm press grow" style="color:var(--re-f)" onClick={() => { setPk(null); setDelL(true); }}>حذف تقييم</button></div></Sheet>}
    {ph && <PhasesSheet phases={phases} close={() => setPh(false)} />}
  </>;
}

/* ---------------- Search + student card ---------------- */
function Search({ go }) {
  const all = useLive(async () => { const cl = Object.fromEntries((await db.classes.toArray()).map((c) => [c.id, c.name])); return (await db.students.toArray()).map((s) => ({ ...s, cls: cl[s.classId] })); }, [], []);
  const [q, setQ] = useState(''); const nq = norm(q);
  const rows = nq ? all.filter((s) => norm(s.name).indexOf(nq) >= 0) : all.slice(0, 8);
  return <><Top title="بحث" sub="كل شعبك في مكان واحد" back={() => go('today')} />
    <div class="body"><label class="field" style="min-height:60px"><Icon d={P.search} size={24} sw={2.2} /><input autofocus aria-label="ابحث باسم الطالب" placeholder="اكتب حرفين من الاسم" value={q} onInput={(e) => setQ(e.target.value)} /></label>
      <div class="muted" style="font-weight:700">{nq ? 'النتائج: ' + rows.length : (all.length ? 'أول الطلاب في قوائمك' : 'لا طلاب بعد. استورد قائمة من تبويب «الصفوف».')}</div>
      {rows.map((s) => <button key={s.id} class="card press" onClick={() => go('student', { id: s.id })} style="flex-direction:row;align-items:center;text-align:start;padding:10px 14px"><Avatar name={s.name} id={s.id} size={46} /><div class="grow"><div style="font-size:18px;font-weight:800">{s.name}</div><div class="muted">الشعبة {clsLbl(s.cls)}</div></div></button>)}
      {nq && rows.length === 0 && <div class="card"><span class="muted">لا يوجد طالب بهذا الاسم.</span></div>}</div></>;
}
// a shareable PNG progress card for one student (parent-facing: factual and encouraging, no comparison with others)
async function studentCardPNG({ st, cls, att, evs, grades, cl, hw, sub, gender }, teacher) {
  const f = gender === 'f'; const W = 1080; const c = document.createElement('canvas'); c.width = W; c.height = 2200; const x = c.getContext('2d'); const ff = getComputedStyle(document.body).fontFamily;
  x.direction = 'rtl'; const T = (t, px, py, sz, col, w = 800, al = 'right') => { x.font = w + ' ' + sz + 'px ' + ff; x.fillStyle = col; x.textAlign = al; x.fillText(t, px, py); };
  const wrap = (t, px, py, sz, col, maxW, lh, w = 600) => { x.font = w + ' ' + sz + 'px ' + ff; const ws = t.split(' '); let line = ''; let y = py; ws.forEach((wd) => { const tt = line ? line + ' ' + wd : wd; if (x.measureText(tt).width > maxW && line) { T(line, px, y, sz, col, w); y += lh; line = wd; } else line = tt; }); if (line) { T(line, px, y, sz, col, w); y += lh; } return y; };
  const rr = (px, py, w, h, r, col) => { x.fillStyle = col; x.beginPath(); x.roundRect(px, py, w, h, r); x.fill(); };
  x.fillStyle = '#F4F6FB'; x.fillRect(0, 0, W, 2200); x.fillStyle = '#3B6CA8'; x.fillRect(0, 0, W, 230);
  T(st.name, W - 60, 110, 58, '#fff'); T((f ? 'الطالبة' : 'الطالب') + ' · الشعبة ' + (cls ? clsLbl(cls.name) : '') + ' · ' + new Date().toLocaleDateString('ar-OM-u-nu-latn', { day: 'numeric', month: 'long', year: 'numeric' }), W - 60, 175, 30, '#DCE6F5', 600);
  let y = 270; const tot = att.length; const n = (v) => att.filter((a) => a.status === v).length;
  // level
  rr(40, y, W - 80, 190, 28, '#fff'); const KC = { en: '#5B8DEF', ma: '#3DB985', su: '#E0A93B', re: '#E2705F' };
  if (cl) { T('المستوى', W - 70, y + 60, 32, '#6B7488', 700); T(KIND[cl.k][0], W - 70, y + 135, 58, KC[cl.k]); T(cl.mean + '%', 110, y + 130, 78, '#1F2A44', 800, 'left'); T(TREND[cl.tr], 110, y + 170, 28, '#6B7488', 700, 'left'); }
  else T('لا درجات مسجّلة بعد', W - 70, y + 110, 40, '#6B7488', 700);
  y += 220;
  // attendance
  rr(40, y, W - 80, 260, 28, '#fff'); T('الحضور', W - 70, y + 60, 36, '#1F2A44'); T(tot ? 'من ' + tot + ' حصة' : 'لا حصص مسجّلة', 70, y + 60, 28, '#6B7488', 600, 'left');
  [['حاضر', n(0), '#3DB985'], ['غائب', n(1), '#E2705F'], ['متأخر', n(2), '#E0A93B']].forEach(([l, v, col], i) => { const bw = 290, px = W - 70 - (i + 1) * bw - i * 20 + 0; rr(px, y + 95, bw, 130, 22, col + '22'); T(String(v), px + bw / 2, y + 170, 64, col, 800, 'center'); T(l, px + bw / 2, y + 212, 28, '#1F2A44', 700, 'center'); });
  y += 290;
  // participation
  const np = evs.filter((e) => e.type === 'p'), nn = evs.length - np.length; const top = (arr) => { const m = {}; arr.forEach((e) => { m[e.label] = (m[e.label] || 0) + 1; }); return Object.entries(m).sort((a, b) => b[1] - a[1]).slice(0, 3).map((q) => q[0]).join('، '); };
  rr(40, y, W - 80, 60 + 90 + 90, 28, '#fff'); T('المشاركة والسلوك', W - 70, y + 60, 36, '#1F2A44');
  let yy = y + 120; T('ما يُحمد له (' + np.length + ')', W - 70, yy, 30, '#1B8A4B', 800); yy = wrap(np.length ? top(np) : 'لم تُسجَّل بعد', W - 70, yy + 42, 28, '#1F2A44', W - 160, 40); 
  yy += 20; const need = nn ? top(evs.filter((e) => e.type !== 'p')) : ''; T('ما يحتاج إلى تحسين (' + nn + ')', W - 70, yy, 30, '#C0392B', 800); yy = wrap(nn ? need : 'لا ملاحظات', W - 70, yy + 42, 28, '#1F2A44', W - 160, 40);
  const boxH = yy - y + 10; rr(40, y, W - 80, boxH, 28, '#fff'); // redraw card background to fit, then text again
  T('المشاركة والسلوك', W - 70, y + 60, 36, '#1F2A44'); yy = y + 120; T('ما يُحمد له (' + np.length + ')', W - 70, yy, 30, '#1B8A4B', 800); yy = wrap(np.length ? top(np) : 'لم تُسجَّل بعد', W - 70, yy + 42, 28, '#1F2A44', W - 160, 40); yy += 20; T('ما يحتاج إلى تحسين (' + nn + ')', W - 70, yy, 30, '#C0392B', 800); wrap(nn ? need : 'لا ملاحظات', W - 70, yy + 42, 28, '#1F2A44', W - 160, 40);
  y += boxH + 30;
  // grades
  const gs = grades.slice(-4); if (gs.length) { rr(40, y, W - 80, 70 + gs.length * 62 + 20, 28, '#fff'); T('نتائج التقويمات', W - 70, y + 60, 36, '#1F2A44'); gs.forEach((g, i) => { const gy = y + 100 + i * 62; T(g.t, W - 70, gy + 30, 28, '#1F2A44', 700); T(g.p + '%', 70, gy + 30, 30, '#3B6CA8', 800, 'left'); rr(220, gy + 8, 360, 26, 13, '#E6EAF3'); rr(220, gy + 8, Math.max(8, 3.6 * g.p), 26, 13, '#3B6CA8'); }); y += 70 + gs.length * 62 + 50; }
  if (hw) { T('الواجبات: سلّم ' + sub + ' من ' + hw, W - 60, y + 20, 30, '#1F2A44', 700); y += 60; }
  const H = Math.max(y + 130, 900); const out = document.createElement('canvas'); out.width = W; out.height = H; out.getContext('2d').drawImage(c, 0, 0);
  const g2 = out.getContext('2d'); g2.fillStyle = '#F4F6FB'; g2.fillRect(0, y + 20, W, H - y - 20); g2.direction = 'rtl'; g2.font = '700 28px ' + ff; g2.fillStyle = '#6B7488'; g2.textAlign = 'center'; g2.fillText((teacher ? 'معلم المادة: أ. ' + teacher + ' · ' : '') + 'مرافق الحصة', W / 2, H - 45);
  return new Promise((res) => out.toBlob(res, 'image/png'));
}
async function shareImage(blob, name, notify) {
  try { const file = new File([blob], name, { type: 'image/png' }); if (navigator.canShare && navigator.canShare({ files: [file] })) { await navigator.share({ files: [file], title: name }); return; } } catch (e) { if (e && e.name === 'AbortError') return; }
  download(blob, name); notify('نُزّلت البطاقة');
}
// a move keeps attendance and evaluations; marks follow only into assessments of the same title and maximum in the new class
async function movePlan(st, toId) {
  const from = await db.assessments.where('classId').equals(st.classId).toArray(); const to = await db.assessments.where('classId').equals(toId).toArray();
  const sc = await db.scores.where('studentId').equals(st.id).toArray(); const go = [], stay = [];
  from.forEach((a) => { const x = sc.find((q) => q.assessmentId === a.id); if (!x) return; const t = to.find((b) => norm(b.title) === norm(a.title) && b.max === a.max); if (t) go.push({ x, t }); else stay.push(a.title); });
  return { go, stay };
}
function StudentEdit({ st, close, notify, gone }) {
  const classes = useLive(async () => (await db.classes.toArray()).sort(byName), [], []); const [nm, setNm] = useState(st.name); const [cid, setCid] = useState(st.classId); const [del, setDel] = useState(false); const [stay, setStay] = useState([]);
  const n = nm.replace(/\s+/g, ' ').trim(); const moved = cid !== st.classId;
  useEffect(() => { let off = false; setStay([]); if (moved) movePlan(st, cid).then((p) => { if (!off) setStay(p.stay); }); return () => { off = true; }; }, [cid]);
  async function save() {
    if (n.length < 2) { notify('اكتب اسم الطالب'); return; }
    if ((await db.students.where('classId').equals(cid).toArray()).some((x) => x.id !== st.id && norm(x.name) === norm(n))) { notify('يوجد طالب بهذا الاسم في الشعبة'); return; }
    await db.transaction('rw', db.students, db.assessments, db.scores, async () => {
      if (moved) for (const { x, t } of (await movePlan(st, cid)).go) { await db.scores.where('[assessmentId+studentId]').equals([t.id, st.id]).delete(); await db.scores.update(x.id, { assessmentId: t.id }); }
      await db.students.update(st.id, { name: n, classId: cid });
    }); notify(moved ? 'نُقل الطالب' : 'حُفظ التعديل'); close();
  }
  async function remove() {
    await db.transaction('rw', db.students, db.attendance, db.evals, db.scores, db.submissions, db.follow, async () => {
      for (const t of [db.attendance, db.evals, db.scores, db.submissions, db.follow]) await t.where('studentId').equals(st.id).delete(); await db.students.delete(st.id);
    }); notify('حُذف الطالب'); gone();
  }
  if (del) return <Sheet onClose={close}><h2 class="h2">حذف {st.name}؟</h2><p class="muted" style="margin:0">سيُحذف حضوره وتقييماته ودرجاته من هذا الهاتف، ولا يمكن التراجع.</p>
    <button class="btn press" style="background:var(--re-f);color:#fff" onClick={remove}>نعم، احذف</button><button class="btn alt sm press" onClick={() => setDel(false)}>إلغاء</button></Sheet>;
  return <Sheet onClose={close}><h2 class="h2">تعديل بيانات الطالب</h2>
    <label class="field"><input aria-label="اسم الطالب" value={nm} onInput={(e) => setNm(e.target.value)} /></label>
    <label class="row" style="gap:10px"><span class="grow" style="font-weight:700">الشعبة</span><select aria-label="شعبة الطالب" value={String(cid)} onChange={(e) => setCid(+e.target.value)}>{classes.map((c) => <option key={c.id} value={c.id}>{clsLbl(c.name)}</option>)}</select></label>
    {moved && <div class="muted" style="margin:0;font-size:14px">ينتقل معه سجل حضوره وتقييماته، ودرجاته في التقويمات المشتركة بين الشعبتين.{stay.length > 0 && <b style="color:var(--re-f)"> لن تظهر درجاته في: {stay.join('، ')}، لأن الشعبة الجديدة ليس فيها تقويم بالعنوان والدرجة الكبرى نفسيهما.</b>}</div>}
    <button class="btn press" disabled={n.length < 2 || (!moved && n === st.name)} onClick={save}>{moved ? 'حفظ ونقل' : 'حفظ'}</button>
    <button class="btn alt sm press" style="color:var(--re-f)" onClick={() => setDel(true)}>حذف الطالب</button></Sheet>;
}
function Student({ id, go, notify, back }) {
  const [rep, setRep] = useState(null); const [ed, setEd] = useState(false); const [fol, setFol] = useState(false);
  const d = useLive(async () => {
    const st = await db.students.get(id); if (!st) return null; const cls = await db.classes.get(st.classId);
    const att = await db.attendance.where('studentId').equals(id).toArray(); const evs = (await db.evals.where('studentId').equals(id).toArray()).sort((a, b) => (a.date < b.date ? 1 : -1));
    const th = await getSetting('th', DEF_TH);
    const ass = (await db.assessments.where('classId').equals(st.classId).sortBy('date')); const sc = await db.scores.where('studentId').equals(id).toArray(); const scm = Object.fromEntries(sc.map((x) => [x.assessmentId, x.score]));
    const grades = ass.filter((x) => scm[x.id] != null).map((x) => ({ t: x.title, p: Math.round((scm[x.id] / x.max) * 100) }));
    const hw = await db.assignments.where('classId').equals(st.classId).toArray(); const sub = (await db.submissions.where('studentId').equals(id).toArray()).filter((x) => x.done).length;
    const fol = (await db.follow.where('studentId').equals(id).toArray()).filter((x) => !x.done || x.doneDate === todayISO());
    return { fs: fol, st, cls, att, evs, th, grades, hw: hw.length, sub, gender: await getSetting('gender', 'm') };
  }, [id]);
  if (!d) return <><Top title="" back={() => go('search')} /><div class="body" /></>;
  const { st, cls, att, evs, th, grades, hw, sub, gender } = d; const cl = classify(grades.map((g) => g.p), th); const c = (v) => att.filter((a) => a.status === v).length;
  const np = evs.filter((e) => e.type === 'p').length, nn = evs.length - np;
  return <><Top title={st.name} sub={'الشعبة ' + (cls ? clsLbl(cls.name) : '')} back={() => go(back || 'search')} right={<Avatar name={st.name} id={st.id} size={56} />}>{cl && <div class="hlevel"><span class={'chip ' + KIND[cl.k][1]}>{KIND[cl.k][0]} · {TREND[cl.tr]}</span><b>{cl.mean}%</b></div>}</Top>
    <div class="body">
      <div style="display:flex;gap:8px"><div class="stat k-ma"><b>{c(0)}</b><span>حاضر</span></div><div class="stat k-re"><b>{c(1)}</b><span>غائب</span></div><div class="stat k-su"><b>{c(2)}</b><span>متأخر</span></div></div>
      {cl ? <div class="card"><div class="row"><span class={'chip ' + KIND[cl.k][1]}>{KIND[cl.k][0]} · {TREND[cl.tr]}</span><span class="grow" /><b style="font-size:22px">{cl.mean}%</b></div>
        <div class="muted">متوسط {cnt2(grades.length)}: {grades.map((g) => g.p + '%').join('، ')}</div></div> : <div class="card"><span class="muted">لا درجات مسجّلة بعد، فلا تصنيف. أضف تقويمًا من تبويب «المستويات».</span></div>}
      <div class="muted" style="margin-top:-8px">{att.length ? 'من ' + att.length + ' حصة محفوظة' : 'لا حصص محفوظة بعد'}</div>
      <div style="display:flex;gap:8px"><div class="stat k-ma"><b>{np}</b><span>تقييم إيجابي</span></div><div class="stat k-re"><b>{nn}</b><span>تقييم سلبي</span></div></div>
      <button class="btn press" onClick={() => setRep('teacher')}><Icon d={P.doc} size={22} /><span>إعداد تقرير</span></button>
      <button class="btn alt sm press" onClick={() => setEd(true)}>تعديل الاسم أو الشعبة</button>
      <section class="card" style="gap:6px"><div class="row"><h2 class="h2 grow">المتابعات</h2><button class="btn alt sm press" onClick={() => setFol(true)}>+ متابعة</button></div>
        {d.fs.length === 0 ? <span class="muted" style="margin:0">لا متابعات مفتوحة. ما تضيفه يظهر لك في حصته التالية.</span> : d.fs.map((x) => <FollowRow key={x.id} x={x} sub={dayLbl(x.date)} />)}</section>
      <section class="card"><h2 class="h2">سجل التقييمات</h2>
        {evs.length === 0 ? <span class="muted">لا تقييمات بعد. تُسجَّل من شاشة الحصة.</span> : evs.slice(0, 30).map((e) => <div key={e.id} class="row" style="min-height:48px;border-bottom:1px solid var(--ln)">
          <span class={'chip ' + (e.type === 'p' ? 'k-ma' : 'k-re')}><b aria-hidden="true">{e.type === 'p' ? '+' : '−'}</b>{e.type === 'p' ? 'إيجابي' : 'سلبي'}</span>
          <div class="grow"><div style="font-weight:700">{e.label}</div><div class="muted" style="font-size:13px">{e.date}</div></div>
          <button class="iconbtn press" aria-label={'حذف تقييم ' + e.label} onClick={async () => { await db.evals.delete(e.id); notify('حُذف التقييم'); }}><Icon d={P.trash} size={20} /></button></div>)}</section>
    </div>
    {fol && <FollowSheet students={[st]} sid0={st.id} close={() => setFol(false)} notify={notify} />}
    {ed && <StudentEdit st={st} close={() => setEd(false)} notify={notify} gone={() => go(back || 'search')} />}
    {rep && <Sheet onClose={() => setRep(null)}><h2 class="h2">تقرير {short(st.name)}</h2>
      <div class="seg" style="grid-template-columns:1fr 1fr"><button aria-pressed={rep === 'teacher'} onClick={() => setRep('teacher')}>تقرير للمعلم</button><button aria-pressed={rep === 'parent'} onClick={() => setRep('parent')}>رسالة لولي الأمر</button></div>
      <div class="seg" style="grid-template-columns:1fr 1fr"><button aria-pressed={gender === 'm'} onClick={() => setSetting('gender', 'm')}>طالب</button><button aria-pressed={gender === 'f'} onClick={() => setSetting('gender', 'f')}>طالبة</button></div>
      <textarea id="reptext" aria-label="نص التقرير" key={rep + gender} style="min-height:240px;border:2px solid var(--cb);border-radius:16px;background:var(--sf);padding:12px;font-size:16px;line-height:1.8;resize:vertical" defaultValue={buildReport(rep, st.name, gender, { att, evs, grades, hw, sub, cl, cls: cls ? clsLbl(cls.name) : '' })} />
      <div class="muted" style="font-size:13px">النص مولَّد من بياناتك المسجّلة فقط، وتستطيع تعديله قبل الإرسال.</div>
      <button class="btn alt press" onClick={async () => { const t = await getSetting('teacherName', ''); const b = await studentCardPNG({ st, cls, att, evs, grades, cl, hw, sub, gender }, t); await shareImage(b, 'بطاقة ' + st.name.replace(/[\\/]/g, '-') + '.png', notify); }}>بطاقة صورة لولي الأمر (واتساب)</button>
      <button class="btn press" onClick={async () => { const el = document.getElementById('reptext'); try { await navigator.clipboard.writeText(el.value); notify('نُسخ النص'); } catch (e) { el.select(); notify('حدّد النص وانسخه يدويًا'); } }}>نسخ النص</button>
      <a class="btn alt sm press" target="_blank" rel="noopener" href="https://wa.me/" onClick={(e) => { e.currentTarget.href = 'https://wa.me/?text=' + encodeURIComponent(document.getElementById('reptext').value); }}>فتح واتساب بالنص (تختار المستلم بنفسك)</a>
    </Sheet>}</>;
}


/* ---------------- shared class picker ---------------- */
function useClasses() { return useLive(() => db.classes.toArray(), [], []); }
function ClassPick({ classes, value, onChange }) {
  return <div class="cpick">{classes.map((c) => <button key={c.id} class="press" aria-pressed={value === c.id} onClick={() => onChange(c.id)}>{clsLbl(c.name)}</button>)}</div>;
}
function NoClass({ go }) { return <div class="card"><p class="muted" style="margin:0">أضف شعبة أولًا من تبويب «الصفوف».</p><button class="btn press" onClick={() => go('classes')}>الذهاب إلى الصفوف</button></div>; }

/* ---------------- Homework ---------------- */
function Homework({ go, notify }) {
  const classes = useClasses(); const [cid, setCid] = useState(null); const [open, setOpen] = useState(null); const [adding, setAdding] = useState(false); const [t, setT] = useState('');
  const cur = cid && classes.find((c) => c.id === cid) ? cid : classes[0] && classes[0].id;
  const list = useLive(async () => {
    if (!cur) return []; const n = await db.students.where('classId').equals(cur).count();
    const as = (await db.assignments.where('classId').equals(cur).toArray()).sort((a, b) => b.id - a.id);
    for (const x of as) { x.done = (await db.submissions.where('assignmentId').equals(x.id).toArray()).filter((s) => s.done).length; x.n = n; } return as;
  }, [cur], []);
  async function add() { const v = t.trim(); if (!v) return; await db.assignments.add({ classId: cur, title: v, date: todayISO() }); setT(''); setAdding(false); notify('أُضيف الواجب'); }
  if (open) return <HomeworkDetail a={open} back={() => setOpen(null)} notify={notify} go={go} />;
  return <><Top title="الواجبات" sub="من سلّم ومن لم يسلّم">{classes.length > 0 && <><ClassPick classes={classes} value={cur} onChange={setCid} /><button class="btn acc press" onClick={() => setAdding(true)}><span style="font-size:24px;line-height:1">+</span><span>واجب جديد</span></button></>}</Top>
    <div class="body">{classes.length === 0 ? <NoClass go={go} /> : <>
      {list.length === 0 && <div class="card"><p class="muted" style="margin:0">لا واجبات لهذه الشعبة بعد.</p></div>}
      {list.map((x) => { const pc = x.n ? Math.round((x.done / x.n) * 100) : 0; return <button key={x.id} class="card row-card press" style={'--cc:' + colOf(cur)} onClick={() => setOpen(x)}><div class="grow"><div class="rn" style="font-size:18px">{x.title}</div><div class="muted">{x.date} · سلّم {x.done} من {x.n}</div></div><Ring pct={pc} color={pc >= 75 ? 'var(--c-ma)' : pc >= 40 ? 'var(--c-su)' : 'var(--c-re)'} label="نسبة التسليم" /></button>; })}</>}
    </div>
    {adding && <Sheet onClose={() => setAdding(false)}><h2 class="h2">واجب جديد</h2><label class="field"><input autofocus aria-label="عنوان الواجب" placeholder="مثال: حل تمارين الدرس الثاني" value={t} onInput={(e) => setT(e.target.value)} /></label><button class="btn press" onClick={add}>إضافة</button></Sheet>}</>;
}
function HomeworkDetail({ a, back, notify }) {
  const students = useLive(() => db.students.where('classId').equals(a.classId).sortBy('id'), [], []);
  const subs = useLive(async () => Object.fromEntries((await db.submissions.where('assignmentId').equals(a.id).toArray()).map((s) => [s.studentId, s])), [], {});
  const toggle = async (s) => { const r = subs[s.id]; if (r) await db.submissions.update(r.id, { done: !r.done }); else await db.submissions.add({ assignmentId: a.id, studentId: s.id, done: true }); };
  const done = students.filter((s) => subs[s.id] && subs[s.id].done).length;
  const markAll = async () => { for (const s of students) if (!(subs[s.id] && subs[s.id].done)) await toggle(s); };
  return <><Top title={a.title} sub={done + ' من ' + students.length + ' سلّموا'} back={back} right={<button class="iconbtn press" aria-label="حذف الواجب" onClick={async () => { await db.submissions.where('assignmentId').equals(a.id).delete(); await db.assignments.delete(a.id); notify('حُذف الواجب'); back(); }}><Icon d={P.trash} /></button>} />
    <div class="body"><button class="btn alt sm press" onClick={markAll}>تحديد الجميع كمسلّمين</button>
      {students.map((s) => { const ok = subs[s.id] && subs[s.id].done; return <button key={s.id} class="card press" aria-pressed={!!ok} onClick={() => toggle(s)} style={'flex-direction:row;align-items:center;text-align:start;padding:10px 14px;' + (ok ? 'border-color:var(--ma-f);background:var(--ma-b)' : '')}><Avatar name={s.name} id={s.id} size={44} /><div class="grow" style="font-size:17px;font-weight:800">{s.name}</div>
        <span class={'chip ' + (ok ? 'k-ma' : 'k-re')}><Icon d={ok ? P.check : P.x} size={14} sw={3} />{ok ? 'سلّم' : 'لم يسلّم'}</span></button>; })}</div></>;
}

/* ---------------- Levels / grades ---------------- */
function Levels({ go, notify, settings }) {
  const classes = useClasses(); const [cid, setCid] = useState(null); const [adding, setAdding] = useState(false); const [t, setT] = useState(''); const [mx, setMx] = useState('20'); const [enter, setEnter] = useState(null); const [filter, setFilter] = useState('all'); const [gi, setGi] = useState(null); const [more, setMore] = useState(false); const [rem, setRem] = useState(false); const [mis, setMis] = useState(false); const [rep, setRep] = useState(false); const [sortLv, setSortLv] = useState(false); const gfile = useRef();
  const th = settings.th || DEF_TH; const cur = cid && classes.find((c) => c.id === cid) ? cid : classes[0] && classes[0].id;
  const data = useLive(async () => {
    if (!cur) return null; const students = await db.students.where('classId').equals(cur).sortBy('id'); const ass = (await db.assessments.where('classId').equals(cur).toArray()).sort((a, b) => (a.date + a.id < b.date + b.id ? -1 : 1));
    const sc = await db.scores.where('assessmentId').anyOf(ass.map((x) => x.id)).toArray(); const by = {}; sc.forEach((x) => { by[x.studentId + '|' + x.assessmentId] = x.score; });
    const rows = students.map((s) => { const p = ass.filter((x) => by[s.id + '|' + x.id] != null).map((x) => (by[s.id + '|' + x.id] / x.max) * 100); return { s, c: classify(p, th) }; });
    const evs = students.length ? await db.evals.where('studentId').anyOf(students.map((x) => x.id)).toArray() : []; const sess = await db.sessions.where('classId').equals(cur).toArray();
    const att = sess.length ? await db.attendance.where('sessionId').anyOf(sess.map((x) => x.id)).toArray() : []; const beh = {};
    students.forEach((x) => { beh[x.id] = { p: 0, n: 0, ab: 0 }; }); evs.forEach((e) => { const b = beh[e.studentId]; if (b) { if (e.type === 'p') b.p++; else if (e.type === 'n') b.n++; } }); att.forEach((a) => { const b = beh[a.studentId]; if (b && a.status === 1) b.ab++; });
    return { ass, rows, by, students, beh };
  }, [cur, th.en, th.ma, th.su], null);
  async function addAssessment() { const v = t.trim(), m = parseFloat(mx); if (!v || !(m > 0)) { notify('اكتب العنوان والدرجة الكبرى'); return; } const id = await db.assessments.add({ classId: cur, title: v, max: m, date: todayISO() }); setT(''); setAdding(false); setEnter({ id, title: v, max: m }); }
  const k = (key) => (data ? data.rows.filter((r) => r.c && r.c.k === key).length : 0);
  const shown = data ? data.rows.filter((r) => filter === 'all' || (r.c && r.c.k === filter) || (filter === 'none' && !r.c)) : [];
  const ranked = ['en', 'ma', 'su', 're'].reduce((a, x) => a + k(x), 0);
  const list = sortLv ? [...shown].sort((a, b) => (b.c ? b.c.mean : -1) - (a.c ? a.c.mean : -1)) : shown;
  async function saveCell(st, a, el) {
    const old = data.by[st.id + '|' + a.id]; const raw = el.value.trim(); const ex = await db.scores.where('[assessmentId+studentId]').equals([a.id, st.id]).first();
    if (raw === '') { if (ex) await db.scores.delete(ex.id); return; }
    const v = parseFloat(raw); if (!(v >= 0 && v <= a.max)) { notify('الدرجة يجب أن تكون بين 0 و ' + a.max); el.value = old != null ? old : ''; return; }
    if (old === v) return; if (ex) await db.scores.update(ex.id, { score: v }); else await db.scores.add({ assessmentId: a.id, studentId: st.id, score: v });
  }
  const copyNames = async () => { try { await navigator.clipboard.writeText(list.map((r) => r.s.name).join('\n')); notify('نُسخت ' + list.length + ' أسماء'); } catch (e) { notify('تعذّر النسخ'); } };
  return <><Top title="المستويات" sub="التقويمات والتصنيف" right={<button class="iconbtn press" aria-label="ضبط حدود التصنيف" onClick={() => setFilter(filter === 'th' ? 'all' : 'th')}><Icon d="M4 6h16M4 12h16M4 18h16" /></button>}>{classes.length > 0 && <>
      <ClassPick classes={classes} value={cur} onChange={setCid} />
      {ranked > 0 && <div class="dist" role="img" aria-label="توزيع المستويات">{['en', 'ma', 'su', 're'].map((x) => k(x) > 0 && <i key={x} class={'d-' + x} style={'flex:' + k(x)} />)}</div>}
      <div class="lv4">{['en', 'ma', 'su', 're'].map((x) => <button key={x} class={'lv press d-' + x} aria-pressed={filter === x} onClick={() => setFilter(filter === x ? 'all' : x)}><b>{k(x)}</b><span>{KIND[x][0]}</span></button>)}</div></>}</Top>
    <div class="body">{classes.length === 0 ? <NoClass go={go} /> : <>
      {filter === 'th' && <ThresholdCard th={th} />}
      <input ref={gfile} type="file" accept=".xlsx,.xls,.csv" hidden onChange={async (e) => { const f = e.target.files[0]; e.target.value = ''; if (!f) return; try { const r = parseGrades(await f.arrayBuffer()); if (!r) { notify('لم أجد عمود الأسماء وأعمدة الدرجات في الملف'); return; } setGi(r); } catch (err) { notify('تعذّرت قراءة الملف'); } }} />
      <div class="row"><h2 class="h2 grow">الدرجات</h2><button class="iconbtn press" aria-label="المزيد: تصدير واستيراد" onClick={() => setMore(true)}><Icon d="M5 12h.01M12 12h.01M19 12h.01" sw={3.5} /></button><button class="btn acc sm press" onClick={() => setAdding(true)}>+ تقويم</button></div>
      {data && data.ass.length === 0 && <p class="muted">أضف أول تقويم (اختبار قصير أو نشاط) ثم أدخل الدرجات. يظهر التصنيف بعد تسجيل درجة واحدة على الأقل.</p>}
      {data && <><div class="row"><h2 class="h2 grow">الطلاب{filter !== 'all' && filter !== 'th' ? ' · ' + (KIND[filter] ? KIND[filter][0] : 'بلا درجات') : ''}</h2>
        {KIND[filter] && list.length > 0 && <button class="btn alt sm press" onClick={copyNames}>نسخ الأسماء</button>}<button class="btn alt sm press" aria-pressed={sortLv} style={sortLv ? 'background:var(--selbg)' : ''} onClick={() => setSortLv(!sortLv)}>ترتيب بالدرجة</button></div>
        <div class="gtw"><table class="gt"><thead><tr><th class="gn">الطالب</th>{data.ass.map((x) => <th key={x.id}><button class="gh press" onClick={() => setEnter(x)} aria-label={'تعديل ' + x.title}><span>{x.title}</span><small>من {x.max}</small></button></th>)}<th class="gl">المستوى</th><th class="gb">المشاركة</th></tr></thead>
          <tbody>{list.map(({ s, c }) => <tr key={s.id}><td class="gn"><button class="gname press" onClick={() => go('student', { id: s.id, back: 'levels' })}><i class={'dot' + (c ? ' d-' + c.k : '')} />{short(s.name)}</button></td>
            {data.ass.map((x) => { const v = data.by[s.id + '|' + x.id]; return <td key={x.id + '-' + v}><input class="gc" type="number" inputmode="decimal" min="0" max={x.max} aria-label={'درجة ' + s.name + ' في ' + x.title} defaultValue={v != null ? v : ''} onBlur={(e) => saveCell(s, x, e.target)} /></td>; })}
            <td class="gl">{c ? <span class={'chip ' + KIND[c.k][1]}>{c.mean}%{c.tr === 'up' ? <b class="tru" aria-label="في تحسّن"> ↑</b> : c.tr === 'down' ? <b class="trd" aria-label="في تراجع"> ↓</b> : null}</span> : <span class="muted">—</span>}</td>{(() => { const b = data.beh[s.id] || { p: 0, n: 0, ab: 0 }; return <td class="gb">{b.p + b.n + b.ab === 0 ? <span class="muted">—</span> : <><b class="tru">+{b.p}</b> <b class="trd">−{b.n}</b>{b.ab > 0 && <span class="gab" title="غياب"> غ{b.ab}</span>}</>}</td>; })()}</tr>)}</tbody></table></div>
        {(() => { const c = missingOf(data.ass, data.students, data.by, settings.exempt || {}).reduce((a, r) => a + r.miss.length, 0); return data.ass.length > 0 && <button class="btn alt sm press" onClick={() => setMis(true)}>من لم يختبر ({c})</button>; })()}
        <div style="display:flex;gap:8px"><button class="btn alt sm press grow" disabled={!list.some((r) => r.c && (r.c.k === 'su' || r.c.k === 're')) && !data.rows.some((r) => r.c && (r.c.k === 'su' || r.c.k === 're'))} onClick={() => setRem(true)}>مجموعات علاجية</button><button class="btn alt sm press grow" disabled={ranked === 0} onClick={() => setRep(true)}>تقرير الشعبة</button></div>
        {data.ass.length > 0 && <p class="muted" style="font-size:13px;margin:0">اكتب الدرجة في الخانة مباشرة، وتُحفظ تلقائيًا. اضغط عنوان العمود لإدخال الدرجات لكل الشعبة أو حذف التقويم.</p>}</>}</>}
    </div>
    {mis && data && <MissingSheet data={data} ex={settings.exempt || {}} close={() => setMis(false)} notify={notify} />}
    {rem && data && <RemedialSheet rows={data.rows} close={() => setRem(false)} notify={notify} />}
    {rep && data && <ReportSheet rows={data.rows} ass={data.ass} by={data.by} cname={(classes.find((c) => c.id === cur) || {}).name || ''} th={th} close={() => setRep(false)} notify={notify} />}
    {more && <Sheet onClose={() => setMore(false)}><h2 class="h2">تصدير واستيراد</h2>
      <button class="btn alt press" onClick={async () => { setMore(false); await exportClassExcel(cur, th); notify('نُزّل ملف Excel'); }}><Icon d={P.down} size={20} /><span>تصدير الشعبة إلى Excel</span></button>
      <button class="btn alt press" onClick={() => { setMore(false); gfile.current.click(); }}><Icon d={P.down} size={20} /><span>استيراد درجات من Excel</span></button>
      <button class="btn alt press" onClick={() => { setMore(false); download(gradesTemplate((data ? data.students : []).map((x) => x.name)), 'نموذج الدرجات.xlsx'); notify('نُزّل النموذج'); }}>تنزيل نموذج الاستيراد</button></Sheet>}
    {adding && <Sheet onClose={() => setAdding(false)}><h2 class="h2">تقويم جديد</h2><label class="field"><input autofocus aria-label="عنوان التقويم" placeholder="مثال: اختبار قصير 1" value={t} onInput={(e) => setT(e.target.value)} /></label>
      <label class="field"><span style="white-space:nowrap">الدرجة الكبرى</span><input type="number" inputmode="decimal" aria-label="الدرجة الكبرى" value={mx} onInput={(e) => setMx(e.target.value)} /></label><button class="btn press" onClick={addAssessment}>التالي: إدخال الدرجات</button></Sheet>}
    {gi && data && <GradesImport parsed={gi} students={data.students} cur={cur} close={() => setGi(null)} notify={notify} />}
    {enter && data && <ScoreSheet a={enter} students={data.students} by={data.by} close={() => setEnter(null)} notify={notify} />}</>;
}
function RemedialSheet({ rows, close, notify }) {
  const [size, setSize] = useState(4); const [lead, setLead] = useState(true); const [seed, setSeed] = useState(1);
  const need = rows.filter((r) => r.c && (r.c.k === 'su' || r.c.k === 're')).sort((a, b) => a.c.mean - b.c.mean);
  const peers = rows.filter((r) => r.c && (r.c.k === 'en' || r.c.k === 'ma')).sort((a, b) => b.c.mean - a.c.mean);
  const n = Math.max(1, Math.ceil(need.length / size)); const groups = Array.from({ length: n }, () => []); const base = Math.floor(need.length / n), extra = need.length % n; let k = 0;
  groups.forEach((g, i) => { const c = base + (i < extra ? 1 : 0); g.push(...need.slice(k, k + c)); k += c; });
  const rnd = (i) => { const x = Math.sin(seed * 9301 + i * 49297) * 233280; return x - Math.floor(x); };
  const pool = peers.map((p, i) => ({ p, r: rnd(i) })).sort((a, b) => b.p.c.mean - a.p.c.mean); const top = pool.slice(0, Math.max(n, Math.min(pool.length, n * 2))).sort((a, b) => a.r - b.r).map((x) => x.p);
  const leaders = groups.map((_, i) => (lead && top.length ? top[i % top.length] : null));
  const text = groups.map((g, i) => 'المجموعة ' + (i + 1) + (leaders[i] ? ' (قائد: ' + short(leaders[i].s.name) + ')' : '') + ':\n' + g.map((r) => '- ' + r.s.name).join('\n')).join('\n\n');
  return <Sheet onClose={close}><h2 class="h2">مجموعات علاجية</h2>
    {need.length === 0 ? <p class="muted">لا يوجد طلاب في «يحتاج دعمًا» أو «علاجي» بعد.</p> : <>
      <div class="muted" style="margin:0">{need.length} طالبًا يحتاجون دعمًا. المتقاربون في المستوى معًا، والمجموعات متساوية العدد.</div>
      <div class="row"><span class="grow" style="font-weight:700">أعضاء المجموعة</span>{[3, 4, 5].map((x) => <button key={x} class="btn alt sm press" aria-pressed={size === x} style={size === x ? 'background:var(--selbg)' : ''} onClick={() => setSize(x)}>{x}</button>)}</div>
      <label class="row" style="gap:8px"><input type="checkbox" checked={lead} onChange={() => setLead(!lead)} style="width:22px;height:22px" /><span class="grow" style="font-weight:700">قائد لكل مجموعة من الإثرائيين والمتمكنين</span>{lead && <button class="btn alt sm press" onClick={(e) => { e.preventDefault(); setSeed(seed + 1); }}>غيّر القادة</button>}</label>
      {groups.map((g, i) => <div key={i} class="card" style="gap:6px;padding:12px"><b>المجموعة {i + 1}</b>{leaders[i] && <div style="font-weight:700;color:var(--ma-f)">★ القائد: {short(leaders[i].s.name)}</div>}
        {g.map((r) => <div key={r.s.id} class="row" style="gap:8px"><i class={'dot d-' + r.c.k} /><span class="grow">{short(r.s.name)}</span><span class="muted" style="font-size:13px">{r.c.mean}%</span></div>)}</div>)}
      <button class="btn press" onClick={async () => { try { await navigator.clipboard.writeText(text); notify('نُسخت المجموعات'); } catch (e) { notify('تعذّر النسخ'); } }}>نسخ المجموعات</button></>}</Sheet>;
}
function ReportSheet({ rows, ass, by, cname, th, close, notify }) {
  const ranked = rows.filter((r) => r.c); const cnt = (k) => ranked.filter((r) => r.c.k === k).length; const mean = ranked.length ? Math.round(ranked.reduce((a, r) => a + r.c.mean, 0) / ranked.length) : 0;
  const hi = ranked.reduce((m, r) => (!m || r.c.mean > m.c.mean ? r : m), null), lo = ranked.reduce((m, r) => (!m || r.c.mean < m.c.mean ? r : m), null);
  const mastery = ranked.length ? Math.round(((cnt('en') + cnt('ma')) / ranked.length) * 100) : 0;
  const per = ass.map((a) => { const v = rows.map((r) => by[r.s.id + '|' + a.id]).filter((x) => x != null); return { t: a.title, n: v.length, m: v.length ? Math.round((v.reduce((x, y) => x + y, 0) / v.length / a.max) * 100) : null }; });
  const D = new Date().toLocaleDateString('ar-OM-u-nu-latn', { day: 'numeric', month: 'long', year: 'numeric' });
  function png() {
    const W = 1080, rowsN = per.length, H = 760 + rowsN * 64 + 80; const c = document.createElement('canvas'); c.width = W; c.height = H; const x = c.getContext('2d'); const ff = getComputedStyle(document.body).fontFamily;
    x.direction = 'rtl'; x.textAlign = 'right'; x.fillStyle = '#F4F6FB'; x.fillRect(0, 0, W, H); x.fillStyle = '#3B6CA8'; x.fillRect(0, 0, W, 200);
    const T = (t, px, py, sz, col, w = 800, al = 'right') => { x.font = w + ' ' + sz + 'px ' + ff; x.fillStyle = col; x.textAlign = al; x.fillText(t, px, py); };
    T('تقرير الشعبة ' + clsLbl(cname), W - 60, 100, 56, '#fff'); T(D + ' · ' + ranked.length + ' طالبًا مصنّفًا', W - 60, 160, 32, '#DCE6F5', 600);
    const box = (i, label, val, col) => { const bw = 230, gx = 20, px = W - 60 - (i + 1) * bw - i * gx; x.fillStyle = '#fff'; x.beginPath(); x.roundRect(px, 240, bw, 170, 28); x.fill(); T(String(val), px + bw / 2, 330, 64, col, 800, 'center'); T(label, px + bw / 2, 385, 28, '#5A6475', 700, 'center'); };
    box(0, 'المتوسط', mean + '%', '#1F2A44'); box(1, 'نسبة الإتقان', mastery + '%', '#1B8A4B'); box(2, 'أعلى متوسط', hi ? hi.c.mean + '%' : '—', '#3B6CA8'); box(3, 'أدنى متوسط', lo ? lo.c.mean + '%' : '—', '#C0392B');
    T('توزيع المستويات', W - 60, 480, 38, '#1F2A44'); const lv = [['en', 'إثرائي', '#5B8DEF'], ['ma', 'متمكن', '#3DB985'], ['su', 'يحتاج دعمًا', '#E0A93B'], ['re', 'علاجي', '#E2705F']];
    let px = W - 60; const tot = ranked.length || 1; lv.forEach(([k, l, col]) => { const w = Math.max(cnt(k) ? 8 : 0, (cnt(k) / tot) * 960); if (w) { x.fillStyle = col; x.beginPath(); x.roundRect(px - w, 510, w, 44, 10); x.fill(); } px -= w + 6; });
    lv.forEach(([k, l, col], i) => { const lx = W - 60 - i * 240; x.fillStyle = col; x.fillRect(lx - 24, 590, 24, 24); T(l + ' ' + cnt(k), lx - 34, 612, 30, '#1F2A44', 700); });
    T('متوسط كل تقويم', W - 60, 700, 38, '#1F2A44'); per.forEach((p, i) => { const y = 740 + i * 64; T(p.t, W - 60, y + 36, 30, '#1F2A44', 700); T(p.m == null ? '—' : p.m + '%', 60, y + 36, 32, '#3B6CA8', 800, 'left'); const bw = 420; x.fillStyle = '#E3E8F2'; x.beginPath(); x.roundRect(190, y + 12, bw, 26, 13); x.fill(); if (p.m != null) { x.fillStyle = '#3B6CA8'; x.beginPath(); x.roundRect(190 + bw - (bw * p.m) / 100, y + 12, Math.max(10, (bw * p.m) / 100), 26, 13); x.fill(); } });
    T('مرافق الحصة', W / 2, H - 30, 24, '#8A93A6', 600, 'center');
    c.toBlob((b) => { if (b) { download(b, 'تقرير الشعبة ' + cname.replace(/[\\/]/g, '-') + '.png'); notify('نُزّلت صورة التقرير'); } }, 'image/png');
  }
  return <Sheet onClose={close}><h2 class="h2">تقرير الشعبة {clsLbl(cname)}</h2>
    {ranked.length === 0 ? <p class="muted">أدخل درجات أولًا ليظهر التقرير.</p> : <>
      <div class="lv4" style="grid-template-columns:repeat(2,1fr)"><div class="lv"><b>{mean}%</b><span>المتوسط</span></div><div class="lv"><b>{mastery}%</b><span>نسبة الإتقان (إثرائي + متمكن)</span></div>
        <div class="lv"><b>{hi ? hi.c.mean + '%' : '—'}</b><span>أعلى متوسط{hi ? ': ' + short(hi.s.name) : ''}</span></div><div class="lv"><b>{lo ? lo.c.mean + '%' : '—'}</b><span>أدنى متوسط{lo ? ': ' + short(lo.s.name) : ''}</span></div></div>
      <div class="dist" role="img" aria-label="توزيع المستويات">{['en', 'ma', 'su', 're'].map((k) => cnt(k) > 0 && <i key={k} class={'d-' + k} style={'flex:' + cnt(k)} />)}</div>
      <div class="muted" style="margin:0">{['en', 'ma', 'su', 're'].map((k) => KIND[k][0] + ' ' + cnt(k)).join(' · ')}</div>
      {per.map((p, i) => <div key={i} class="row" style="gap:8px"><span class="grow" style="font-weight:700">{p.t}</span><b>{p.m == null ? '—' : p.m + '%'}</b></div>)}
      <button class="btn press" onClick={png}>حفظ التقرير كصورة</button></>}</Sheet>;
}
function matchStudent(name, students) {
  const n = norm(name); let f = students.find((s) => norm(s.name) === n); if (f) return f;
  const t = name.split(/\s+/).map(norm).filter(Boolean);
  const hits = students.filter((s) => { const u = s.name.split(/\s+/).map(norm); const [a, b] = t.length <= u.length ? [t, u] : [u, t]; return a.length >= 2 && a.every((w) => b.indexOf(w) >= 0); });
  return hits.length === 1 ? hits[0] : null;
}
function GradesImport({ parsed, students, cur, close, notify }) {
  const guess = (c) => c.max || [5, 10, 15, 20, 25, 30, 40, 50, 100].find((x) => x >= c.top) || Math.ceil(c.top);
  const [cols, setCols] = useState(() => parsed.cols.map((c) => ({ ...c, on: true, t: c.title, m: String(guess(c)) })));
  const set = (i, o) => setCols(cols.map((c, j) => (j === i ? { ...c, ...o } : c)));
  const map = parsed.names.map((n) => matchStudent(n, students)); const un = parsed.names.filter((_, i) => !map[i]);
  const matched = map.filter(Boolean).length;
  async function go() {
    const use = cols.filter((c) => c.on); if (!use.length) { notify('اختر تقويمًا واحدًا على الأقل'); return; }
    for (const c of use) { const m = parseFloat(c.m); if (!c.t.trim() || !(m > 0)) { notify('أكمل عنوان ' + (c.t || 'التقويم') + ' ودرجته الكبرى'); return; } if (c.top > m) { notify('في «' + c.t + '» درجة أعلى من الدرجة الكبرى ' + m); return; } }
    const old = await db.assessments.where('classId').equals(cur).toArray(); let made = 0, upd = 0;
    for (const c of use) {
      const title = c.t.trim(), max = parseFloat(c.m); const ex = old.find((x) => x.title === title); let id;
      if (ex) { id = ex.id; await db.assessments.update(id, { max }); await db.scores.where('assessmentId').equals(id).delete(); upd++; } else { id = await db.assessments.add({ classId: cur, title, max, date: todayISO() }); made++; }
      const rows = []; parsed.names.forEach((_, i) => { const st = map[i], v = c.vals[i]; if (st && v != null) rows.push({ assessmentId: id, studentId: st.id, score: v }); });
      if (rows.length) await db.scores.bulkAdd(rows);
    }
    notify('تم استيراد ' + made + ' تقويم' + (upd ? ' وتحديث ' + upd : '')); close();
  }
  return <Sheet onClose={close}><h2 class="h2">استيراد درجات من Excel</h2>
    <div class="muted" style="margin:0">طُوبق {matched} من {parsed.names.length} طالبًا بالاسم{un.length > 0 ? '. لم يُطابق: ' + un.slice(0, 6).join('، ') + (un.length > 6 ? ' وغيرهم' : '') + ' (يُتجاهلون).' : '.'}</div>
    {cols.map((c, i) => <div key={i} class="card" style="gap:8px;padding:12px">
      <label class="row" style="gap:8px"><input type="checkbox" checked={c.on} onChange={() => set(i, { on: !c.on })} style="width:22px;height:22px" /><span class="grow" style="font-weight:800">عمود: {c.title}</span></label>
      {c.on && <><label class="field"><input aria-label="عنوان التقويم" value={c.t} onInput={(e) => set(i, { t: e.target.value })} /></label>
        <label class="field"><span style="white-space:nowrap">الدرجة الكبرى</span><input type="number" inputmode="decimal" aria-label="الدرجة الكبرى" value={c.m} onInput={(e) => set(i, { m: e.target.value })} /></label></>}
    </div>)}
    <div class="muted" style="margin:0;font-size:13px">إن وُجد تقويم بنفس العنوان في الشعبة تُستبدل درجاته بدل أن يتكرر.</div>
    <button class="btn press" disabled={matched === 0} onClick={go}>استيراد الدرجات</button></Sheet>;
}

function ThresholdCard({ th }) {
  const set = (key, v) => { const n = { ...th, [key]: Math.max(5, Math.min(100, v)) }; if (n.en <= n.ma) return; if (n.ma <= n.su) return; setSetting('th', n); };
  const Row = ({ k, label }) => <div class="row"><span class="grow" style="font-weight:700">{label}</span><button class="iconbtn press" aria-label="إنقاص" onClick={() => set(k, th[k] - 5)}>−</button><b style="min-width:48px;text-align:center;font-size:18px">{th[k]}%</b><button class="iconbtn press" aria-label="زيادة" onClick={() => set(k, th[k] + 5)}>+</button></div>;
  return <div class="card"><h2 class="h2">حدود التصنيف حسب المتوسط</h2><Row k="en" label="إثرائي من" /><Row k="ma" label="متمكن من" /><Row k="su" label="يحتاج دعمًا من" /><div class="muted" style="font-size:13px">ما دون الحد الأخير علاجي. هذه حدود افتراضية من اقتراحي، وليست من الوزارة، فعدّلها كما تراه.</div></div>;
}
function ScoreSheet({ a, students, by, close, notify }) {
  const [v, setV] = useState(() => Object.fromEntries(students.map((s) => [s.id, by[s.id + '|' + a.id] != null ? String(by[s.id + '|' + a.id]) : ''])));
  async function save() {
    for (const s of students) { const x = v[s.id]; if (x !== '' && !(parseFloat(x) >= 0 && parseFloat(x) <= a.max)) { notify('درجة ' + short(s.name) + ' يجب أن تكون بين 0 و ' + a.max); return; } }
    await db.transaction('rw', db.scores, async () => { await db.scores.where('assessmentId').equals(a.id).delete(); const rows = students.filter((s) => v[s.id] !== '').map((s) => ({ assessmentId: a.id, studentId: s.id, score: parseFloat(v[s.id]) })); if (rows.length) await db.scores.bulkAdd(rows); });
    notify('حُفظت الدرجات'); close();
  }
  return <Sheet onClose={close}><h2 class="h2">{a.title} · من {a.max}</h2><div class="muted" style="margin-top:-6px">اتركه فارغًا لمن لم يُقيَّم</div>
    {students.map((s) => <label key={s.id} class="row" style="min-height:52px"><span class="grow" style="font-weight:700">{short(s.name)}</span><input type="number" inputmode="decimal" min="0" max={a.max} aria-label={'درجة ' + s.name} value={v[s.id]} onInput={(e) => setV({ ...v, [s.id]: e.target.value })} style="width:96px;min-height:48px;border:2px solid var(--cb);border-radius:12px;background:var(--sf);text-align:center;font-size:18px;font-weight:800" /></label>)}
    <button class="btn press" onClick={save}>حفظ الدرجات</button><button class="btn alt sm press" style="color:var(--re-f)" onClick={async () => { await db.scores.where('assessmentId').equals(a.id).delete(); await db.assessments.delete(a.id); notify('حُذف التقويم'); close(); }}>حذف التقويم</button></Sheet>;
}

/* ---------------- Settings ---------------- */
function Settings({ notify, settings, applyTheme, go }) {
  const fileRef = useRef(); const [rs, setRs] = useState(null); const [wipe, setWipe] = useState(false); const [nm, setNm] = useState(settings.teacherName || '');
  async function restore(e) { const f = e.target.files[0]; e.target.value = ''; if (!f) return; try { const o = JSON.parse(await f.text()); if (!o || o.app !== 'muallim') throw new Error('الملف ليس نسخة احتياطية من هذا التطبيق'); setRs(o); } catch (err) { notify(err.message || 'تعذّرت قراءة الملف'); } }
  const th = settings.theme || 'auto';
  return <><Top title="الإعدادات" sub="المظهر والنسخ الاحتياطي" back={() => go('today')} />
    <div class="body">
      <section class="card"><h2 class="h2">اسمك</h2><label class="field"><input aria-label="اسم المعلم" placeholder="يظهر في التحية" value={nm} onInput={(e) => { setNm(e.target.value); setSetting('teacherName', e.target.value.trim()); }} /></label></section>
      <section class="card"><h2 class="h2">المظهر</h2><div class="seg">{[['auto', 'تلقائي'], ['light', 'فاتح'], ['dark', 'داكن']].map(([k, l]) => <button key={k} aria-pressed={th === k} onClick={() => { setSetting('theme', k); applyTheme(k); }}>{l}</button>)}</div></section>
      <section class="card"><h2 class="h2">النسخ الاحتياطي</h2><p class="muted" style="margin:0">ينزّل ملفًا بكل بياناتك. احفظه في مكان آمن، فهو غير مشفّر في هذه النسخة.</p>
        <input ref={fileRef} type="file" accept=".json" onChange={restore} hidden />
        <button class="btn sm press" onClick={() => shareBackup(notify)}>حفظ / مشاركة نسخة احتياطية</button>
        <div class="muted" style="margin:0;font-size:13px">{settings.lastBackup ? 'آخر نسخة: ' + settings.lastBackup + ' (قبل ' + daysSince(settings.lastBackup) + ' يومًا)' : 'لم تحفظ نسخة بعد.'} على الهاتف يظهر خيار الحفظ في Drive أو الإرسال عبر واتساب.</div>
        <button class="btn alt sm press" onClick={() => fileRef.current.click()}>استعادة من نسخة</button></section>
      <section class="card"><h2 class="h2">صفحة البداية</h2><div class="seg">{[[false, 'أظهرها عند الفتح'], [true, 'تخطَّها']].map(([k, l]) => <button key={String(k)} aria-pressed={!!settings.skipWelcome === k} onClick={() => setSetting('skipWelcome', k)}>{l}</button>)}</div><button class="btn alt sm press" onClick={() => go('about', { from: 'settings' })}>حول التطبيق</button></section>
      <section class="card" style="background:var(--selbg);color:var(--navf)"><h2 class="h2">خصوصية بياناتك</h2><span style="font-size:14px;line-height:1.7">أسماء الطلاب وحضورهم وتقييماتهم تبقى على هذا الجهاز فقط. لا حساب ولا خادم، ولا يُرسل شيء إلى أي جهة.</span></section>
      <button class="btn alt sm press" style="color:var(--re-f);border-color:var(--re-f)" onClick={() => setWipe(true)}>مسح كل البيانات من هذا الهاتف</button>
    </div>
    {rs && <Sheet onClose={() => setRs(null)}><h2 class="h2">استعادة هذه النسخة؟</h2>
      <p class="muted" style="margin:0">تاريخ النسخة: {rs.at ? new Date(rs.at).toLocaleString('ar-OM-u-nu-latn') : 'غير معروف'}. فيها {(rs.classes || []).length} شعبة و{(rs.students || []).length} طالبًا و{(rs.sessions || []).length} حصة.</p>
      <p style="margin:0;color:var(--re-f);font-weight:700">ستُستبدل بياناتك الحالية بها بالكامل.</p>
      <button class="btn press" style="background:var(--re-f);color:#fff" onClick={async () => { try { await importAll(rs); setRs(null); notify('استُعيدت النسخة'); } catch (err) { notify(err.message || 'تعذّرت الاستعادة'); } }}>نعم، استبدل بياناتي</button><button class="btn alt sm press" onClick={() => setRs(null)}>إلغاء</button></Sheet>}
    {wipe && <Sheet onClose={() => setWipe(false)}><h2 class="h2">مسح كل البيانات؟</h2><p class="muted" style="margin:0">ستُحذف الشعب والطلاب والحصص والتقييمات نهائيًا. نزّل نسخة احتياطية أولًا إن كنت تريدها.</p>
      <button class="btn press" style="background:var(--re-f);color:#fff" onClick={async () => { await wipeAll(); setWipe(false); notify('مُسحت البيانات'); }}>نعم، امسح</button><button class="btn alt sm press" onClick={() => setWipe(false)}>إلغاء</button></Sheet>}
  </>;
}

/* ---------------- Shell ---------------- */
export function App() {
  const [r, setR] = useState({ n: 'welcome' }); const [toast, setToast] = useState('');
  const rows = useLive(() => db.settings.toArray(), [], null); const settingsRows = rows || [];
  const stats = useLive(async () => { const c = await db.classes.count(); const s = await db.students.count(); return c ? { c, s } : null; }, [], null);
  const booted = useRef(false);
  const settings = Object.fromEntries(settingsRows.map((s) => [s.key, s.value]));
  const applyTheme = (k) => { const dark = k === 'dark' || (k !== 'light' && window.matchMedia('(prefers-color-scheme: dark)').matches); document.documentElement.dataset.theme = dark ? 'dark' : 'light'; };
  useEffect(() => { applyTheme(settings.theme || 'auto'); }, [settings.theme]);
  useEffect(() => { if (rows && !booted.current) { booted.current = true; if (settings.skipWelcome) setR({ n: 'session' }); } }, [rows]);
  useEffect(() => { if (navigator.storage && navigator.storage.persist) navigator.storage.persist().catch(() => {}); }, []);
  const go = (n, p = {}) => setR({ n, ...p });
  const notify = (m) => { setToast(m); clearTimeout(notify.t); notify.t = setTimeout(() => setToast(''), 2600); };
  const tab = r.n === 'student' ? (r.back || 'search') : (r.n === 'search' || r.n === 'settings' || r.n === 'timetable' || r.n === 'plan') ? 'today' : r.n;
  const tabs = [['today', 'اليوم', P.cal], ['classes', 'الصفوف', P.users], ['session', 'الحصة', P.grid], ['levels', 'المستويات', P.chart]];
  if (!rows) return null;
  if (r.n === 'welcome') return <Welcome go={go} date={dateLabel()} stats={stats} skip={!!settings.skipWelcome} setSkip={(v) => setSetting('skipWelcome', v)} />;
  if (r.n === 'about') return <About go={go} from={r.from} />;
  return <>
    {r.n === 'today' && <Today go={go} settings={settings} notify={notify} />}
    {r.n === 'classes' && <Classes go={go} notify={notify} />}
    {r.n === 'session' && <Session classId={r.classId} period={r.period} go={go} notify={notify} settings={settings} />}
    {r.n === 'search' && <Search go={go} />}
    {r.n === 'plan' && <PlanScreen go={go} notify={notify} settings={settings} classId={r.classId} />}
    {r.n === 'timetable' && <Timetable go={go} notify={notify} settings={settings} />}
    {r.n === 'student' && <Student id={r.id} go={go} notify={notify} back={r.back} />}
    {r.n === 'levels' && <Levels go={go} notify={notify} settings={settings} />}
    {r.n === 'settings' && <Settings notify={notify} settings={settings} applyTheme={applyTheme} go={go} />}
    {toast && <div role="status" aria-live="polite" style="position:fixed;inset-inline:20px;top:calc(12px + env(safe-area-inset-top));max-width:520px;margin:0 auto;background:var(--tb);color:var(--tf);border-radius:14px;padding:12px 16px;font-weight:700;text-align:center;z-index:20">{toast}</div>}
    <nav class="nav" aria-label="التنقل الرئيسي">{tabs.map(([k, l, d]) => <button key={k} class={'press' + (k === 'session' ? ' mid' : '')} aria-current={tab === k ? 'page' : undefined} onClick={() => go(k)}><Icon d={d} /><span>{l}</span></button>)}</nav>
  </>;
}
