const SEATS = ['p','p','p','t','p','p','a','p','p','p','p','p','t','p','a'];
const Logo = () => <svg width="34" height="34" viewBox="0 0 34 34" aria-hidden="true"><rect x="1.5" y="1.5" width="31" height="31" rx="10" fill="none" stroke="#7FD6A6" stroke-width="3" /><circle cx="17" cy="17" r="6" fill="#7FD6A6" /></svg>;
const Arrow = () => <svg width="22" height="22" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.6" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M15 5l-7 7 7 7" /></svg>;

export function Welcome({ go, date, stats, skip, setSkip }) {
  return <div class="wl"><main class="wl-in">
    <div class="wl-brand"><Logo /><span>مرافق الحصة</span></div>
    <div class="wl-seats" aria-hidden="true">{SEATS.map((s, i) => <span key={i} class={'wl-seat ' + s} style={'--i:' + i}><i /></span>)}</div>
    <div class="wl-date">{date}</div>
    <h1>حصتك وطلابك في هاتفك</h1>
    <p>الحضور والتقييم السلوكي والمجموعات والدرجات والتقارير، لكل شعبة من شعبك.</p>
    {stats && <div class="wl-stat"><span>{stats.c === 1 ? 'شعبة واحدة' : stats.c === 2 ? 'شعبتان' : stats.c <= 10 ? stats.c + ' شعب' : stats.c + ' شعبة'}</span><span>{stats.s === 1 ? 'طالب واحد' : stats.s === 2 ? 'طالبان' : stats.s <= 10 ? stats.s + ' طلاب' : stats.s + ' طالبًا'}</span></div>}
    <div class="wl-sp" />
    <button class="wl-btn main" onClick={() => go('session')}><span>ادخل التطبيق</span><Arrow /></button>
    <button class="wl-btn line" onClick={() => go('about')}>حول</button>
    <label class="wl-chk"><input type="checkbox" checked={skip} onChange={(e) => setSkip(e.target.checked)} /><span>لا تُظهر هذه الصفحة عند فتح التطبيق</span></label>
    <div class="wl-priv">بيانات الطلاب تبقى على هاتفك فقط.</div>
  </main></div>;
}

export function About({ go, from }) {
  return <div class="wl"><main class="wl-in">
    <button class="wl-back" onClick={() => go(from || 'welcome')}><svg width="22" height="22" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.6" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M9 5l7 7-7 7" /></svg><span>رجوع</span></button>
    <div class="wl-brand"><Logo /><span>مرافق الحصة</span></div>
    <h1>حول التطبيق</h1>
    <p>تطبيق للمعلم وحده، يعمل على الهاتف، ويجمع الجدول وخطة الدروس والحضور والتقييم السلوكي والدرجات والتصنيف والتقارير.</p>
    <section class="wl-card"><h2>الإعداد والتطوير</h2><p style="color:var(--wc);font-weight:700">أ. وليد الهنائي</p><p style="color:var(--wc);font-weight:700">أ. محمود اليحيائي</p><p>مدرسة الباسط للتعليم الأساسي (8-10)</p></section>
    <section class="wl-card"><h2>بياناتك على هاتفك فقط</h2><ul><li>أسماء الطلاب وحضورهم وتقييماتهم ودرجاتهم تُحفظ على هذا الهاتف وحده.</li><li>لا حساب ولا خادم، ولا يُرسل شيء إلى أي جهة.</li><li>قوائم الطلاب تُستورد من ملفات Excel الخاصة بك.</li><li>إرسال تقرير ولي الأمر عبر واتساب يدوي، ولا تُحفظ أرقام أولياء الأمور.</li></ul></section>
    <div class="wl-sp" />
    <button class="wl-btn main" onClick={() => go('session')}><span>ادخل التطبيق</span><Arrow /></button>
  </main></div>;
}
