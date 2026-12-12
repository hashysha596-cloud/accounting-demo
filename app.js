



const EMBEDDED_PORT = (new URLSearchParams(location.search).get('port') || '').replace(/[^0-9]/g, '');
const DEFAULT_SERVER = EMBEDDED_PORT ? '' + EMBEDDED_PORT
  : ((window.desktopBridge && window.desktopBridge.defaultServerUrl) || '');
function serverUrl() {
  const stored = (localStorage.getItem('office_server_url') || '').replace(/\/$/, '');
  if (stored && !/local|127\.0\.0\.1/i.test(stored)) return stored; 
  return DEFAULT_SERVER;
}

function friendlyErr(e) {
  const m = (e && e.message) || '';
  if (e instanceof TypeError || /Failed to fetch|NetworkError|Network request failed/i.test(m)) return 'تعذّر الاتصال بالبرنامج. حاول مرة أخرى.';
  return m || 'حدث خطأ. حاول مرة أخرى.';
}
function setServerUrl(u) { localStorage.setItem('office_server_url', u.replace(/\/$/, '')); }
function token() { return localStorage.getItem('office_token') || ''; }
function myRole() { return localStorage.getItem('office_role') || 'user'; }

let previewAsAccountant = false;
function isAdmin() { return myRole() === 'admin' && !previewAsAccountant; }
function realAdmin() { return myRole() === 'admin'; }
function fmt(iso) { if (!iso) return ''; const p = String(iso).slice(0, 10).split('-'); return p.length === 3 ? `${p[2]}/${p[1]}/${p[0]}` : String(iso); }
function todayISO() { const d = new Date(); return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`; }
function money(n) { const v = Number(n || 0); return v < 0 ? '(' + Math.abs(v).toLocaleString('en-US') + ')' : v.toLocaleString('en-US'); }




function escapeHtml(s) { return String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c])); }
let TYPE_LABEL = { service: 'أتعاب', government_fee: 'رسوم حكومية', payment: 'دفعة', adjustment: 'تسوية', procedures: 'إجراءات', tax: 'ضرائب', establishment: 'تأسيس', discount: 'خصم', opening_balance: 'رصيد افتتاحي', office_expense: 'مصروف مكتب', accrued_settlement: 'سداد مستحق' };
// أنواع القيود من السيرفر (المدير يديرها من الإعدادات) — الخريطة الاحتياطية
// أعلاه هي نفس الأسماء الافتراضية إن تعذّر التحميل.
let entryTypesCache = [];
function typeBehaviorOf(key) {
  const t = (entryTypesCache || []).find(x => x.key === key);
  return t ? t.behavior : key;
}
async function loadEntryTypes(force) {
  if (entryTypesCache.length && !force) return entryTypesCache;
  try {
    const d = await api('/api/entry-types');
    entryTypesCache = d.rows || [];
    for (const t of entryTypesCache) TYPE_LABEL[t.key] = t.label;
  } catch (e) { /* تبقى الأسماء الافتراضية */ }
  return entryTypesCache;
}
// بيان الخصم ثابت واحترافي في كل مكان — لا يُبنى أبدًا من نص يكتبه المستخدم
// ولا تُضاف إليه أي لاحقة تلقائية.
const DISCOUNT_LABEL = 'خصم على الأتعاب المستحقة';
function discountLabel(pct) { const p = Number(pct); return p > 0 ? DISCOUNT_LABEL + ' — ' + p + '%' : DISCOUNT_LABEL; }
const DEPT_LABEL = { accounting: 'محاسبة', audit: 'مراجعة', tax: 'ضرائب', establishment: 'تأسيس' };
const DEPT_SHORT = { accounting: 'محاسبة', audit: 'مراجعة', tax: 'ضرائب', establishment: 'تأسيس' }; // لعمود القسم في الكشف المطبوع — سطر واحد
const EXPENSE_CLASS_LABEL = { operating: 'تشغيلي', ga: 'عمومي وإداري' };
const MONTHS_AR = ['يناير', 'فبراير', 'مارس', 'أبريل', 'مايو', 'يونيو', 'يوليو', 'أغسطس', 'سبتمبر', 'أكتوبر', 'نوفمبر', 'ديسمبر'];

// يعيد المحاولة عدة مرات إن كان السيرفر لسه بيجهّز، قبل إظهار أي خطأ.
// كل محاولة لها مهلة قصيرة (افتراضيًا 4 ثوانٍ) — حتى لا يبقى البرنامج
// على شاشة فاضية إن كان عنوان الاتصال المحفوظ لا يردّ.
async function api(path, opts = {}) {
  const retries = Number.isFinite(opts.retries) ? opts.retries : 7;
  const timeoutMs = Number.isFinite(opts.timeoutMs) ? opts.timeoutMs : 4000;
  for (let attempt = 0; attempt <= retries; attempt++) {
    const ctrl = new AbortController();
    const timer = setTimeout(() => ctrl.abort(), timeoutMs);
    try {
      const r = await fetch(serverUrl() + path, { ...opts, signal: ctrl.signal, headers: { 'Content-Type': 'application/json', ...(token() ? { Authorization: 'Bearer ' + token() } : {}), ...(opts.headers || {}) } });
      const data = await r.json().catch(() => ({}));
      if (!r.ok) throw new Error(data.error || ('خطأ ' + r.status));
      return data;
    } catch (e) {
      const net = e instanceof TypeError || e.name === 'AbortError' || /Failed to fetch|NetworkError|Network request failed|abort/i.test(e.message || '');
      if (net && attempt < retries) { await new Promise(res => setTimeout(res, 500)); continue; }
      throw new Error(friendlyErr(e));
    } finally { clearTimeout(timer); }
  }
}

// ---------- التفقيط: المبلغ بالحروف بالعربي (من المرجع) ----------
function tq(n) {
  n = Math.round(Math.abs(n)); if (!n) return 'صفر';
  const O = ['', 'واحد', 'اثنان', 'ثلاثة', 'أربعة', 'خمسة', 'ستة', 'سبعة', 'ثمانية', 'تسعة', 'عشرة', 'أحد عشر', 'اثنا عشر', 'ثلاثة عشر', 'أربعة عشر', 'خمسة عشر', 'ستة عشر', 'سبعة عشر', 'ثمانية عشر', 'تسعة عشر'];
  const T = ['', '', 'عشرون', 'ثلاثون', 'أربعون', 'خمسون', 'ستون', 'سبعون', 'ثمانون', 'تسعون'];
  const H = ['', 'مائة', 'مائتان', 'ثلاثمائة', 'أربعمائة', 'خمسمائة', 'ستمائة', 'سبعمائة', 'ثمانمائة', 'تسعمائة'];
  function b(x) { const p = [], h = Math.floor(x / 100), r = x % 100; if (h) p.push(H[h]); if (r) { if (r < 20) p.push(O[r]); else { const u = r % 10; if (u) p.push(O[u]); p.push(T[Math.floor(r / 10)]); } } return p.join(' و'); }
  function u(x, one, two, pl, sg) { return x === 1 ? one : x === 2 ? two : b(x) + (x <= 10 ? ' ' + pl : (x % 100 === 0 ? ' ' + sg : ' ' + sg + 'ًا')); }
  const m = Math.floor(n / 1e6), k = Math.floor(n % 1e6 / 1e3), r = n % 1e3, o = [];
  if (m) o.push(u(m, 'مليون', 'مليونان', 'ملايين', 'مليون'));
  if (k) o.push(u(k, 'ألف', 'ألفان', 'آلاف', 'ألف'));
  if (r) o.push(b(r));
  return o.join(' و');
}
function tqline(n) { n = Math.abs(Number(n) || 0); return n ? '<p style="margin:8px 0 0">فقط ' + tq(n) + ' جنيه مصري لا غير.</p>' : ''; }

// ---------- الحالة ----------
let currentClient = null, currentClientId = null, servicesCache = [], settingsCache = null, editMode = false, paymentMethodsCache = [];
let stmtState = { clientId: null, from: '', to: '', number: null };
let overlayMode = 'statement'; // 'statement' أو 'doc' (فاتورة/إيصال) أو 'dashboard' أو 'statements'
let dashData = null; // آخر بيانات لوحة المدير (لتقرير الطباعة)
let pendingAttach = []; // صور مختارة في نموذج القيد الجديد، تُرفع بعد حفظ القيد
let expenseItemsCache = []; // بنود مصروفات المكتب (للقائمة المنسدلة في اليومية)

// ---------- محدد الفترة المشترك (اليومية + لوحة المدير) ----------
// حالة واحدة يعيش فيها الاختيار؛ تغييرها في أي صفحة يعيد تحميل الصفحتين.
let sharedPeriod = { preset: 'month', from: '', to: '' }; // month = الشهر الحالي
function periodRange() {
  const n = new Date(), y = n.getFullYear(), m = n.getMonth() + 1;
  const mk = (yy, mm) => yy + '-' + String(mm).padStart(2, '0');
  const lastDay = (yy, mm) => new Date(yy, mm, 0).getDate();
  if (sharedPeriod.preset === 'today') return { from: todayISO(), to: todayISO() };
  if (sharedPeriod.preset === 'month') return { from: mk(y, m) + '-01', to: mk(y, m) + '-' + lastDay(y, m) };
  if (sharedPeriod.preset === 'last') { const d = new Date(y, m - 2, 1); return { from: mk(d.getFullYear(), d.getMonth() + 1) + '-01', to: mk(d.getFullYear(), d.getMonth() + 1) + '-' + lastDay(d.getFullYear(), d.getMonth() + 1) }; }
  return { from: sharedPeriod.from || '', to: sharedPeriod.to || '' };
}
function periodLabel() {
  const r = periodRange();
  if (sharedPeriod.preset === 'today') return 'اليوم ' + fmt(r.from);
  if (sharedPeriod.preset === 'month') return 'الشهر الحالي';
  if (sharedPeriod.preset === 'last') return 'الشهر الماضي';
  return (r.from ? 'من ' + fmt(r.from) : '') + (r.to ? ' إلى ' + fmt(r.to) : '');
}
// يبني محدد الفترة (قائمة + حقلي تاريخ للفترة المخصصة) داخل عنصر معيّن؛
// عند التغيير يُحدَّث الاختيار المشترك وتُعاد تحميل اليومية ولوحة المدير معًا.
function renderPeriodSelector(containerId) {
  const el = document.getElementById(containerId);
  if (!el) return;
  const p = sharedPeriod;
  const custom = p.preset === 'custom';
  el.innerHTML = `<span class="small muted">الفترة:</span>
    <select class="period-preset" style="width:auto;display:inline-block;min-width:150px">
      <option value="today"${p.preset === 'today' ? ' selected' : ''}>اليوم</option>
      <option value="month"${p.preset === 'month' ? ' selected' : ''}>الشهر الحالي</option>
      <option value="last"${p.preset === 'last' ? ' selected' : ''}>الشهر الماضي</option>
      <option value="custom"${custom ? ' selected' : ''}>فترة مخصصة</option>
    </select>
    <span class="period-custom"${custom ? '' : ' style="display:none"'}> من <input type="date" lang="en-GB" class="period-from" style="width:auto" value="${escapeHtml(p.from || '')}"> إلى <input type="date" lang="en-GB" class="period-to" style="width:auto" value="${escapeHtml(p.to || '')}"></span>`;
  el.querySelector('.period-preset').addEventListener('change', e => {
    sharedPeriod.preset = e.target.value;
    if (sharedPeriod.preset !== 'custom') { sharedPeriod.from = ''; sharedPeriod.to = ''; }
    syncPeriodSelectors();
    reloadPeriodPages();
  });
  el.querySelector('.period-from').addEventListener('change', e => { sharedPeriod.from = e.target.value; reloadPeriodPages(); });
  el.querySelector('.period-to').addEventListener('change', e => { sharedPeriod.to = e.target.value; reloadPeriodPages(); });
}
function syncPeriodSelectors() { renderPeriodSelector('journal-period'); renderPeriodSelector('home-period'); }
function reloadPeriodPages() {
  animateNext.home = true; animateNext.dashboard = true;
  const homeVisible = !document.getElementById('page-home').classList.contains('hidden');
  const journalVisible = !document.getElementById('page-journal').classList.contains('hidden');
  const dashVisible = !document.getElementById('page-dashboard').classList.contains('hidden');
  if (homeVisible) loadHome();
  if (journalVisible) loadJournal();
  if (dashVisible && isAdmin()) loadDashboard();
}

// ---------- رسائل داخل البرنامج + استعادة التركيز ----------
// نوافذ النظام (alert/confirm) كانت تفقد تركيز البرنامج أحيانًا فتتعطل
// الخانات حتى إعادة التشغيل — فكل الرسائل والتأكيدات الآن داخل الصفحة،
// وعند إغلاق أي نافذة داخلية يعود التركيز إلى آخر خانة كان المستخدم فيها.
let lastFocusEl = null;
document.addEventListener('focusin', e => { if (e.target && e.target !== document.body) lastFocusEl = e.target; });
function restoreFocus() {
  try {
    if (lastFocusEl && document.contains(lastFocusEl) && lastFocusEl.offsetParent !== null) { lastFocusEl.focus(); return; }
    const el = document.querySelector('#client-main input:not([type=hidden]), #client-main select, #client-main button') || document.querySelector('main:not(.hidden) input, main:not(.hidden) button');
    if (el) el.focus();
  } catch (e) {}
}
function uiAlert(msg) { return showMsgModal(String(msg || ''), false); }
function uiConfirm(msg) { return showMsgModal(String(msg || ''), true); }
function showMsgModal(msg, isConfirm) {
  return new Promise(resolve => {
    const modal = document.getElementById('msg-modal');
    const txt = document.getElementById('msg-text');
    const okBtn = document.getElementById('msg-ok-btn');
    const cancelBtn = document.getElementById('msg-cancel-btn');
    txt.textContent = msg;
    okBtn.textContent = isConfirm ? 'تأكيد' : 'حسنًا';
    cancelBtn.classList.toggle('hidden', !isConfirm);
    modal.classList.remove('hidden');
    const done = (val) => {
      modal.classList.add('hidden');
      okBtn.removeEventListener('click', onOk);
      cancelBtn.removeEventListener('click', onCancel);
      restoreFocus();
      resolve(val);
    };
    const onOk = () => done(true);
    const onCancel = () => done(false);
    okBtn.addEventListener('click', onOk);
    cancelBtn.addEventListener('click', onCancel);
    okBtn.focus();
  });
}

// ---------- المظهر: فاتح / داكن ----------
// أيقونات خطية لمبدّل المظهر وللقفل — بلا إيموجي
const THEME_ICON_MOON = '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M21 12.8A9 9 0 1 1 11.2 3 7 7 0 0 0 21 12.8Z"/></svg>';
const THEME_ICON_SUN = '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><circle cx="12" cy="12" r="4"/><path d="M12 2v2M12 20v2M4.9 4.9l1.4 1.4M17.7 17.7l1.4 1.4M2 12h2M20 12h2M4.9 19.1l1.4-1.4M17.7 6.3l1.4-1.4"/></svg>';
const LOCK_ICON = '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><rect x="4" y="10" width="16" height="11" rx="2"/><path d="M8 10V7a4 4 0 0 1 8 0v3"/></svg>';
function applyTheme(t) {
  document.documentElement.setAttribute('data-theme', t);
  try { localStorage.setItem('office_theme', t); } catch (e) {}
  const b = document.getElementById('theme-btn');
  if (b) { b.innerHTML = t === 'dark' ? THEME_ICON_SUN : THEME_ICON_MOON; b.title = t === 'dark' ? 'الوضع الفاتح' : 'الوضع الداكن'; }
}
window.toggleTheme = function () { applyTheme(document.documentElement.getAttribute('data-theme') === 'dark' ? 'light' : 'dark'); };
applyTheme(localStorage.getItem('office_theme') || 'light');


// ---------- طبقة الحركة والتفاعل ----------
// حركات هادئة موحّدة: عدّ الأرقام الرئيسية، رسوم تجيب عند التحويم والضغط،
// مؤشر قسم منزلق. تُطفأ من الإعدادات (على هذا الجهاز) أو من إعدادات الجهاز،
// وعند الإطفاء تظهر كل القيم والوجهات فورًا وبدقة. لا تلمس الحسابات أبدًا:
// النص النهائي مكتوب في الصفحة أصلًا، والحركة مجرد عرض.
function motionPref() { try { return localStorage.getItem('office_motion') === 'off' ? 'off' : 'on'; } catch (e) { return 'on'; } }
function osReducedMotion() { try { return window.matchMedia('(prefers-reduced-motion: reduce)').matches; } catch (e) { return false; } }
function motionEnabled() { return motionPref() === 'on' && !osReducedMotion(); }
const motionRafs = new Set();
const motionAnims = new Set();
function cancelAllMotion() {
  motionRafs.forEach(id => cancelAnimationFrame(id)); motionRafs.clear();
  motionAnims.forEach(a => { try { a.cancel(); } catch (e) {} }); motionAnims.clear();
  document.querySelectorAll('.countup').forEach(el => {
    const num = el.querySelector('.cu-num');
    if (num) num.textContent = cuFormat(Number(el.dataset.cuValue) || 0, el.dataset.cuFmt);
  });
}
function applyMotionPref() {
  if (motionEnabled()) document.documentElement.removeAttribute('data-motion');
  else { document.documentElement.setAttribute('data-motion', 'off'); cancelAllMotion(); hideChartTip(); }
  syncMotionSwitch();
}
function syncMotionSwitch() {
  const sw = document.getElementById('motion-switch');
  if (!sw) return;
  const os = osReducedMotion();
  sw.querySelectorAll('button').forEach(b => {
    b.classList.toggle('on', b.dataset.motionVal === motionPref());
    b.disabled = os;
    b.setAttribute('aria-pressed', b.dataset.motionVal === motionPref() ? 'true' : 'false');
  });
  const note = document.getElementById('motion-note');
  if (note) note.textContent = os
    ? 'الحركة متوقفة من إعدادات الجهاز نفسه.'
    : 'حركات هادئة للأرقام والرسوم والتنقل — على هذا الجهاز فقط.';
}
document.querySelectorAll('#motion-switch button').forEach(b => b.addEventListener('click', () => {
  try { localStorage.setItem('office_motion', b.dataset.motionVal); } catch (e) {}
  applyMotionPref();
}));
try { window.matchMedia('(prefers-reduced-motion: reduce)').addEventListener('change', applyMotionPref); } catch (e) {}

// عدّ الأرقام: مرة واحدة عند أول عرض وعند تغيير الفترة فقط.
const cuRegistry = new Map();
const animateNext = { home: true, dashboard: true, treasury: true };
const loadSeq = { home: 0, dashboard: 0, clients: 0 };
let clientsLoaded = false;
function cuDecimals(v) { const p = String(v).split('.')[1]; return Math.min(p ? p.length : 0, 3); }
function cuFormat(v, fmt) {
  if (fmt === 'int') return String(Math.round(v));
  const dec = cuDecimals(v);
  const s = Math.abs(v).toLocaleString('en-US', { minimumFractionDigits: dec, maximumFractionDigits: dec });
  return v < 0 ? '(' + s + ')' : s;
}
function cuHTML(key, value, opts) {
  const o = opts || {};
  const v = Number(value) || 0;
  const fmt = o.fmt || 'money';
  const suffix = o.suffix || '';
  const finalText = fmt === 'int' ? String(v) : money(v);
  return `<b class="${o.cls ? o.cls + ' ' : ''}countup" data-cu-key="${key}" data-cu-value="${v}" data-cu-fmt="${fmt}" aria-label="${escapeHtml(finalText + suffix)}"><span class="cu-num">${finalText}</span>${suffix ? (suffix === '%' ? '%' : ' ' + escapeHtml(suffix)) : ''}</b>`;
}
function runCountUps(container, animate) {
  if (!container) return;
  let idx = 0;
  container.querySelectorAll('.countup').forEach(el => {
    const key = el.dataset.cuKey;
    const target = Number(el.dataset.cuValue) || 0;
    const prev = cuRegistry.get(key);
    cuRegistry.set(key, target);
    const num = el.querySelector('.cu-num');
    if (!num) return;
    const finalText = el.dataset.cuFmt === 'int' ? String(target) : money(target);
    if (!animate || !motionEnabled() || target === 0 || prev === target) { num.textContent = finalText; return; }
    const from = prev === undefined ? 0 : prev;
    const delay = Math.min(idx * 40, 200); idx++;
    const dec = cuDecimals(target);
    const fmtMid = v => {
      if (el.dataset.cuFmt === 'int') return String(Math.round(v));
      const s = Math.abs(v).toLocaleString('en-US', { minimumFractionDigits: dec, maximumFractionDigits: dec });
      return v < 0 ? '(' + s + ')' : s;
    };
    let start = null;
    const step = ts => {
      if (!el.isConnected) return;
      if (start === null) start = ts + delay;
      const t = Math.min(Math.max((ts - start) / 650, 0), 1);
      const e = 1 - Math.pow(1 - t, 3);
      num.textContent = t >= 1 ? finalText : fmtMid(from + (target - from) * e);
      if (t < 1) { const id = requestAnimationFrame(step); motionRafs.add(id); }
    };
    const id = requestAnimationFrame(step); motionRafs.add(id);
  });
}
function animateBars(container) {
  if (!container || !motionEnabled()) return;
  let i = 0;
  container.querySelectorAll('.propbar span, .bar1, .ts-bar span').forEach(el => {
    const w = el.style.width;
    if (!w) return;
    try {
      const a = el.animate([{ width: '0%' }, { width: w }], { duration: 550, delay: Math.min(i * 30, 180), easing: 'cubic-bezier(.22,1,.36,1)', fill: 'backwards' });
      motionAnims.add(a); a.onfinish = a.oncancel = () => motionAnims.delete(a);
    } catch (e) {}
    i++;
  });
}

// تلميح موحّد للرسوم والعناصر القابلة للضغط — قيم دقيقة، بلا إعاقة للضغط.
function showChartTip(text, x, y) {
  const tip = document.getElementById('chart-tip');
  if (!tip || !text) return;
  tip.textContent = text;
  tip.classList.remove('hidden');
  const r = tip.getBoundingClientRect();
  let left = x + 14, top = y + 16;
  if (left + r.width > window.innerWidth - 8) left = x - r.width - 14;
  if (top + r.height > window.innerHeight - 8) top = y - r.height - 12;
  tip.style.left = Math.max(8, left) + 'px';
  tip.style.top = Math.max(8, top) + 'px';
}
function hideChartTip() { const tip = document.getElementById('chart-tip'); if (tip) tip.classList.add('hidden'); }
document.addEventListener('mouseover', e => {
  const el = e.target.closest ? e.target.closest('[data-tip]') : null;
  if (el) showChartTip(el.dataset.tip, e.clientX, e.clientY); else hideChartTip();
});
document.addEventListener('mouseout', e => { if (e.target.closest && e.target.closest('[data-tip]')) hideChartTip(); });
document.addEventListener('focusin', e => {
  const el = e.target.closest ? e.target.closest('[data-tip]') : null;
  if (el) { const r = el.getBoundingClientRect(); showChartTip(el.dataset.tip, r.left + r.width / 2, r.bottom); }
});
document.addEventListener('focusout', hideChartTip);
window.addEventListener('scroll', hideChartTip, true);
window.addEventListener('resize', () => { hideChartTip(); positionNavIndicator(); });

// وجهات الضغط — كل وجهة موجودة فعلًا، ولا يُدّعى أي تصفية غير موجودة.
let pendingFlash = null;
function consumePendingFlash() {
  if (!pendingFlash) return;
  const el = document.querySelector(pendingFlash);
  pendingFlash = null;
  if (!el) return;
  el.scrollIntoView({ block: 'center', behavior: motionEnabled() ? 'smooth' : 'auto' });
  el.classList.add('flash-target');
  setTimeout(() => el.classList.remove('flash-target'), 2400);
}
function drillToClient(id) {
  currentClientId = Number(id);
  showPage('clients');
}
function drillToMonth(label) {
  const m = String(label || '').match(/^(\d{1,2})\/(\d{4})$/);
  if (!m) return;
  const mm = String(Number(m[1])).padStart(2, '0');
  const last = new Date(Number(m[2]), Number(m[1]), 0).getDate();
  sharedPeriod = { preset: 'custom', from: `${m[2]}-${mm}-01`, to: `${m[2]}-${mm}-${last}` };
  animateNext.home = true; animateNext.dashboard = true;
  syncPeriodSelectors();
  const f = document.getElementById('journal-status-filter');
  if (f) f.value = 'all';
  showPage('journal');
}
function handleDrill(el) {
  const kind = el.dataset.drill;
  const id = el.dataset.drillId;
  hideChartTip();
  if (kind === 'month') drillToMonth(id);
  else if (kind === 'client') drillToClient(id);
  else if (kind === 'method') { pendingFlash = `[data-method-id="${id}"]`; showPage('treasury'); }
  else if (kind === 'cheque') { pendingFlash = `[data-cheque-id="${id}"]`; showPage('treasury'); }
  else if (kind === 'dept') { pendingFlash = `[data-department="${id}"]`; consumePendingFlash(); }
  else if (kind === 'alert') {
    const t = el.dataset.linkType;
    if (t === 'client') drillToClient(id);
    else if (t === 'cheque') { pendingFlash = `[data-cheque-id="${id}"]`; showPage('treasury'); }
    else if (t === 'treasury') showPage('treasury');
    else if (t === 'assets') showPage('assets');
  }
}
document.addEventListener('click', e => {
  const el = e.target.closest ? e.target.closest('[data-drill]') : null;
  if (el) handleDrill(el);
});
document.addEventListener('keydown', e => {
  if (e.key !== 'Enter' && e.key !== ' ') return;
  const el = e.target.closest ? e.target.closest('[data-drill][role="button"]') : null;
  if (el && el.tagName !== 'BUTTON') { e.preventDefault(); handleDrill(el); }
});
window.taskKey = function (e, kind, id) {
  if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); openHomeTask(kind, id); }
};

// مؤشر القسم النشط المنزلق تحت التبويبات.
function positionNavIndicator() {
  const nav = document.getElementById('top-nav');
  const pill = document.getElementById('nav-indicator');
  const active = nav ? nav.querySelector('.nav-item.on') : null;
  if (!nav || !pill || !active || active.offsetParent === null) return;
  pill.style.width = active.offsetWidth + 'px';
  pill.style.height = '3px';
  pill.style.transform = `translate(${active.offsetLeft}px, ${active.offsetTop + active.offsetHeight - 3}px)`;
  pill.style.opacity = '1';
  document.documentElement.classList.add('nav-ready');
}
if (document.fonts && document.fonts.ready) document.fonts.ready.then(() => positionNavIndicator());
// ظهور شريط التمرير يغيّر عرض الشريط العلوي — أعد ضبط المؤشر عند أي تغيّر في عرضه.
try {
  const navEl = document.getElementById('top-nav');
  if (navEl && window.ResizeObserver) new ResizeObserver(() => positionNavIndicator()).observe(navEl);
} catch (e) {}


// ---------- التنقل (هيدر علوي من صفين + مؤشر منزلق) ----------
const PAGES = ['home', 'journal', 'clients', 'dashboard', 'treasury', 'ledger', 'assets', 'services', 'activity', 'users', 'settings', 'alerts'];
let glStmtFilter = 'all'; // 'all' | 'income' | 'balance' — ضمن عرض القوائم المالية
function showPage(name, opts) {
  hideChartTip();
  // إغلاق أي نوافذ منبثقة مفتوحة عند التنقل بين التبويبات — حتى لا تبقى عالقة فوق الصفحة الجديدة
  ['report-picker', 'gl-report-picker', 'msg-modal', 'preview-modal', 'att-viewer'].forEach(id => document.getElementById(id)?.classList.add('hidden'));
  ['ov', 'pv'].forEach(id => { const el = document.getElementById(id); if (el) el.style.display = 'none'; });
  if ((name === 'dashboard' || name === 'treasury' || name === 'ledger' || name === 'assets' || name === 'activity' || name === 'users' || name === 'settings' || name === 'alerts') && !isAdmin()) { uiAlert('هذه الصفحة للمدير فقط'); name = 'home'; }
  if (opts && opts.gl) {
    glStmtFilter = opts.gl === 'income' ? 'income' : opts.gl === 'balance' ? 'balance' : 'all';
    glView = (opts.gl === 'income' || opts.gl === 'balance' || opts.gl === 'taccount') ? (opts.gl === 'taccount' ? 'chart' : 'statements') : opts.gl;
    if (opts.gl === 'taccount') glAccountCode = null;
  } else if (name === 'ledger') {
    // فتح تبويب «الأستاذ والقوائم» من الشريط العلوي يفتح دائمًا دليل الحسابات
    // (التبويب الفرعي الافتراضي) — ولا يبقى على آخر تبويب فرعي سابق (مثل الأصول).
    glView = 'chart'; glStmtFilter = 'all'; glAccountCode = null; glDrillItem = null;
  }
  PAGES.forEach(p => {
    const el = document.getElementById('page-' + p);
    if (el) el.classList.toggle('hidden', p !== name);
  });
  updateNavActive(name);
  if (name === 'home') loadHome();
  if (name === 'journal') loadJournal();
  if (name === 'clients') loadClients();
  if (name === 'dashboard') loadDashboard();
  if (name === 'treasury') loadTreasury();
  if (name === 'ledger') loadLedgerPage();
  if (name === 'assets') loadAssetsPage();
  if (name === 'activity') loadActivity();
  if (name === 'services') loadServices();
  if (name === 'users') loadUsers();
  if (name === 'settings') loadSettings();
  if (name === 'alerts') loadAlertsPage();
}
function updateNavActive(name) {
  // المستخدمون وسجل النشاط صفحتان داخل الإعدادات — تبويب الإعدادات هو النشط لهما.
  // كل تبويب علوي يطابق صفحته مباشرة (الأستاذ والقوائم والأصول تبويبان مستقلان).
  const tab = (name === 'users' || name === 'activity') ? 'settings' : name;
  document.querySelectorAll('.nav-item[data-page]').forEach(b => {
    b.classList.toggle('on', b.dataset.page === tab);
  });
  requestAnimationFrame(positionNavIndicator);
}
document.querySelectorAll('.nav-item[data-page]').forEach(b => b.addEventListener('click', () => {
  if (b.dataset.gl) showPage(b.dataset.page, { gl: b.dataset.gl });
  else showPage(b.dataset.page);
}));
document.getElementById('new-entry-btn').addEventListener('click', () => {
  showPage('journal');
  const s = document.getElementById('j-client-search');
  if (s) s.focus();
});
// مبدّل الدور (معاينة للمدير فقط): عنصر موحّد واحد بنصفين متساويين
// تمامًا ومؤشر منزلق ناعم — الضغط على نصف يبدّل العرض إلى ما يراه
// المحاسب وبالعكس دون تغيير الحساب الفعلي؛ الصلاحيات الحقيقية تبقى
// لحساب الدخول. المؤشر ينزلق بين النصفين (مدير يمينًا، محاسب يسارًا).
document.querySelectorAll('#role-switch button').forEach(b => b.addEventListener('click', () => {
  if (!realAdmin()) return;
  previewAsAccountant = b.dataset.role === 'user';
  syncRoleSwitch();
  applyRole();
  showPage('home');
}));
function syncRoleSwitch() {
  const rs = document.getElementById('role-switch');
  if (!rs) return;
  rs.dataset.active = previewAsAccountant ? 'user' : 'admin';
  rs.querySelectorAll('button').forEach(b => b.classList.toggle('on', (b.dataset.role === 'admin') !== previewAsAccountant));
  rs.title = previewAsAccountant ? 'معاينة عرض المحاسب — اضغط للعودة إلى عرض المدير' : 'الدور الحالي: مدير — اضغط لعرض ما يراه المحاسب';
}
document.getElementById('logout-btn').addEventListener('click', () => { localStorage.removeItem('office_token'); localStorage.removeItem('office_role'); localStorage.removeItem('office_user'); location.reload(); });

// ---------- الدخول / إنشاء المدير ----------
async function initAuth() {
  const errEl = document.getElementById('auth-error');
  // صندوق الدخول يظهر فورًا قبل أي فحص — حتى لا تبقى الشاشة فاضية أبدًا.
  document.getElementById('login-box').classList.remove('hidden');
  // إن كان عنوان مركزي محفوظًا، زر العودة إلى "هذا الجهاز فقط" يظهر فورًا أيضًا.
  if (typeof isCentralUrl === 'function' && isCentralUrl(localStorage.getItem('office_server_url') || '')) {
    document.getElementById('reset-server-btn').classList.remove('hidden');
  }
  errEl.textContent = '';
  try {
    if (window.desktopBridge && window.desktopBridge.getCentralServer && !localStorage.getItem('office_server_url')) {
      const r = await window.desktopBridge.getCentralServer();
      if (r && r.url) localStorage.setItem('office_server_url', r.url);
    }
  } catch (e) {}
  await refreshAuthState();
}
// فحص حالة الدخول على العنوان الحالي (هذا الجهاز أو سيرفر المكتب):
// إن كان فيه مستخدمون يظهر صندوق الدخول، وإلا يظهر إنشاء حساب المدير.
async function refreshAuthState() {
  const errEl = document.getElementById('auth-error');
  try {
    // فحص سريع بمهلة قصيرة: إن لم يردّ العنوان المحفوظ، يبقى صندوق الدخول ظاهرًا
    // مع زر العودة — ولا ننتظر محاولات طويلة تترك الشاشة معلّقة.
    const s = await api('/api/auth/status', { retries: 2, timeoutMs: 2500 });
    errEl.textContent = '';
    document.getElementById('setup-box').classList.toggle('hidden', s.hasUsers);
    document.getElementById('login-box').classList.toggle('hidden', !s.hasUsers);
  } catch (e) {
    // لا نعرض أي رسالة خطأ هنا: المستخدم لم يحاول الدخول بعد — نعرض صندوق الدخول فقط.
    errEl.textContent = '';
    document.getElementById('login-box').classList.remove('hidden');
    // إن كان عنوان مركزي محفوظًا لا يردّ، أظهر زر العودة إلى "هذا الجهاز فقط"
    // حتى لا يبقى المستخدم عالقًا في شاشة الدخول بلا طريق لإصلاح العنوان.
    if (typeof isCentralUrl === 'function' && isCentralUrl(localStorage.getItem('office_server_url') || '')) {
      document.getElementById('reset-server-btn').classList.remove('hidden');
    }
  }
}
document.getElementById('reset-server-btn').addEventListener('click', async () => {
  localStorage.removeItem('office_server_url');
  try { if (window.desktopBridge && window.desktopBridge.setCentralServer) await window.desktopBridge.setCentralServer(''); } catch (err) {}
  location.reload();
});
// ---------- الاتصال بسيرفر المكتب من أول شاشة ----------
// جهاز جديد يدخل عنوان السيرفر هنا فيتصل به مباشرة —
// فيدخل بحساب موجود على السيرفر، ولا ينشئ حسابًا ولا بيانات على جهازه.
// تطبيع العنوان: إضافة http:// إن غابت، وإضافة المنفذ الافتراضي إن لم يُكتب.
function normalizeServerAddress(raw) {
  let u = String(raw || '').trim();
  if (!u) return '';
  if (!/^[a-z][a-z0-9+.-]*:\/\//i.test(u)) u = 'http://' + u;
  u = u.replace(/\/$/, '');
  try {
    const p = new URL(u);
    if (!p.port) p.port = '3001';
    return p.toString().replace(/\/$/, '');
  } catch (e) { return u; }
}
document.getElementById('connect-server-link').addEventListener('click', () => {
  const box = document.getElementById('connect-server-box');
  const input = document.getElementById('connect-server-input');
  if (!input.value) input.value = localStorage.getItem('office_server_url') || '';
  box.classList.toggle('hidden');
  document.getElementById('auth-error').textContent = '';
  if (!box.classList.contains('hidden')) input.focus();
});
document.getElementById('connect-server-cancel').addEventListener('click', () => {
  document.getElementById('connect-server-box').classList.add('hidden');
  document.getElementById('auth-error').textContent = '';
});
document.getElementById('connect-server-form').addEventListener('submit', async e => {
  e.preventDefault();
  const errEl = document.getElementById('auth-error');
  const url = normalizeServerAddress(document.getElementById('connect-server-input').value);
  if (!url || !isCentralUrl(url)) { errEl.textContent = 'اكتب عنوان سيرفر المكتب أولاً.'; return; }
  errEl.textContent = 'جارٍ الاتصال بسيرفر المكتب…';
  let ok = false;
  try {
    const ctrl = new AbortController();
    const timer = setTimeout(() => ctrl.abort(), 5000);
    try {
      const r = await fetch(url + '/api/health', { signal: ctrl.signal });
      const d = await r.json().catch(() => null);
      ok = r.ok && !!(d && d.ok);
    } finally { clearTimeout(timer); }
  } catch (err) { ok = false; }
  if (!ok) {
    errEl.textContent = 'تعذّر الوصول إلى سيرفر المكتب — تأكد من العنوان وأن السيرفر يعمل، ثم أعد المحاولة.';
    return;
  }
  setServerUrl(url);
  try { if (window.desktopBridge && window.desktopBridge.setCentralServer) await window.desktopBridge.setCentralServer(url); } catch (err) {}
  document.getElementById('connect-server-box').classList.add('hidden');
  document.getElementById('reset-server-btn').classList.remove('hidden');
  await refreshAuthState();
});
document.getElementById('setup-form').addEventListener('submit', async e => {
  e.preventDefault();
  const fd = new FormData(e.target);
  try {
    await api('/api/auth/setup-admin', { method: 'POST', body: JSON.stringify({ username: fd.get('username'), password: fd.get('password') }) });
    await doLogin(fd.get('username'), fd.get('password'));
  } catch (err) { document.getElementById('auth-error').textContent = friendlyErr(err); }
});
document.getElementById('login-form').addEventListener('submit', async e => {
  e.preventDefault();
  const fd = new FormData(e.target);
  try { await doLogin(fd.get('username'), fd.get('password')); }
  catch (err) { document.getElementById('auth-error').textContent = friendlyErr(err); }
});
async function doLogin(username, password) {
  const r = await api('/api/auth/login', { method: 'POST', body: JSON.stringify({ username, password }) });
  localStorage.setItem('office_token', r.token);
  localStorage.setItem('office_user', r.user.username);
  localStorage.setItem('office_role', r.user.role);
  document.getElementById('auth-screen').classList.add('hidden');
  document.getElementById('app').classList.remove('hidden');
  document.getElementById('user-label').textContent = r.user.username + (r.user.role === 'admin' ? ' (مدير)' : ' (محاسب)');
  applyRole();
  await loadSettingsCache();
  showPage('home');
}
function applyRole() {
  const admin = isAdmin();
  ['n-t', 'n-dash', 'n-ledger', 'n-assets', 'n-alerts', 'n-set'].forEach(id => { const el = document.getElementById(id); if (el) el.style.display = admin ? '' : 'none'; });
  const imp = document.getElementById('client-import-box');
  if (imp) imp.style.display = admin ? '' : 'none';
  const rs = document.getElementById('role-switch');
  if (rs) rs.style.display = realAdmin() ? '' : 'none';
  syncRoleSwitch();
  requestAnimationFrame(positionNavIndicator);
}

// ---------- شاشة إعداد البداية (أول تشغيل فقط) ----------
// تظهر حين لا يوجد اختيار محفوظ؛ الاختيار نفسه يحدد ما يعمل بعده،
// ويُحفظ فلا تظهر الشاشة مجددًا — ويمكن إعادة إظهارها من الإعدادات.
// الخيار الثالث (فولدر مشترك) هو الموصى به لمكتب أحمد ومحدد افتراضيًا.
let setupSharedDir = null; // null = الافتراضي (فولدر البيانات المشترك على ويندوز)
let setupServerDir = null; // null = على هذا الجهاز
function setSetupError(msg) { const el = document.getElementById('setup-error'); if (el) el.textContent = msg || ''; }
async function completeSetup(choice) {
  setSetupError('جارٍ بدء العمل…');
  try {
    const r = await window.desktopBridge.setupComplete(choice);
    if (r && r.ok) return; // العملية الرئيسية تعيد تحميل النافذة على شاشة الدخول
    setSetupError(r && r.error ? r.error : 'تعذّر بدء العمل. حاول مرة أخرى.');
  } catch (e) { setSetupError('تعذّر بدء العمل. حاول مرة أخرى.'); }
}
async function initFirstSetup() {
  document.getElementById('auth-screen').classList.add('hidden');
  document.getElementById('app').classList.add('hidden');
  document.getElementById('first-setup-screen').classList.remove('hidden');
  let state = null;
  try { if (window.desktopBridge && window.desktopBridge.setupGetState) state = await window.desktopBridge.setupGetState(); } catch (e) {}
  if (state && state.defaultSharedDir) setupSharedDir = state.defaultSharedDir;
  document.getElementById('setup-shared-dir-label').textContent = setupSharedDir || 'فولدر البيانات المشترك';
  const savedUrl = (state && state.choice && state.choice.serverUrl) || localStorage.getItem('office_server_url') || '';
  if (savedUrl) document.getElementById('setup-server-input').value = savedUrl;
  function selectCard(card) {
    document.querySelectorAll('.setup-option').forEach(c => c.classList.remove('selected'));
    card.classList.add('selected');
    const radio = card.querySelector('input[type="radio"]');
    if (radio) radio.checked = true;
    document.getElementById('setup-employee-fields').classList.toggle('hidden', card.dataset.mode !== 'employee');
    document.getElementById('setup-server-fields').classList.toggle('hidden', card.dataset.mode !== 'server');
    document.getElementById('setup-shared-fields').classList.toggle('hidden', card.dataset.mode !== 'shared');
    setSetupError('');
  }
  document.querySelectorAll('.setup-option').forEach(card => {
    card.addEventListener('click', () => selectCard(card));
  });
  selectCard(document.querySelector('.setup-option[data-mode="shared"]'));
  document.getElementById('setup-shared-dir-btn').addEventListener('click', async e => {
    e.stopPropagation();
    try {
      const r = await window.desktopBridge.setupPickFolder();
      if (r && r.ok && r.path) { setupSharedDir = r.path; document.getElementById('setup-shared-dir-label').textContent = r.path; }
    } catch (err) {}
  });
  document.getElementById('setup-server-dir-btn').addEventListener('click', async e => {
    e.stopPropagation();
    try {
      const r = await window.desktopBridge.setupPickFolder();
      if (r && r.ok && r.path) { setupServerDir = r.path; document.getElementById('setup-server-dir-label').textContent = 'مكان البيانات: ' + r.path; }
    } catch (err) {}
  });
  document.getElementById('setup-employee-go').addEventListener('click', async e => {
    e.stopPropagation();
    const url = normalizeServerAddress(document.getElementById('setup-server-input').value);
    if (!url || !isCentralUrl(url)) { setSetupError('اكتب عنوان سيرفر المكتب أولاً.'); return; }
    await completeSetup({ mode: 'employee', serverUrl: url });
  });
  document.getElementById('setup-server-go').addEventListener('click', async e => {
    e.stopPropagation();
    await completeSetup({ mode: 'server', dataDir: setupServerDir || '' });
  });
  document.getElementById('setup-shared-go').addEventListener('click', async e => {
    e.stopPropagation();
    await completeSetup({ mode: 'shared', dataDir: setupSharedDir || '' });
  });
}
async function loadSettingsCache() {
  try {
    settingsCache = await api('/api/settings');
    document.getElementById('brand-name').textContent = settingsCache.name || 'AF PILLARS';
    document.getElementById('auth-office-name').textContent = settingsCache.name || 'AF PILLARS';
  } catch (e) {}
  // أنواع القيود (أسماؤها قابلة للتعديل من الإعدادات) تُحمَّل مع بيانات المكتب
  // في كل دخول — لتظهر أسماؤها الحالية في اليومية والدفتر والكشف والتقارير.
  await loadEntryTypes();
}

// ---------- البحث العام (من الشريط العلوي) ----------
let globalSearchTimer = null;
document.getElementById('global-search').addEventListener('input', e => {
  const q = e.target.value.trim();
  clearTimeout(globalSearchTimer);
  globalSearchTimer = setTimeout(() => runGlobalSearch(q), 250);
});
document.getElementById('global-search').addEventListener('keydown', e => { if (e.key === 'Escape') { e.target.value = ''; hideGlobalSearch(); } });
document.addEventListener('click', e => { const w = document.querySelector('.search-wrap'); if (w && !w.contains(e.target)) hideGlobalSearch(); });
function hideGlobalSearch() { const box = document.getElementById('global-search-results'); if (box) box.classList.add('hidden'); }
async function runGlobalSearch(q) {
  const box = document.getElementById('global-search-results');
  if (!box) return;
  if (!q) { hideGlobalSearch(); return; }
  let r;
  try { r = await api('/api/search?q=' + encodeURIComponent(q)); }
  catch (e) { hideGlobalSearch(); return; }
  const clients = r.clients || [], entries = r.entries || [], services = r.services || [];
  if (!clients.length && !entries.length && !services.length) {
    box.innerHTML = '<div class="ac-item">لا توجد نتائج مطابقة.</div>';
    box.classList.remove('hidden');
    return;
  }
  let html = '';
  if (clients.length) html += '<div class="gs-group">عملاء</div>' + clients.map(c => `<button type="button" class="ac-item" data-act="client" data-id="${c.id}"><b>${escapeHtml(c.name)}</b>${c.code ? ` <span class="tag" dir="ltr">${escapeHtml(c.code)}</span>` : ''}<span class="muted small" style="float:left">${money(c.balance)} ج.م</span></button>`).join('');
  if (entries.length) html += '<div class="gs-group">قيود</div>' + entries.map(en => `<button type="button" class="ac-item" data-act="entry" data-id="${en.id}"><b>${escapeHtml(en.description || '')}</b><span class="muted small"> — ${escapeHtml(en.client_name || '')} — ${fmt(en.date)} — ${money(en.amount)} ج.م</span></button>`).join('');
  if (services.length) html += '<div class="gs-group">خدمات</div>' + services.map(s => `<button type="button" class="ac-item" data-act="service" data-id="${s.id}"><b>${escapeHtml(s.name)}</b><span class="muted small"> — ${money(s.price)} ج.م</span></button>`).join('');
  box.innerHTML = html;
  box.classList.remove('hidden');
  box.querySelectorAll('.ac-item[data-act]').forEach(b => b.addEventListener('click', () => {
    const act = b.dataset.act, id = Number(b.dataset.id);
    hideGlobalSearch();
    document.getElementById('global-search').value = '';
    if (act === 'client') { showPage('clients'); openClient(id); }
    else if (act === 'entry') showPage('journal');
    else if (act === 'service') showPage('services');
  }));
}

// ---------- الصفحة الرئيسية: قائمة مهام أولاً ----------
// سقف «لطيف» لمحور الرسم: 5,000 / 10,000 / 15,000… لا 15k أبدًا — أرقام كاملة واضحة.
function niceCeil(v) {
  if (!v || v <= 0) return 4;
  const p = Math.pow(10, Math.floor(Math.log10(v)));
  const n = v / p;
  const step = n <= 1 ? 1 : n <= 2 ? 2 : n <= 5 ? 5 : 10;
  const r = step * p;
  return r < 4 ? 4 : r; // السقف 4 على الأقل حتى لا تتكرر تسميات المحور (0،0،1،1،1) عند القيم الصغيرة
}
function svgCashChart(months, opts) {
  const interactive = !!(opts && opts.interactive);
  const data = (months || []).map(mo => ({ label: mo.label, inn: (mo.per || []).reduce((s, p) => s + (Number(p.in) || 0), 0), out: (mo.per || []).reduce((s, p) => s + (Number(p.out) || 0), 0) }));
  if (!data.length) return '<p class="muted">لا توجد بيانات بعد.</p>';
  const W = 720, H = 250, base = 200, top = 20, x0 = 96, x1 = W - 16;
  const max = niceCeil(Math.max(1, ...data.map(m => Math.max(m.inn, m.out))));
  const px0 = x0 + 16; // بداية منطقة الأعمدة — فجوة واضحة بين المحور وأول الأعمدة
  const gw = (x1 - px0) / data.length, bw = Math.max(8, Math.min(30, (gw - 10) / 2)), gap = 4;
  const showValues = data.length <= 6; // الأرقام فوق الأعمدة فقط حين تتسع دون تصادم
  let grid = '';
  for (let f = 0; f <= 4; f++) {
    const y = base - Math.round((f / 4) * (base - top));
    grid += `<line x1="${x0}" y1="${y}" x2="${x1}" y2="${y}" style="stroke:var(--bd)" stroke-width="1"/>`
      + `<text x="${x0 - 6}" y="${y + 4}" font-size="10" text-anchor="end" style="fill:var(--mt)">${money(Math.round(max * f / 4))}</text>`;
  }
  let bars = '';
  data.forEach((m, i) => {
    const cx = px0 + i * gw + gw / 2;
    const hi = Math.max(m.inn > 0 ? 3 : 0, Math.round((m.inn / max) * (base - top)));
    const ho = Math.max(m.out > 0 ? 3 : 0, Math.round((m.out / max) * (base - top)));
    bars += `<rect x="${cx - bw - gap / 2}" y="${base - hi}" width="${bw}" height="${hi}" style="fill:var(--ok)">${interactive ? '' : `<title>دخول ${money(m.inn)} ج.م</title>`}</rect>`
      + `<rect x="${cx + gap / 2}" y="${base - ho}" width="${bw}" height="${ho}" style="fill:var(--br)">${interactive ? '' : `<title>خروج ${money(m.out)} ج.م</title>`}</rect>`
      + (showValues && m.inn > 0 ? `<text x="${cx - bw / 2 - gap / 2}" y="${base - hi - 5}" font-size="10" text-anchor="middle" style="fill:var(--ok)">${money(m.inn)}</text>` : '')
      + (showValues && m.out > 0 ? `<text x="${cx + bw / 2 + gap / 2}" y="${base - ho - 5}" font-size="10" text-anchor="middle" style="fill:var(--br)">${money(m.out)}</text>` : '')
      + `<text x="${cx}" y="${base + 18}" font-size="11" text-anchor="middle" style="fill:var(--mt)">${escapeHtml(m.label)}</text>`
      + (interactive ? `<rect class="chart-hit" x="${px0 + i * gw}" y="${top}" width="${gw}" height="${base - top}" tabindex="0" role="button" data-drill="month" data-drill-id="${escapeHtml(m.label)}" data-tip="${escapeHtml(m.label)} — دخول ${money(m.inn)} ج.م — خروج ${money(m.out)} ج.م — اضغط لفتح اليومية لهذا الشهر" aria-label="شهر ${escapeHtml(m.label)}: دخول ${money(m.inn)} جنيه، خروج ${money(m.out)} جنيه. فتح اليومية لهذا الشهر"></rect>` : '');
  });
  return `<svg viewBox="0 0 ${W} ${H}" style="width:100%;max-width:720px" class="${opts && opts.animate ? 'chart-in' : ''}" role="${interactive ? 'group' : 'img'}" aria-label="التدفق النقدي الشهري">
    ${grid}<line x1="${x0}" y1="${base}" x2="${x1}" y2="${base}" style="stroke:var(--bd)" stroke-width="1"/>${bars}</svg>`;
}
async function buildTasksFallback() {
  const tasks = {
    unposted_drafts: { count: 0, total: 0, rows: [] },
    treasury_unmatched: { count: 0, total: 0, rows: [] },
    overdue_clients: { count: 0, total: 0, rows: [] }
  };
  try {
    const j = await api('/api/journal?status=draft');
    const rows = j.rows || j.entries || (Array.isArray(j) ? j : []);
    tasks.unposted_drafts = { count: rows.length, total: rows.reduce((s, e) => s + (Number(e.amount) || 0), 0), rows: rows.map(e => ({ id: e.id, date: e.date, description: e.description || e.item || '', amount: e.amount })) };
  } catch (e) {}
  if (isAdmin()) {
    try {
      const t = await api('/api/treasury');
      const rows = (t.accrued || []).map(a => ({ kind: 'accrued', id: a.id, description: (a.item || a.description || '') + ' — مستحق', amount: a.amount, due_date: a.due_date }));
      tasks.treasury_unmatched = { count: rows.length, total: rows.reduce((s, x) => s + (Number(x.amount) || 0), 0), rows };
    } catch (e) {}
  }
  try {
    const clients = await api('/api/clients');
    const od = clients.filter(c => c.status === 'متأخر' && (Number(c.balance) || 0) > 0);
    tasks.overdue_clients = { count: od.length, total: od.reduce((s, c) => s + (Number(c.balance) || 0), 0), rows: od.map(c => ({ id: c.id, name: c.name, code: c.code || '', balance: c.balance, days_overdue: 0 })) };
  } catch (e) {}
  return tasks;
}
function homeTasksHTML(tasks, forAccountant) {
  const d = tasks.unposted_drafts || { count: 0, total: 0, rows: [] };
  const t = tasks.treasury_unmatched || { count: 0, total: 0, rows: [] };
  const o = tasks.overdue_clients || { count: 0, total: 0, rows: [] };
  const group = (title, count, total, rowsHTML, emptyText) => `<div class="task-group"><div class="row-between"><b>${title}</b><span class="bd b-wn">${count} — ${money(total)} ج.م</span></div>${rowsHTML || `<p class="muted small">${emptyText}</p>`}</div>`;
  const dRows = (d.rows || []).slice(0, 5).map(r => `<div class="task-row" tabindex="0" role="button" onclick="openHomeTask('draft',${r.id})" onkeydown="taskKey(event,'draft',${r.id})"><span>${fmt(r.date)} — ${escapeHtml(r.description || '')}</span><b>${money(r.amount)} ج.م</b></div>`).join('');
  const tRows = (t.rows || []).slice(0, 5).map(r => `<div class="task-row" tabindex="0" role="button" onclick="openHomeTask('treasury',${r.id || 0})" onkeydown="taskKey(event,'treasury',${r.id || 0})"><span>${escapeHtml(r.description || '')}${r.due_date ? ' — استحقاق ' + fmt(r.due_date) : ''}</span><b>${money(r.amount)} ج.م</b></div>`).join('');
  const oRows = (o.rows || []).slice(0, 5).map(r => `<div class="task-row" tabindex="0" role="button" onclick="openHomeTask('client',${r.id})" onkeydown="taskKey(event,'client',${r.id})"><span>${escapeHtml(r.name)}${r.code ? ` <span class="tag" dir="ltr">${escapeHtml(r.code)}</span>` : ''}${r.days_overdue ? ' — متأخر ' + r.days_overdue + ' يوم' : ''}</span><b class="neg">${money(r.balance)} ج.م</b></div>`).join('');
  return `<h3>مهام تحتاج إجراء</h3>
  <div class="tasks-strip">
    ${group('قيود غير مرحَّلة (مسودات)', d.count, d.total, dRows, 'لا توجد مسودات بانتظار الترحيل.')}
    ${forAccountant ? '' : group('خزينة غير مطابقة', t.count, t.total, tRows, 'لا توجد بنود خزينة بانتظار إجراء.')}
    ${group('عملاء متأخرون', o.count, o.total, oRows, 'لا يوجد عملاء متأخرون.')}
  </div>`;
}
window.openHomeTask = function (kind, id) {
  if (kind === 'draft') { const f = document.getElementById('journal-status-filter'); if (f) f.value = 'draft'; showPage('journal'); }
  else if (kind === 'treasury') showPage('treasury');
  else if (kind === 'client') { showPage('clients'); openClient(Number(id)); }
};
async function loadHome() {
  const el = document.getElementById('home-content');
  if (!el) return;
  const seq = ++loadSeq.home;
  const animate = animateNext.home; animateNext.home = false;
  el.innerHTML = '<p class="muted">جارٍ تحميل الرئيسية…</p>';
  const admin = isAdmin();
  let tasks = null;
  try { tasks = await api('/api/tasks'); } catch (e) { tasks = null; }
  if (!tasks) tasks = await buildTasksFallback();
  if (seq !== loadSeq.home) return;
  if (!admin) {
    el.innerHTML = `<div class="row-between"><h2>الرئيسية</h2><span class="muted small">${fmt(todayISO())}</span></div>` + homeTasksHTML(tasks, true)
      + `<div class="row"><button class="btn" onclick="showPage('journal')">فتح اليومية</button><button class="btn ghost" onclick="showPage('clients')">فتح العملاء</button></div>`;
    return;
  }
  const now = new Date(), y = now.getFullYear(), m = now.getMonth() + 1;
  const mm = String(m).padStart(2, '0');
  const lastDay = new Date(y, m, 0).getDate();
  // أرقام «الشهر» تتبع محدد الفترة المشترك (الشهر الحالي افتراضيًا) — لا الشهر الحالي فقط.
  const r = periodRange();
  const pf = r.from || `${y}-${mm}-01`, pt = r.to || `${y}-${mm}-${lastDay}`;
  let monthDash = null, ytdDash = null, methods = [], treasury = null;
  try { monthDash = await api(`/api/dashboard?from=${pf}&to=${pt}`); } catch (e) {}
  try { ytdDash = await api(`/api/dashboard?from=${y}-01-01&to=${todayISO()}`); } catch (e) {}
  try { methods = await api('/api/payment-methods'); } catch (e) { methods = []; }
  try { treasury = await api('/api/treasury'); } catch (e) { treasury = null; }
  const cash = methods.reduce((s, x) => s + (Number(x.balance) || 0), 0);
  const receivables = monthDash ? (monthDash.remaining || 0) : 0;
  const payables = treasury ? (treasury.accrued || []).reduce((s, a) => s + (Number(a.amount) || 0), 0) : 0;
  const revMonth = monthDash ? (monthDash.dues || 0) : 0;
  const expMonth = monthDash && monthDash.profitability ? (monthDash.profitability.office_expenses || 0) : 0;
  const netYtd = ytdDash ? (ytdDash.net_profit || 0) : 0;
  const tm = (monthDash && monthDash.treasury_monthly) || (ytdDash && ytdDash.treasury_monthly) || null;
  const aging = monthDash ? (monthDash.aging_total || [0, 0, 0, 0]) : [0, 0, 0, 0];
  if (seq !== loadSeq.home) return;
  el.innerHTML = `<div class="row-between"><h2>الرئيسية</h2><div class="row" style="margin:0"><span class="muted small">اليوم: ${fmt(todayISO())}</span><div id="home-period"></div></div></div>`
    + homeTasksHTML(tasks, false)
    + `<div onclick="showPage('dashboard')" role="button" tabindex="0" onkeydown="if(event.key==='Enter'||event.key===' '){event.preventDefault();showPage('dashboard')}" style="display:flex;flex-direction:column;align-items:flex-start;gap:8px;border:1px solid var(--bd);border-inline-start:3px solid var(--br);border-radius:4px;padding:10px 12px;background:var(--row);cursor:pointer;margin:12px 0">
      <div><b style="color:var(--ac-tx)">لوحة المدير</b><div class="muted small">التحليل الكامل: الربحية، ربحية الأقسام، الخزينة، متابعة الشيكات والتحصيل، أحدث الحركات — مع تقرير قابل للتخصيص والطباعة</div></div>
      <span class="btn" style="flex:none">عرض اللوحة ←</span></div>`
    + `<h3>أرقام مالية</h3><div class="stats">
      <div class="stat main"><small>الخزينة والبنوك</small>${cuHTML('home.cash', cash)}</div>
      <div class="stat"><small>المدينون</small>${cuHTML('home.receivables', receivables, { cls: 'neg' })}</div>
      <div class="stat"><small>الدائنون</small>${cuHTML('home.payables', payables)}</div>
      <div class="stat"><small>الإيراد</small>${cuHTML('home.revenue', revMonth)}</div>
      <div class="stat"><small>المصروفات</small>${cuHTML('home.expenses', expMonth)}</div>
      <div class="stat"><small>صافي ربح السنة حتى اليوم</small>${cuHTML('home.netYtd', netYtd)}</div>
    </div>`
    + (tm ? `<h3>التدفق النقدي</h3>${svgCashChart(tm, { interactive: true, animate })}<p class="muted small"><span style="color:var(--ok)">■</span> أخضر = دخول &nbsp; <span style="color:var(--br)">■</span> نحاسي = خروج &nbsp; (آخر 6 شهور)</p>` : '')
    + agingHTML(aging, null, { animate, ns: 'home' });
  renderPeriodSelector('home-period');
  runCountUps(el, animate);
  if (animate) animateBars(el);
}

// ---------- متابعة التحصيل (تصميم جديد للقسم الداخلي) ----------
// بطاقات واضحة بلغة بسيطة + سطر ملخص + شريط نسب ملوّن — للقسم الداخلي فقط.
function agingHTML(a, terms, opts) {
  const animate = !!(opts && opts.animate);
  const ns = (opts && opts.ns) || 'aging';
  const total = (a || [0, 0, 0, 0]).reduce((s, x) => s + (Number(x) || 0), 0);
  const overdue = (Number(a[1]) || 0) + (Number(a[2]) || 0) + (Number(a[3]) || 0);
  const items = [
    { label: 'غير مستحق', sub: 'داخل مدة السداد', v: a[0], cls: 'ok' },
    { label: 'متأخر حتى 30 يومًا', sub: 'تأخير بسيط', v: a[1], cls: 'wn' },
    { label: 'متأخر 31–60 يومًا', sub: 'يحتاج متابعة', v: a[2], cls: 'wn' },
    { label: 'متأخر أكثر من 60 يومًا', sub: 'متأخر جدًا', v: a[3], cls: 'bad' }
  ];
  const bar = total > 0 ? `<div class="propbar" title="إجمالي المستحق ${money(total)} ج.م">${items.map(x => `<span class="pb-${x.cls}" style="width:${Math.max(x.v / total * 100, x.v > 0 ? 2 : 0).toFixed(1)}%"></span>`).join('')}</div>` : '';
  return `<h3>متابعة التحصيل</h3>
  <p class="muted small" style="margin:2px 0 8px">إجمالي المستحق: <b>${money(total)} ج.م</b> — منها متأخر: <b class="${overdue ? 'neg' : 'pos'}">${money(overdue)} ج.م</b>${terms ? ` — مدة السداد ${terms} يوم` : ''}</p>
  <div class="follow">${items.map((x, i) => `<div class="fcard f-${x.cls}"><small>${x.label}</small>${animate ? cuHTML(ns + '.aging' + i, x.v, { suffix: 'ج.م' }) : `<b>${money(x.v)} ج.م</b>`}<span>${x.sub}</span></div>`).join('')}</div>
  ${bar}`;
}
async function loadClients() {
  const seq = ++loadSeq.clients;
  const page = document.getElementById('page-clients');
  const countEl = document.getElementById('clients-count');
  const emptyEl = document.getElementById('client-empty');
  const listEl = document.getElementById('clients-list');
  // عند الانتقال لعميل محدد لا نعرض تفاصيل عميل سابق أثناء التحميل.
  if (currentClientId && (!currentClient || currentClient.id !== currentClientId)) {
    document.getElementById('clients-table-card').classList.remove('hidden');
    document.getElementById('client-detail-card').classList.add('hidden');
  }
  // قبل أول تحميل ناجح: حالة تحميل محايدة، لا «0» ولا ادعاء بعدم وجود
  // عملاء. بعد ذلك تبقى القائمة السابقة ظاهرة حتى تصل البيانات الجديدة.
  if (!clientsLoaded) {
    countEl.textContent = '—';
    emptyEl.classList.add('hidden');
    listEl.innerHTML = '<p class="muted" role="status">جارٍ تحميل العملاء…</p>';
  }
  if (page) page.setAttribute('aria-busy', 'true');
  let list;
  try {
    list = await api('/api/clients');
  } catch (e) {
    if (seq !== loadSeq.clients) return;
    if (page) page.removeAttribute('aria-busy');
    if (!clientsLoaded) {
      countEl.textContent = '—';
      emptyEl.classList.add('hidden');
      listEl.innerHTML = '<p class="error">تعذر تحميل العملاء.</p>';
    }
    return;
  }
  if (seq !== loadSeq.clients) return;
  clientsLoaded = true;
  if (page) page.removeAttribute('aria-busy');
  countEl.textContent = list.length;
  emptyEl.classList.toggle('hidden', list.length > 0);
  renderClientList(list);
  if (currentClientId) { const still = list.find(c => c.id === currentClientId); if (still) await openClient(currentClientId, true); else { currentClientId = null; } }
  if (!currentClientId) {
    document.getElementById('clients-table-card').classList.remove('hidden');
    document.getElementById('client-detail-card').classList.add('hidden');
  }
}
function renderClientList(list) {
  const q = (document.getElementById('client-search').value || '').trim();
  const filtered = list.filter(c => !q || c.name.includes(q) || (c.code || '').includes(q));
  if (!filtered.length) {
    document.getElementById('clients-list').innerHTML = list.length ? '<p class="muted">لا يوجد عميل بهذا الاسم.</p>' : '';
    return;
  }
  document.getElementById('clients-list').innerHTML = `<table>
    <tr><th>اسم العميل</th><th>الكود</th><th>الهاتف</th><th>الرصيد الافتتاحي</th><th>المستحق</th><th>المحصل</th><th>الرصيد المتبقي</th><th>الأتعاب الشهرية</th><th>الأتعاب السنوية</th><th>إجراءات</th></tr>
    ${filtered.map(c => { const na = c.is_internal ? '—' : null; return `<tr>
      <td><b>${escapeHtml(c.name)}</b>${c.is_internal ? ' <span class="bd" style="background:#12395b;color:#fff">داخلي</span>' : ''}</td>
      <td dir="ltr" style="white-space:nowrap">${escapeHtml(c.code || '—')}</td>
      <td style="white-space:nowrap">${escapeHtml(c.phone || '—')}</td>
      <td>${na || money(c.opening_balance || 0)}</td>
      <td>${na || money(c.total_charged || 0)}</td>
      <td>${na || money(c.total_paid || 0)}</td>
      <td>${na || `<b class="${c.balance > 0 ? 'neg' : 'pos'}">${money(c.balance || 0)}</b>`}</td>
      <td>${na || money(c.monthly_fee || 0)}</td>
      <td>${na || money(c.annual_fee || 0)}</td>
      <td style="white-space:nowrap"><button class="btn sm" onclick="openClientRow(${c.id})">فتح الحساب</button> <button class="btn ghost sm" onclick="editClientRow(${c.id})">تعديل</button></td>
    </tr>`; }).join('')}
  </table>`;
}
window.openClientRow = function (id) { editMode = false; openClient(id); };
window.editClientRow = function (id) { editMode = true; openClient(id); };
window.backToClients = async function () {
  currentClientId = null; currentClient = null; editMode = false;
  document.getElementById('client-detail-card').classList.add('hidden');
  document.getElementById('clients-table-card').classList.remove('hidden');
  await loadClients();
};
document.getElementById('client-search').addEventListener('input', () => loadClients());
document.getElementById('add-client-quick').addEventListener('click', async () => {
  const name = document.getElementById('new-client-name').value.trim();
  const code = (document.getElementById('new-client-code')?.value || '').trim();
  const contact = (document.getElementById('new-client-contact')?.value || '').trim();
  const phone = (document.getElementById('new-client-phone')?.value || '').trim();
  const missing = [];
  if (!name) missing.push('اسم العميل');
  if (!code) missing.push('كود العميل');
  if (!contact) missing.push('مسؤول');
  if (!phone) missing.push('رقم التليفون');
  if (missing.length) return uiAlert('الحقول التالية إجبارية: ' + missing.join('، '));
  if (!/^[0-9+\s-]{7,15}$/.test(phone)) return uiAlert('رقم الهاتف غير صحيح — أدخل 7 إلى 15 رقمًا');
  try {
    const r = await api('/api/clients', { method: 'POST', body: JSON.stringify({ name, code, contact_person: contact, phone }) });
    document.getElementById('new-client-name').value = '';
    const codeEl = document.getElementById('new-client-code'); if (codeEl) codeEl.value = '';
    const contactEl = document.getElementById('new-client-contact'); if (contactEl) contactEl.value = '';
    const phoneEl = document.getElementById('new-client-phone'); if (phoneEl) phoneEl.value = '';
    currentClientId = r.id; editMode = true; await loadClients();
  } catch (e) { uiAlert(e.message); }
});

window.openClient = async function (id, keepScroll) {
  const c = await api('/api/clients/' + id);
  currentClient = c; currentClientId = id;
  document.getElementById('clients-table-card').classList.add('hidden');
  document.getElementById('client-detail-card').classList.remove('hidden');
  renderClientDetail(c);
};
function statusBadge(c) {
  const bal = c.balance;
  const s = bal <= 0 ? ['مسدد', 'b-ok'] : ((c.aging[2] + c.aging[3] > 0) ? ['متأخر', 'b-bad'] : ['مستحق', 'b-wn']);
  return `<span class="bd ${s[1]}">${s[0]}</span>`;
}
function renderClientDetail(c) {
  const a = c.aging || [0, 0, 0, 0];
  const t = c.totals;
  // صفحة المكتب مخصصة للمكتب — ليست صفحة عميل: ملخص مصروفاته حسب الحالة فقط،
  // بلا أقسام عميل (لا متابعة تحصيل ولا متبقٍّ ولا ربح ولا أتعاب شهرية/سنوية).
  const off = c.office_expenses || null;
  const officeHTML = `
  <h3 style="margin:14px 0 8px">ملخص مصروفات المكتب</h3>
  <div class="stats">
    <div class="stat main"><small>إجمالي مصروفات المكتب</small><b>${money(off ? off.total : 0)}</b></div>
    <div class="stat"><small>المدفوع</small><b>${money(off ? off.paid : 0)}</b></div>
    <div class="stat"><small>المستحق</small><b>${money(off ? off.accrued : 0)}</b></div>
    <div class="stat"><small>المقدم</small><b>${money(off ? off.prepaid : 0)}</b></div>
    ${(off && off.accrued_settled > 0) ? `<div class="stat"><small>مستحق مسدد</small><b>${money(off.accrued_settled)}</b></div>` : ''}
  </div>`;
  const info = editMode ? clientEditForm(c) : (c.is_internal ? '' : `
    <div class="info">
      ${c.code ? `<div><span>كود العميل: </span><b dir="ltr">${escapeHtml(c.code)}</b></div>` : ''}
      <div><span>المسؤول: </span>${escapeHtml(c.contact_person) || '—'}</div>
      <div><span>التليفون: </span>${escapeHtml(c.phone) || '—'}</div>
      <div><span>البريد: </span>${escapeHtml(c.email) || '—'}</div>
      <div><span>مدة السداد: </span>${c.terms_days || 30} يوم</div>
      <div><span>عميل منذ: </span>${fmt(c.created_at)}</div>
    </div>`);
  document.getElementById('client-detail').innerHTML = `
  <button class="btn ghost sm" onclick="backToClients()" style="margin-bottom:8px">← رجوع إلى قائمة العملاء</button>
  <div class="row-between"><h2>${escapeHtml(c.name)}${c.code ? ` <span class="tag" dir="ltr">${escapeHtml(c.code)}</span>` : ''} ${c.is_internal ? '<span class="bd" style="background:#12395b;color:#fff">داخلي</span>' : ''} ${c.is_internal ? '' : statusBadge(c)}</h2>
    <div style="display:flex;gap:6px;flex-wrap:wrap">
      <button class="btn br" onclick="openStatement()">معاينة كشف الحساب للطباعة</button>
      ${c.is_internal ? '' : `<button class="btn" onclick="printClientInvoice()">فاتورة</button><button class="btn" onclick="printClientReceipt()">إيصال استلام</button>`}
      ${editMode ? '<button class="btn" onclick="saveClient()">حفظ البيانات</button>' : ''}<button class="btn ghost" onclick="toggleEdit()">${editMode ? 'إلغاء التعديل' : 'تعديل بيانات العميل'}</button>
      ${c.is_internal ? '' : '<button class="btn danger" onclick="askDeleteClient()">حذف العميل</button>'}
    </div></div>
  <div id="delete-client-box" class="hidden" style="margin-top:10px;border:1px solid var(--bad);border-radius:4px;padding:10px;background:rgba(179,64,47,.07)">
    <b>حذف العميل نهائيًا</b>
    <p id="delete-client-text" class="small" style="margin:6px 0"></p>
    <div class="row"><button class="btn danger" onclick="confirmDeleteClient()">تأكيد الحذف نهائيًا</button><button class="btn ghost" onclick="cancelDeleteClient()">تراجع</button></div>
  </div>
  ${c.is_internal ? officeHTML : `
  <div class="stats" style="margin-top:10px">
    <div class="stat"><small>الرصيد الافتتاحي</small><b>${money(c.opening_balance)} ج.م</b></div>
    <div class="stat"><small>الأتعاب السنوية</small><b>${money(c.annual_fee)} ج.م</b></div>
    <div class="stat"><small>الأتعاب الشهرية</small><b>${money(c.monthly_fee)} ج.م</b></div>
  </div>
  ${info}
  <div class="stats">
    <div class="stat"><small>إجمالي الخدمات</small><b>${money(t.fees + t.gov)}</b></div>
    <div class="stat"><small>المدفوع</small><b class="pos">${money(t.payments)}</b></div>
    ${(t.discounts || 0) > 0 ? `<div class="stat"><small>إجمالي الخصومات</small><b>${money(t.discounts)}</b></div>` : ''}
    <div class="stat main"><small>المتبقي على العميل</small><b class="${c.balance > 0 ? 'neg' : 'pos'}">${money(c.balance)}</b></div>
    ${c.canSeeCosts ? `<div class="stat"><small>صافي الربح</small><b>${money(t.profit)}</b></div>` : ''}
  </div>
  ${agingHTML(a, c.terms_days || 30)}`}
  <div class="row-between" style="align-items:baseline"><h3 style="margin:0">سجل الحركة</h3><p class="muted small" style="margin:0">كل قيد يظهر بطرفيه مع اسم حساب كل طرف — فلا يظهر مبلغ مدين أو دائن دون معرفة حسابه. الملغي مشطوب هنا فقط ومستبعد من كل الحسابات والطباعة.</p></div>
  <div class="row">
    <input id="ledger-search" placeholder="بحث في الحركة (بيان / نوع)" style="max-width:260px" oninput="renderLedgerRows()">
    <select id="ledger-sort" style="max-width:180px" onchange="renderLedgerRows()">
      <option value="desc">الأحدث أولاً</option><option value="asc">الأقدم أولاً</option>
    </select>
  </div>
  <div class="tw"><table class="ledger-tbl"><colgroup><col style="width:88px"><col style="width:92px"><col><col style="width:100px"><col style="width:18%"><col style="width:18%"><col style="width:88px"><col style="width:92px"><col style="width:118px"></colgroup>
    <tr><th>التاريخ</th><th>النوع</th><th>البيان</th><th>طريقة الدفع</th><th>مدين</th><th>دائن</th><th>الرصيد</th><th>المرفقات</th><th></th></tr>
    <tbody id="ledger-rows"></tbody>
  </table></div>
  <div id="void-box" class="hidden" style="margin-top:10px;border:1px solid var(--bd);border-radius:4px;padding:10px;background:var(--row)">
    <b>إلغاء قيد — اكتب السبب (سيُسجَّل في سجل النشاط)</b>
    <div class="row"><input id="void-reason" placeholder="سبب الإلغاء" style="flex:1"><button class="btn danger" onclick="confirmVoid()">تأكيد الإلغاء</button><button class="btn ghost" onclick="cancelVoid()">تراجع</button></div>
  </div>
  <p class="muted small">تسجيل أي حركة جديدة يتم من تبويب «اليومية» فقط. إلغاء أي قيد يتطلب سببًا ويبقى ظاهرًا مشطوبًا ولا يدخل في الحسابات.</p>`;
  renderLedgerRows();
}
window.toggleEdit = function () { editMode = !editMode; renderClientDetail(currentClient); };
function clientEditForm(c) {
  const F = [['name', 'اسم العميل'], ['code', 'كود العميل'], ['contact_person', 'المسؤول'], ['phone', 'التليفون'], ['email', 'البريد'], ['terms_days', 'مدة السداد (يوم)'], ['opening_balance', 'الرصيد الافتتاحي (ج.م.)'], ['monthly_fee', 'الأتعاب الشهرية (ج.م.)'], ['annual_fee', 'الأتعاب السنوية (ج.م.)']];
  const MONEY_FIELDS = ['opening_balance', 'monthly_fee', 'annual_fee'];
  const REQ_FIELDS = ['name', 'code', 'contact_person', 'phone'];
  return '<div class="form" style="margin-top:10px">' + F.map(f => `<div><label>${f[1]}${REQ_FIELDS.includes(f[0]) ? ' *' : ''}</label><input id="e_${f[0]}" value="${escapeHtml(MONEY_FIELDS.includes(f[0]) ? money(c[f[0]] ?? 0) : (c[f[0]] ?? ''))}"></div>`).join('') +
    `<div><label>ملاحظات</label><input id="e_notes" value="${escapeHtml(c.notes || '')}"></div></div>`;
}
window.saveClient = async function () {
  const c = currentClient;
  const g = id => document.getElementById(id).value;
  const num = v => Number(String(v || '').replace(/,/g, '')) || 0;
  const name = g('e_name').trim(), code = g('e_code').trim(), contact = g('e_contact_person').trim();
  const phone = g('e_phone').trim();
  const missing = [];
  if (!name) missing.push('اسم العميل');
  if (!code) missing.push('كود العميل');
  if (!contact) missing.push('مسؤول');
  if (!phone) missing.push('رقم التليفون');
  if (missing.length) return uiAlert('الحقول التالية إجبارية: ' + missing.join('، '));
  if (!/^[0-9+\s-]{7,15}$/.test(phone)) return uiAlert('رقم الهاتف غير صحيح — أدخل 7 إلى 15 رقمًا');
  const body = { name, code, contact_person: contact, phone, email: g('e_email'), terms_days: Number(g('e_terms_days')) || 30, opening_balance: num(g('e_opening_balance')), monthly_fee: num(g('e_monthly_fee')), annual_fee: num(g('e_annual_fee')), notes: g('e_notes') };
  try { await api('/api/clients/' + c.id, { method: 'PUT', body: JSON.stringify(body) }); editMode = false; await openClient(c.id); await loadClients(); }
  catch (e) { uiAlert(e.message); }
};
// ---------- حذف عميل — تأكيد على خطوتين مع عدد القيود ----------
window.askDeleteClient = async function () {
  if (!currentClient) return;
  const box = document.getElementById('delete-client-box');
  const txt = document.getElementById('delete-client-text');
  if (!box || !txt) return;
  try {
    const p = await api('/api/clients/' + currentClient.id + '/delete-preview');
    const n = p.counts || {};
    const parts = [];
    if (n.ledger) parts.push(n.ledger + ' قيد في سجل الحركة');
    if (n.statements) parts.push(n.statements + ' كشف حساب');
    if (n.documents) parts.push(n.documents + ' فاتورة/إيصال');
    txt.textContent = 'سيتم حذف العميل «' + currentClient.name + '» نهائيًا' + (parts.length ? ' مع ' + parts.join(' و') + ' — ' : ' — ') + 'ولا يمكن التراجع عن هذا الإجراء.';
  } catch (e) {
    txt.textContent = 'سيتم حذف العميل «' + currentClient.name + '» نهائيًا — ولا يمكن التراجع عن هذا الإجراء.';
  }
  box.classList.remove('hidden');
};
window.cancelDeleteClient = function () {
  const box = document.getElementById('delete-client-box');
  if (box) box.classList.add('hidden');
};
window.confirmDeleteClient = async function () {
  if (!currentClient) return;
  const id = currentClient.id;
  const name = currentClient.name;
  try {
    await api('/api/clients/' + id, { method: 'DELETE' });
    currentClient = null; currentClientId = null; editMode = false;
    document.getElementById('client-detail-card').classList.add('hidden');
    document.getElementById('clients-table-card').classList.remove('hidden');
    await loadClients();
    uiAlert('تم حذف العميل «' + name + '» نهائيًا.');
  } catch (e) { uiAlert(e.message); }
};
// نص الشيك كما يظهر في الكشف والإيصال: «شيك رقم X — بنك Y»
function chequeText(e) {
  const ch = e.cheque || (e.cheque_number ? { number: e.cheque_number, bank: e.cheque_bank, status: e.cheque_status } : null);
  if (!ch || !ch.number) return '';
  return 'شيك رقم ' + ch.number + (ch.bank ? ' — بنك ' + ch.bank : '');
}
// اسم الحساب كما يظهر في السجلات الداخلية (زي الديمو بالظبط): حساب العميل
// باسمه، والخزينة باسم الطريقة (بشرطة قصيرة)، وتكلفة الإجراءات (مباشرة)،
// والخصومات باسمها الكامل — بلا أكواد حسابات في العرض.
// التمييز بالدور لا بالكود — حتى لو غيّر المدير كود الحساب أو اسمه.
function registerAccountName(code, name, clientName, role) {
  const c = String(code || '');
  if (role === 'clients' || c === '1120') return 'حساب العميل – ' + (clientName || '');
  if (role === 'discounts' || c === '4104') return 'خصومات وتسويات ممنوحة للعملاء';
  if (role === 'procedures_cost' || c === '5101') return 'تكلفة الإجراءات (مباشرة)';
  return String(name || '').replace(/—/g, '–');
}
// طرفا قيد في السجل الداخلي: من ترحيلات دفتر الأستاذ الفعلية (أولًا)،
// وإلا من سلوك نوع القيد (للقيود الملغاة — ترحيلاتها غير موجودة في الدفتر).
// كل طرف: اسم الحساب + المبلغ. الرصيد الافتتاحي: مدين حساب العميل /
// دائن رأس المال والأرصدة الافتتاحية (أو العكس إن كان دائنًا).
function registerSides(e, clientName) {
  const debit = [], credit = [];
  const push = (arr, code, name, amount, role) => { const a = Number(amount) || 0; if (a > 0) arr.push({ name: registerAccountName(code, name, clientName, role), amount: a }); };
  const pushNamed = (arr, name, amount) => { const a = Number(amount) || 0; if (a > 0) arr.push({ name, amount: a }); };
  const list = Array.isArray(e.postings) ? e.postings : [];
  if (list.length) {
    for (const p of list) { push(debit, p.debit.code, p.debit.name, p.amount, p.debit.role); push(credit, p.credit.code, p.credit.name, p.amount, p.credit.role); }
    return { debit, credit };
  }
  const amt = Math.abs(Number(e.amount) || 0);
  const clientAcc = 'حساب العميل – ' + (clientName || '');
  const methodAcc = e.payment_method_name ? 'الخزينة – ' + e.payment_method_name : '';
  const bt = typeBehaviorOf(e.type);
  if (e.type === 'opening_balance') {
    if (Number(e.amount) > 0) { pushNamed(debit, clientAcc, amt); pushNamed(credit, 'رأس المال والأرصدة الافتتاحية', amt); }
    else if (Number(e.amount) < 0) { pushNamed(debit, 'رأس المال والأرصدة الافتتاحية', amt); pushNamed(credit, clientAcc, amt); }
  } else if (bt === 'service') { pushNamed(debit, clientAcc, amt); pushNamed(credit, 'إيراد الأتعاب', amt); }
  else if (bt === 'procedures' || e.type === 'government_fee') {
    pushNamed(debit, clientAcc, amt); pushNamed(credit, 'إيراد الإجراءات', amt);
    const cost = Math.abs(Number(e.cost) || 0);
    if (cost > 0) { pushNamed(debit, 'تكلفة الإجراءات (مباشرة)', cost); pushNamed(credit, methodAcc || 'مصروفات مستحقة', cost); }
  } else if (bt === 'payment') {
    pushNamed(debit, chequeText(e) ? 'شيكات تحت التحصيل' : (methodAcc || 'الخزينة'), amt); pushNamed(credit, clientAcc, amt);
  } else if (bt === 'discount') { pushNamed(debit, 'خصومات وتسويات ممنوحة للعملاء', amt); pushNamed(credit, clientAcc, amt); }
  else if (bt === 'adjustment') {
    if (Number(e.amount) >= 0) { pushNamed(debit, clientAcc, amt); pushNamed(credit, 'خصومات وتسويات ممنوحة للعملاء', amt); }
    else { pushNamed(debit, 'خصومات وتسويات ممنوحة للعملاء', amt); pushNamed(credit, clientAcc, amt); }
  } else if (e.type === 'tax' || e.type === 'establishment') { pushNamed(debit, clientAcc, amt); pushNamed(credit, 'إيرادات أخرى', amt); }
  return { debit, credit };
}
// نص الطرفين لعمود «الطرفان (مدين / دائن)» في سجل اليومية — بأسماء الحسابات فقط.
function postingsText(e) {
  const sides = registerSides(e, e.client_name || '');
  const d = sides.debit.map(l => l.name).join(' + ');
  const c = sides.credit.map(l => l.name).join(' + ');
  if (!d && !c) return '';
  return `<div class="small muted">مدين: ${escapeHtml(d)} / دائن: ${escapeHtml(c)}</div>`;
}
window.renderLedgerRows = function () {
  if (!currentClient) return;
  const q = (document.getElementById('ledger-search')?.value || '').trim();
  const sort = document.getElementById('ledger-sort')?.value || 'desc';
  let rows = [...currentClient.ledger];
  if (q) rows = rows.filter(e => (e.description || '').includes(q) || (TYPE_LABEL[e.type] || '').includes(q));
  rows.sort((a, b) => sort === 'asc' ? (a.date < b.date ? -1 : 1) : (a.date > b.date ? -1 : 1));
  // الرصيد الجاري يُحسب بتسلسل التاريخ (الأقدم أولاً) بغض النظر عن اتجاه العرض
  // قيد الرصيد الافتتاحي معلوماتي فقط — لا يغيّر الرصيد الجاري (الرصيد الافتتاحي محسوب أصلًا في رصيد أول المدة)
  const ordered = [...currentClient.ledger].sort((a, b) => a.date < b.date ? -1 : a.date > b.date ? 1 : a.id - b.id);
  let run = Number(currentClient.opening_balance) || 0;
  const runMap = {};
  for (const e of ordered) { if (!e.voided && e.type !== 'opening_balance') run += (typeBehaviorOf(e.type) === 'payment' || typeBehaviorOf(e.type) === 'discount') ? -Number(e.amount) : Number(e.amount); runMap[e.id] = run; }
  const tb = document.getElementById('ledger-rows');
  if (!tb) return;
  const colCount = 9;
  tb.innerHTML = rows.length ? rows.map(e => {
    const pay = typeBehaviorOf(e.type) === 'payment';
    const disc = typeBehaviorOf(e.type) === 'discount';
    const opening = e.type === 'opening_balance';
    const desc = disc ? discountLabel(e.discount_percent) : escapeHtml(e.description);
    const chq = chequeText(e);
    const attN = Number(e.attachments) || 0;
    const sides = registerSides(e, currentClient.name);
    const sideHTML = lines => lines.length ? lines.map(l => { const shortName = l.name.replace('حساب العميل – ' + currentClient.name, 'حساب العميل'); return `<div class="post-line"><span class="post-acc">${escapeHtml(shortName)}</span><b class="post-amt num">${money(l.amount)}</b></div>`; }).join('') : '<span class="muted">—</span>';
    const attCell = opening ? '<span class="muted">—</span>' : (attN ? `<button class="btn ghost sm" onclick="openAttachments(${e.id})">مرفق ${attN}</button>` : `<button class="btn ghost sm" onclick="openAttachments(${e.id})" title="إرفاق صور">＋</button>`);
    const actions = opening ? '' : (e.voided ? '' : (disc ? `<button class="btn ghost sm" onclick="voidEntry(${e.id})">إلغاء</button>` : `<button class="btn ghost sm" onclick="printDoc('${pay ? 'receipt' : 'invoice'}',${e.id})">${pay ? 'إيصال' : 'فاتورة'}</button> <button class="btn ghost sm" onclick="voidEntry(${e.id})">إلغاء</button>`));
    return `<tr class="${e.voided ? 'void' : ''}"><td>${fmt(e.date)}</td><td><span class="tag">${escapeHtml(TYPE_LABEL[e.type] || e.type)}</span></td><td class="desc">${desc}${e.voided ? ' (ملغي: ' + escapeHtml(e.void_reason || '') + ')' : ''}</td><td>${escapeHtml(chq || e.payment_method_name || '')}</td><td class="post-cell">${sideHTML(sides.debit)}</td><td class="post-cell">${sideHTML(sides.credit)}</td><td>${money(runMap[e.id])}</td><td>${attCell}</td><td>${actions}</td></tr>`;
  }).join('') : `<tr><td colspan="${colCount}" class="muted">لا توجد حركات مطابقة.</td></tr>`;
};
async function loadServicesIntoSelect() { try { servicesCache = await api('/api/services'); } catch (e) { servicesCache = []; } }
async function loadPaymentMethods() { try { paymentMethodsCache = await api('/api/payment-methods'); } catch (e) { paymentMethodsCache = []; } return paymentMethodsCache; }
async function loadExpenseItems() { try { const d = await api('/api/expense-items'); expenseItemsCache = d.rows || d; } catch (e) { expenseItemsCache = []; } return expenseItemsCache; }

// ---------- اليومية (المكان الوحيد لتسجيل أي حركة) ----------
let journalClient = null; // العميل المختار في نموذج اليومية
let journalSelectedServiceId = null;
let journalInited = false;
const DIR_LABEL = { client: 'عميل', office: 'مكتب', collection: 'تحصيل' };
function journalDirection() { return (document.querySelector('input[name="j-direction"]:checked') || {}).value || 'client'; }
function journalType() { const s = document.getElementById('j-type'); return s ? s.value : 'service'; }

function initJournal() {
  if (journalInited) return;
  journalInited = true;
  const dateEl = document.getElementById('j-date');
  dateEl.value = todayISO();
  document.querySelectorAll('#j-dir-row input[name="j-direction"]').forEach(r => r.addEventListener('change', () => {
    document.querySelectorAll('#j-dir-row .dir-opt').forEach(l => l.classList.toggle('selected', l.dataset.dir === journalDirection()));
    rebuildJournalForm();
  }));
  document.getElementById('j-type').addEventListener('change', rebuildJournalForm);
  document.getElementById('j-item').addEventListener('input', onJournalItemInput);
  document.getElementById('j-pm').addEventListener('change', onJournalPmChange);
  document.getElementById('j-amount').addEventListener('input', () => { checkPmBalance(); onJournalAmountInput(); });
  document.getElementById('j-status').addEventListener('change', rebuildJournalForm);
  document.getElementById('j-cheque-toggle').addEventListener('change', rebuildJournalForm);
  document.getElementById('j-disc-pct').addEventListener('input', onJournalDiscPct);
  document.getElementById('j-attach').addEventListener('change', onJournalAttachPicked);
  let searchTimer = null;
  document.getElementById('j-client-search').addEventListener('input', e => {
    journalClient = null;
    document.getElementById('j-client-note').textContent = '';
    clearTimeout(searchTimer);
    searchTimer = setTimeout(() => searchJournalClient(e.target.value.trim()), 250);
  });
  document.getElementById('journal-form').addEventListener('submit', e => { e.preventDefault(); postJournal('posted'); });
  document.getElementById('j-draft-btn').addEventListener('click', () => postJournal('draft'));
  document.getElementById('j-preview-btn').addEventListener('click', previewJournal);
  document.getElementById('journal-status-filter').addEventListener('change', loadJournal);
  document.getElementById('preview-close-btn').addEventListener('click', closeJournalPreview);
  document.getElementById('preview-post-btn').addEventListener('click', () => { closeJournalPreview(); postJournal('posted'); });
  document.getElementById('journal-form').addEventListener('input', updateJournalDcGrid);
  document.getElementById('journal-form').addEventListener('change', updateJournalDcGrid);
  rebuildJournalForm();
}
// يعيد بناء حقول النموذج حسب الجهة والنوع — وأي اختيار سابق غير صالح يُمسح
function rebuildJournalForm() {
  const dir = journalDirection();
  const typeSel = document.getElementById('j-type');
  const prevType = typeSel.value;
  // إظهار/إخفاء: يبدّل class="hidden" مع style.display معًا — فئة .hidden تحمل
  // ‎display:none!important‎ في styles.css فلا يكفي style.display وحده لإظهار العنصر.
  const show = (id, on) => { const el = document.getElementById(id); if (el) { el.classList.toggle('hidden', !on); el.style.display = on ? '' : 'none'; } };
  const clientWrap = document.getElementById('j-client-wrap');
  const typeWrap = document.getElementById('j-type-wrap');
  const itemWrap = document.getElementById('j-item-wrap');
  const deptWrap = document.getElementById('j-dept-wrap');
  const costWrap = document.getElementById('j-cost-wrap');
  const pmWrap = document.getElementById('j-pm-wrap');
  const discWrap = document.getElementById('j-disc-wrap');
  const statusWrap = document.getElementById('j-status-wrap');
  const chequeToggleWrap = document.getElementById('j-cheque-toggle-wrap');
  const chequeWrap = document.getElementById('j-cheque-wrap');
  const payeeWrap = document.getElementById('j-chq-payee-wrap');
  const status = document.getElementById('j-status').value;
  const pmSel = document.getElementById('j-pm');
  const deptReq = document.getElementById('j-dept-req');
  const itemLabel = document.getElementById('j-item-label');
  const amountLabel = document.getElementById('j-amount-label');
  const costLabel = document.getElementById('j-cost-label');

  if (dir === 'client') {
    // قائمة أنواع القيود من السيرفر (بأسمائها الحالية) — الأنواع ذات سلوك عميل فقط
    const clientTypes = (entryTypesCache || []).filter(t => ['service', 'procedures', 'adjustment', 'discount'].includes(t.behavior));
    typeSel.innerHTML = clientTypes.length ? clientTypes.map(t => `<option value="${escapeHtml(t.key)}">${escapeHtml(t.label)}</option>`).join('') : '<option value="service">أتعاب</option><option value="procedures">إجراءات</option><option value="adjustment">تسوية</option><option value="discount">خصم</option>';
    if (clientTypes.some(t => t.key === prevType) || ['service', 'procedures', 'adjustment', 'discount'].includes(prevType)) typeSel.value = prevType;
    const type = journalType();
    const tb = typeBehaviorOf(type);
    show('j-client-wrap', true); show('j-type-wrap', true);
    show('j-item-wrap', tb !== 'discount');
    itemLabel.textContent = 'الخدمة *';
    fillJournalItemDatalist(servicesCache.map(s => s.name));
    show('j-dept-wrap', true);
    deptReq.style.display = (tb === 'service' || tb === 'procedures') ? '' : 'none';
    show('j-cost-wrap', tb === 'service' || tb === 'procedures');
    costLabel.textContent = tb === 'service' ? 'تكلفة تقديرية' : 'تكلفة فعلية';
    show('j-disc-wrap', tb === 'discount');
    amountLabel.textContent = tb === 'discount' ? 'قيمة الخصم (ج.م.) *' : (tb === 'adjustment' ? 'مبلغ التسوية (ج.م.) *' : 'المبلغ (ج.م.) *');
    show('j-status-wrap', tb === 'procedures');
    show('j-pm-wrap', tb === 'procedures' && status !== 'accrued');
    show('j-cheque-toggle-wrap', tb === 'procedures' && status === 'paid');
    const chqToggle = document.getElementById('j-cheque-toggle').checked;
    show('j-cheque-wrap', tb === 'procedures' && status === 'paid' && chqToggle);
    show('j-chq-payee-wrap', true);
    document.querySelector('#j-pm-wrap label').textContent = 'دُفع من *';
    fillJournalPmSelect(false);
  } else if (dir === 'office') {
    show('j-client-wrap', false); show('j-type-wrap', false);
    show('j-item-wrap', true);
    itemLabel.textContent = 'بند المصروف *';
    fillJournalItemDatalist(expenseItemsCache.map(x => x.name));
    show('j-dept-wrap', false); show('j-cost-wrap', false); show('j-disc-wrap', false);
    amountLabel.textContent = 'المبلغ (ج.م.) *';
    show('j-status-wrap', true);
    show('j-pm-wrap', status !== 'accrued');
    show('j-cheque-toggle-wrap', status === 'paid');
    const chqToggle = document.getElementById('j-cheque-toggle').checked;
    show('j-cheque-wrap', status === 'paid' && chqToggle);
    show('j-chq-payee-wrap', true);
    document.querySelector('#j-pm-wrap label').textContent = 'دُفع من *';
    fillJournalPmSelect(false);
  } else { // collection
    show('j-client-wrap', true); show('j-type-wrap', true);
    // أنواع التحصيل من السيرفر (دفعة + أي نوع مخصص بسلوك الدفعة)
    const payTypes = (entryTypesCache || []).filter(t => t.behavior === 'payment');
    typeSel.innerHTML = payTypes.length ? payTypes.map(t => `<option value="${escapeHtml(t.key)}">${escapeHtml(t.label)}</option>`).join('') : '<option value="payment">دفعة</option>';
    if (payTypes.some(t => t.key === prevType)) typeSel.value = prevType;
    else typeSel.value = payTypes.length ? payTypes[0].key : 'payment';
    show('j-item-wrap', false); show('j-dept-wrap', false); show('j-cost-wrap', false);
    show('j-disc-wrap', false); show('j-status-wrap', false); show('j-cheque-toggle-wrap', false);
    amountLabel.textContent = 'المبلغ المحصَّل (ج.م.) *';
    show('j-pm-wrap', true);
    document.querySelector('#j-pm-wrap label').textContent = 'طريقة التحصيل *';
    fillJournalPmSelect(true);
    const isChq = pmSel.value === 'cheque';
    show('j-cheque-wrap', isChq);
    show('j-chq-payee-wrap', false);
  }
  // حقول حالة المصروف الفرعية (تاريخ الاستحقاق / عدد الشهور) — عبر show() لأنها تحمل class="hidden"
  show('j-due-wrap', status === 'accrued');
  show('j-prepaid-wrap', status === 'prepaid');
  const disc = typeBehaviorOf(journalType()) === 'discount';
  if (disc && journalClient) {
    document.getElementById('j-disc-hint').textContent = 'الرصيد الحالي على العميل: ' + money(Number(journalClient.balance) || 0) + ' ج.م';
  }
  checkPmBalance();
  updateJournalDcGrid();
}
function fillJournalItemDatalist(names) {
  document.getElementById('j-item-dl').innerHTML = names.map(n => `<option value="${escapeHtml(n)}">`).join('');
}
function fillJournalPmSelect(withCheque) {
  const sel = document.getElementById('j-pm');
  const prev = sel.value;
  let html = '<option value="">— اختر —</option>' + paymentMethodsCache.map(m => `<option value="${m.id}">${escapeHtml(m.name)}</option>`).join('');
  if (withCheque) html += '<option value="cheque">شيك — قيد التحصيل</option>';
  sel.innerHTML = html;
  if (prev && [...sel.options].some(o => o.value === prev)) sel.value = prev;
  onJournalPmChange();
}
function onJournalPmChange() {
  const dir = journalDirection();
  const sel = document.getElementById('j-pm');
  const balEl = document.getElementById('j-pm-balance');
  if (dir === 'collection') {
    // إظهار/إخفاء حقول الشيك مباشرة هنا — بلا استدعاء rebuildJournalForm
    // (إعادة البناء من هنا كانت ستعيد ملء القائمة فتستدعي هذه الدالة مجددًا).
    const isChq = sel.value === 'cheque';
    // j-cheque-wrap تحمل class="hidden" — يبدَّل بالفئة وstyle.display معًا ليبقى
    // متسقًا مع show() في rebuildJournalForm (إحداهما وحدها لا تكفي).
    const chqWrap = document.getElementById('j-cheque-wrap');
    chqWrap.classList.toggle('hidden', !isChq);
    chqWrap.style.display = isChq ? '' : 'none';
    document.getElementById('j-chq-payee-wrap').style.display = 'none';
    balEl.textContent = '';
    return;
  }
  const m = paymentMethodsCache.find(x => String(x.id) === String(sel.value));
  if (m && isAdmin() && m.balance != null) balEl.textContent = 'الرصيد المتاح: ' + money(m.balance) + ' ج.م';
  else if (m && !isAdmin()) balEl.textContent = '';
  else balEl.textContent = '';
  checkPmBalance();
}
function checkPmBalance() {
  const warnEl = document.getElementById('j-pm-warn');
  if (!warnEl) return;
  warnEl.textContent = '';
  if (!isAdmin()) return; // المحاسب يرى الأسماء فقط — بلا أرصدة
  const dir = journalDirection();
  const needsPm = (dir === 'office' && document.getElementById('j-status').value !== 'accrued')
    || (dir === 'client' && typeBehaviorOf(journalType()) === 'procedures' && document.getElementById('j-status').value !== 'accrued');
  if (!needsPm) return;
  const m = paymentMethodsCache.find(x => String(x.id) === String(document.getElementById('j-pm').value));
  const amt = Number(document.getElementById('j-amount').value || 0);
  if (m && m.balance != null && amt > 0 && amt > Number(m.balance)) {
    warnEl.textContent = 'تنبيه: المبلغ (' + money(amt) + ' ج.م) أكبر من الرصيد المتاح في «' + m.name + '» (' + money(m.balance) + ' ج.م).';
  }
}
function onJournalItemInput() {
  const dir = journalDirection();
  const v = document.getElementById('j-item').value.trim();
  journalSelectedServiceId = null;
  if (dir !== 'client') return;
  const s = servicesCache.find(x => x.name === v);
  if (s) {
    journalSelectedServiceId = s.id;
    if (!document.getElementById('j-desc').value.trim()) document.getElementById('j-desc').value = s.name;
    if (!document.getElementById('j-amount').value) document.getElementById('j-amount').value = s.price;
    if (isAdmin()) document.getElementById('j-cost').value = (s.cost ?? '');
    const dept = document.getElementById('j-dept'); if (s.department) dept.value = s.department;
  }
}
function onJournalDiscPct() {
  const pctEl = document.getElementById('j-disc-pct');
  const pct = Number(pctEl.value);
  const amtEl = document.getElementById('j-amount');
  if (!pct || pct <= 0) return;
  if (pct > 100) { uiAlert('نسبة الخصم لا يمكن أن تتجاوز 100%'); pctEl.value = ''; amtEl.value = ''; return; }
  const bal = journalClient ? (Number(journalClient.balance) || 0) : 0;
  amtEl.value = Math.round(bal * pct) / 100;
}
function onJournalAmountInput() {
  if (journalType() !== 'discount') return;
  const pctEl = document.getElementById('j-disc-pct');
  const bal = journalClient ? (Number(journalClient.balance) || 0) : 0;
  const amt = Number(document.getElementById('j-amount').value);
  if (pctEl) pctEl.value = (bal > 0 && amt > 0) ? Math.round(amt / bal * 10000) / 100 : '';
}
// ---------- بحث العميل بالإكمال التلقائي (الاسم أو الكود الكامل) ----------
async function searchJournalClient(q) {
  const box = document.getElementById('j-client-results');
  const note = document.getElementById('j-client-note');
  if (!q) { box.classList.add('hidden'); box.innerHTML = ''; note.textContent = ''; return; }
  let r;
  try { r = await api('/api/clients/search?q=' + encodeURIComponent(q)); }
  catch (e) { note.textContent = e.message; return; }
  const rows = r.rows || [];
  if (r.note) note.textContent = r.note;
  else note.textContent = '';
  if (!rows.length) {
    box.classList.add('hidden'); box.innerHTML = '';
    if (!r.note) note.textContent = 'لا يوجد عميل مطابق — جرّب الاسم أو الكود الكامل.';
    return;
  }
  box.innerHTML = rows.map(c => `<button type="button" class="ac-item" data-id="${c.id}"><b>${escapeHtml(c.name)}</b>${c.code ? ` <span class="tag" dir="ltr">${escapeHtml(c.code)}</span>` : ''}<span class="muted small" style="float:left">الرصيد: ${money(c.balance)} ج.م</span></button>`).join('');
  box.classList.remove('hidden');
  box.querySelectorAll('.ac-item').forEach(b => b.addEventListener('click', () => {
    const c = rows.find(x => String(x.id) === b.dataset.id);
    if (!c) return;
    journalClient = c;
    document.getElementById('j-client-search').value = c.name + (c.code ? ' (' + c.code + ')' : '');
    box.classList.add('hidden'); box.innerHTML = '';
    document.getElementById('j-client-note').textContent = 'العميل المختار: ' + c.name + ' — الرصيد الحالي: ' + money(c.balance) + ' ج.م';
    if (typeBehaviorOf(journalType()) === 'discount') rebuildJournalForm();
    updateJournalDcGrid();
  }));
}
// ---------- إرسال قيد اليومية ----------
// يبني جسم القيد من حقول النموذج بعد التحقق — يُرجع الجسم أو null
// (مع رسالة عربية عند أي حقل ناقص). يستخدمه الترحيل والمسودة والمعاينة معًا.
function buildJournalBody() {
  const dir = journalDirection();
  const type = dir === 'collection' ? (journalType() || 'payment') : (dir === 'office' ? undefined : journalType());
  const date = document.getElementById('j-date').value;
  const desc = document.getElementById('j-desc').value.trim();
  const amount = Number(document.getElementById('j-amount').value);
  const itemText = document.getElementById('j-item').value.trim();
  if (!date) { uiAlert('اختر التاريخ من التقويم'); return null; }
  if (!amount || amount <= 0) { uiAlert('المبلغ يجب أن يكون رقمًا أكبر من صفر'); return null; }
  if ((dir === 'client' || dir === 'collection') && !journalClient) { uiAlert('اختر العميل من نتائج البحث أولاً'); return null; }
  if (dir === 'client' && typeBehaviorOf(type) !== 'discount' && !itemText) { uiAlert('اكتب البند أو الخدمة أولاً'); return null; }
  if (dir === 'office' && !itemText) { uiAlert('اكتب بند المصروف أولاً'); return null; }
  if (dir !== 'collection' && !desc && typeBehaviorOf(type) !== 'discount') { uiAlert('اكتب البيان أولاً'); return null; }
  const body = { direction: dir, date, description: desc, amount };
  if (dir === 'client') {
    body.client_id = journalClient.id;
    body.type = type;
    body.item = itemText || undefined;
    // البند المكتوب يُحلّ إلى خدمة القائمة المطابقة لاسمه أولًا — فتغيير الاسم يغيّر الخدمة المرتبطة
    if (itemText) {
      const match = servicesCache.find(s => s.name === itemText);
      if (match) body.service_id = match.id;
      else if (journalSelectedServiceId) { const cur = servicesCache.find(s => s.id === journalSelectedServiceId); if (cur && cur.name === itemText) body.service_id = journalSelectedServiceId; }
    }
    const dept = document.getElementById('j-dept').value;
    if (typeBehaviorOf(type) === 'service' || typeBehaviorOf(type) === 'procedures') {
      if (!dept) { uiAlert('اختر القسم أولاً — القسم إلزامي على الأتعاب والإجراءات'); return null; }
      body.department = dept;
    } else if (dept) body.department = dept;
    if (typeBehaviorOf(type) === 'service' || typeBehaviorOf(type) === 'procedures') {
      if (isAdmin()) body.cost = Number(document.getElementById('j-cost').value || 0);
      // المحاسب لا يرسل التكلفة ولا يراها — السيرفر يشتقها من الخدمة المختارة
    }
    if (typeBehaviorOf(type) === 'discount') {
      const pct = Number(document.getElementById('j-disc-pct').value || 0);
      if (pct > 0) body.discount_percent = pct;
      const bal = Number(journalClient.balance) || 0;
      if (amount > bal) { uiAlert('الخصم أكبر من الرصيد المستحق (' + money(bal) + ' ج.م)'); return null; }
      body.description = document.getElementById('j-disc-reason').value.trim();
    }
    if (typeBehaviorOf(type) === 'procedures') {
      const status = document.getElementById('j-status').value;
      body.expense_status = status;
      if (status === 'accrued') {
        body.due_date = document.getElementById('j-due-date').value;
        if (!body.due_date) { uiAlert('اختر تاريخ استحقاق السداد'); return null; }
      } else if (status === 'prepaid') {
        body.prepaid_months = Number(document.getElementById('j-prepaid-months').value || 0);
        if (!body.prepaid_months || body.prepaid_months < 1) { uiAlert('اكتب عدد شهور الاستهلاك'); return null; }
        body.payment_method_id = Number(document.getElementById('j-pm').value || 0) || null;
        if (!body.payment_method_id) { uiAlert('اختر طريقة الدفع أولاً'); return null; }
      } else {
        body.payment_method_id = Number(document.getElementById('j-pm').value || 0) || null;
        if (!body.payment_method_id) { uiAlert('اختر طريقة الدفع أولاً'); return null; }
        if (document.getElementById('j-cheque-toggle').checked) {
          const chq = readChequeFields(true);
          if (!chq) return null;
          body.cheque = chq;
        }
      }
    }
  } else if (dir === 'office') {
    body.item = itemText;
    const status = document.getElementById('j-status').value;
    body.expense_status = status;
    if (status === 'accrued') {
      body.due_date = document.getElementById('j-due-date').value;
      if (!body.due_date) { uiAlert('اختر تاريخ استحقاق السداد'); return null; }
    } else if (status === 'prepaid') {
      body.prepaid_months = Number(document.getElementById('j-prepaid-months').value || 0);
      if (!body.prepaid_months || body.prepaid_months < 1) { uiAlert('اكتب عدد شهور الاستهلاك'); return null; }
      body.payment_method_id = Number(document.getElementById('j-pm').value || 0) || null;
      if (!body.payment_method_id) { uiAlert('اختر طريقة الدفع أولاً'); return null; }
    } else {
      body.payment_method_id = Number(document.getElementById('j-pm').value || 0) || null;
      if (!body.payment_method_id) { uiAlert('اختر طريقة الدفع أولاً'); return null; }
      if (document.getElementById('j-cheque-toggle').checked) {
        const chq = readChequeFields(true);
        if (!chq) return null;
        body.cheque = chq;
      }
    }
  } else { // collection
    body.client_id = journalClient.id;
    body.type = 'payment';
    if (document.getElementById('j-pm').value === 'cheque') {
      const chq = readChequeFields(false);
      if (!chq) return null;
      body.cheque = chq;
    } else {
      body.payment_method_id = Number(document.getElementById('j-pm').value || 0) || null;
      if (!body.payment_method_id) { uiAlert('اختر طريقة التحصيل أولاً'); return null; }
    }
  }
  // هل البند المكتوب جديد على القائمة؟ — لنعرض تأكيد إضافته بعد الحفظ
  return body;
}

// ---------- إرسال قيد اليومية (ترحيل أو مسودة) ----------
async function postJournal(status) {
  const msgEl = document.getElementById('j-form-msg');
  msgEl.textContent = '';
  const body = buildJournalBody();
  if (!body) return;
  const dir = body.direction;
  const type = body.type;
  const itemText = body.item || '';
  const knownItems = dir === 'office' ? expenseItemsCache.map(x => x.name) : servicesCache.map(s => s.name);
  const isNewItem = !!itemText && !knownItems.includes(itemText) && (dir === 'client' ? (typeBehaviorOf(type) === 'service' || typeBehaviorOf(type) === 'procedures') : dir === 'office');
  try {
    if (editingDraftId) {
      const doneId = editingDraftId;
      await api('/api/ledger/' + doneId, { method: 'PUT', body: JSON.stringify({ ...body, status }) });
      if (pendingAttach.length) {
        const items = pendingAttach.slice();
        pendingAttach = [];
        for (const it of items) {
          try { await api('/api/ledger/' + doneId + '/attachments', { method: 'POST', body: JSON.stringify({ file: it.data, name: it.name, mime: it.mime }) }); }
          catch (e2) { uiAlert('تعذّر إرفاق صورة «' + it.name + '»: ' + e2.message); }
        }
      }
      editingDraftId = null;
      document.getElementById('j-edit-banner').classList.add('hidden');
      document.getElementById('j-post-btn').textContent = 'ترحيل';
      document.getElementById('j-draft-btn').textContent = 'حفظ كمسودة';
      await loadServicesIntoSelect();
      await loadExpenseItems();
      resetJournalForm();
      await loadJournal();
      msgEl.textContent = status === 'draft' ? 'تم حفظ تعديل المسودة.' : 'تم حفظ التعديل وترحيل القيد.';
      setTimeout(() => { msgEl.textContent = ''; }, 6000);
      return;
    }
    const r = await api('/api/journal', { method: 'POST', body: JSON.stringify({ ...body, status }) });
    if (r && r.id && pendingAttach.length) {
      const items = pendingAttach.slice();
      pendingAttach = [];
      for (const it of items) {
        try { await api('/api/ledger/' + r.id + '/attachments', { method: 'POST', body: JSON.stringify({ file: it.data, name: it.name, mime: it.mime }) }); }
        catch (e2) { uiAlert('تعذّر إرفاق صورة «' + it.name + '»: ' + e2.message); }
      }
    }
    // تحديث القوائم المنسدلة بعد الحفظ — فالبند الجديد يظهر فيها فورًا
    await loadServicesIntoSelect();
    await loadExpenseItems();
    resetJournalForm();
    await loadJournal();
    let note = status === 'draft' ? 'تم حفظ المسودة بنجاح — لا تؤثر في أي رصيد حتى ترحيلها.' : 'تم حفظ القيد بنجاح.';
    if (isNewItem) note += ' تمت إضافة «' + itemText + '» إلى القائمة.';
    if (r && r.warning) note += ' ' + r.warning;
    msgEl.textContent = note;
    setTimeout(() => { msgEl.textContent = ''; }, 6000);
  } catch (err) { uiAlert(err.message); }
}
// ---------- تعديل مسودة / تصحيح قيد مرحّل ----------
// المسودة تُعدَّل في النموذج نفسه ثم تُحفظ؛ والقيد المرحّل لا يُعدَّل بصمت —
// «تصحيح» يلغي القديم ويفتح قيدًا جديدًا بنفس بياناته، ويبقى القديم مشطوبًا.
let editingDraftId = null;
async function fillJournalForm(e) {
  resetJournalForm();
  editingDraftId = null;
  const dir = e.direction || 'client';
  const radio = document.querySelector('#j-dir-row input[name="j-direction"][value="' + dir + '"]');
  if (radio) { radio.checked = true; document.querySelectorAll('#j-dir-row .dir-opt').forEach(l => l.classList.toggle('selected', l.dataset.dir === dir)); }
  rebuildJournalForm();
  if (e.client_id) {
    try {
      const c = await api('/api/clients/' + e.client_id);
      journalClient = { id: c.id, name: c.name, balance: c.balance };
      document.getElementById('j-client-search').value = c.name + (c.code ? ' (' + c.code + ')' : '');
    } catch (_) { journalClient = { id: e.client_id, name: e.client_name || '', balance: 0 }; }
  }
  if (dir === 'client') {
    const typeSel = document.getElementById('j-type');
    if (typeSel && e.type) typeSel.value = e.type;
    rebuildJournalForm();
  }
  let itemText = '';
  if (e.service_id) { const sv = (servicesCache || []).find(x => x.id === e.service_id); itemText = sv ? sv.name : ''; journalSelectedServiceId = e.service_id; }
  if (!itemText && e.expense_item_id) { const it = (expenseItemsCache || []).find(x => x.id === e.expense_item_id); itemText = it ? it.name : ''; }
  if (!itemText && typeBehaviorOf(e.type) !== 'discount') itemText = e.description || '';
  document.getElementById('j-item').value = itemText;
  if (e.department) { const d = document.getElementById('j-dept'); if (d) d.value = e.department; }
  if (isAdmin()) document.getElementById('j-cost').value = (e.cost ?? '');
  document.getElementById('j-amount').value = (e.amount ?? '');
  document.getElementById('j-date').value = e.date || todayISO();
  document.getElementById('j-desc').value = typeBehaviorOf(e.type) === 'discount' ? '' : (e.description || '');
  if (typeBehaviorOf(e.type) === 'discount') {
    document.getElementById('j-disc-pct').value = (e.discount_percent ?? '');
    document.getElementById('j-disc-reason').value = (e.discount_reason || e.description || '');
  }
  if (e.expense_status) {
    document.getElementById('j-status').value = e.expense_status;
    rebuildJournalForm();
    if (e.due_date) document.getElementById('j-due-date').value = e.due_date;
    if (e.prepaid_months) document.getElementById('j-prepaid-months').value = e.prepaid_months;
  }
  const chq = e.cheque || null;
  if (dir === 'collection' && chq) {
    document.getElementById('j-pm').value = 'cheque';
    onJournalPmChange();
    document.getElementById('j-chq-number').value = chq.number || '';
    document.getElementById('j-chq-bank').value = chq.bank || '';
    document.getElementById('j-chq-due').value = chq.due_date || '';
  } else {
    if (e.payment_method_id) document.getElementById('j-pm').value = String(e.payment_method_id);
    if (chq) {
      document.getElementById('j-cheque-toggle').checked = true;
      rebuildJournalForm();
      document.getElementById('j-chq-number').value = chq.number || '';
      document.getElementById('j-chq-bank').value = chq.bank || '';
      document.getElementById('j-chq-due').value = chq.due_date || '';
      document.getElementById('j-chq-payee').value = chq.payee || '';
    }
  }
  rebuildJournalForm();
  if (dir === 'collection' && chq) { document.getElementById('j-pm').value = 'cheque'; onJournalPmChange(); }
  else if (e.payment_method_id) document.getElementById('j-pm').value = String(e.payment_method_id);
  document.getElementById('j-desc').value = typeBehaviorOf(e.type) === 'discount' ? '' : (e.description || '');
  document.getElementById('journal-form-card').scrollIntoView({ behavior: 'smooth', block: 'start' });
}
window.editDraft = async function (id) {
  try {
    const e = await api('/api/ledger/' + id);
    if ((e.status || 'posted') !== 'draft') { uiAlert('هذه ليست مسودة.'); return; }
    await fillJournalForm(e);
    editingDraftId = id;
    document.getElementById('j-edit-banner').classList.remove('hidden');
    document.getElementById('j-edit-banner-text').textContent = 'تعديل مسودة قيد #' + id + ' — احفظ التعديل بالترحيل أو كمسودة، أو ألغِ التعديل.';
    document.getElementById('j-post-btn').textContent = 'حفظ التعديل وترحيله';
    document.getElementById('j-draft-btn').textContent = 'حفظ التعديل كمسودة';
    document.getElementById('j-form-msg').textContent = '';
  } catch (err) { uiAlert(err.message); }
};
window.correctEntry = async function (id) {
  if (!await uiConfirm('سيُلغى القيد الحالي (يبقى في السجل مشطوبًا) ويُفتح قيد جديد بنفس بياناته للتسجيل. متابعة؟')) return;
  try {
    await api('/api/ledger/' + id + '/void', { method: 'POST', body: JSON.stringify({ reason: 'تصحيح قيد — إعادة تسجيل' }) });
    const e = await api('/api/ledger/' + id);
    await fillJournalForm(e);
    editingDraftId = null;
    document.getElementById('j-edit-banner').classList.remove('hidden');
    document.getElementById('j-edit-banner-text').textContent = 'تصحيح قيد #' + id + ' — القيد القديم أُلغي وبقي مشطوبًا في السجل؛ راجع البيانات وسجّل القيد الجديد.';
    await loadJournal();
  } catch (err) { uiAlert(err.message); }
};
window.cancelDraftEdit = function () {
  editingDraftId = null;
  resetJournalForm();
  document.getElementById('j-edit-banner').classList.add('hidden');
  document.getElementById('j-post-btn').textContent = 'ترحيل';
  document.getElementById('j-draft-btn').textContent = 'حفظ كمسودة';
};
function readChequeFields(withPayee) {
  const number = document.getElementById('j-chq-number').value.trim();
  const bank = document.getElementById('j-chq-bank').value.trim();
  const due = document.getElementById('j-chq-due').value;
  const payee = document.getElementById('j-chq-payee').value.trim();
  if (!number) { uiAlert('اكتب رقم الشيك أولاً'); return null; }
  if (!bank) { uiAlert('اكتب اسم البنك أولاً'); return null; }
  if (!due) { uiAlert('اختر تاريخ استحقاق الشيك'); return null; }
  if (withPayee && !payee) { uiAlert('اكتب اسم المستفيد من الشيك أولاً'); return null; }
  const chq = { number, bank, due_date: due };
  if (withPayee) chq.payee = payee;
  return chq;
}
function resetJournalForm() {
  journalClient = null;
  journalSelectedServiceId = null;
  document.getElementById('j-client-search').value = '';
  document.getElementById('j-client-note').textContent = '';
  document.getElementById('j-client-results').classList.add('hidden');
  document.getElementById('j-item').value = '';
  document.getElementById('j-desc').value = '';
  document.getElementById('j-amount').value = '';
  document.getElementById('j-cost').value = '';
  document.getElementById('j-disc-pct').value = '';
  document.getElementById('j-disc-reason').value = '';
  document.getElementById('j-date').value = todayISO();
  document.getElementById('j-cheque-toggle').checked = false;
  document.getElementById('j-chq-number').value = '';
  document.getElementById('j-chq-bank').value = '';
  document.getElementById('j-chq-due').value = '';
  document.getElementById('j-chq-payee').value = '';
  document.getElementById('j-attach').value = '';
  pendingAttach = [];
  renderPendingAttach(); // فتح نموذج جديد: العدّاد يُصفَّر مع القائمة الفعلية
  rebuildJournalForm();
}

// ---------- جدول المدين/الدائن الحي — أسطر مشتقة من حقول النموذج ----------
// ليست يومية حرة متعددة الأسطر: اليومية تسجل بنود المكتب فقط،
// فالأسطر تُشتق من النموذج، والنموذج هو سطح التحرير.
// أسماء/أكواد الحسابات النظامية تُقرأ من دليل الحسابات (فإعادة التسمية أو
// تغيير الكود من الدليل تنعكس هنا فورًا) — مع رجوع لأكواد v3.0.2 إن تعذّر
// التحميل (كالمحاسب الذي لا يصل إلى الدليل).
let glChartCache = null; // { byCode, byRole, methodCodeById }
async function loadGlChartCache() {
  if (!isAdmin()) return glChartCache;
  if (glChartCache) return glChartCache;
  try {
    const chart = await api('/api/gl/chart');
    const flat = flattenGlAccounts(chart);
    const byCode = {}, byRole = {}, methodCodeById = {};
    for (const a of flat) {
      byCode[String(a.code)] = a;
      if (a.role) byRole[a.role] = a;
      if (a.source === 'method' && a.source_id != null) methodCodeById[a.source_id] = a.code;
    }
    glChartCache = { byCode, byRole, methodCodeById };
  } catch (e) { glChartCache = { byCode: {}, byRole: {}, methodCodeById: {} }; }
  return glChartCache;
}
function sysAcct(role, legacyCode, legacyName) {
  const hit = glChartCache && glChartCache.byRole[role];
  if (hit) return { code: String(hit.code), name: hit.name };
  return { code: String(legacyCode), name: legacyName };
}
function journalItemAccount(itemName) {
  const it = expenseItemsCache.find(x => x.name === itemName);
  if (!it) return { code: '—', name: itemName || 'بند مصروف' };
  if (it.code) return { code: String(it.code), name: it.name };
  const sameClass = expenseItemsCache.filter(x => x.class === it.class).sort((a, b) => a.id - b.id);
  const idx = sameClass.findIndex(x => x.id === it.id);
  const code = (it.class === 'operating' ? '5201' : '5202') + String(idx + 1).padStart(2, '0');
  return { code, name: it.name };
}
function journalMethodAccount(methodId) {
  const m = paymentMethodsCache.find(x => String(x.id) === String(methodId));
  if (!m) return { code: '—', name: 'طريقة دفع' };
  const cached = glChartCache && glChartCache.methodCodeById[methodId];
  if (cached) return { code: String(cached), name: 'الخزينة — ' + m.name };
  const idx = paymentMethodsCache.findIndex(x => String(x.id) === String(methodId));
  return { code: '110' + (idx + 1), name: 'الخزينة — ' + m.name };
}
function deriveJournalPostings() {
  const dir = journalDirection();
  const amount = Number(document.getElementById('j-amount').value || 0);
  const desc = document.getElementById('j-desc').value.trim() || document.getElementById('j-item').value.trim();
  if (!amount || amount <= 0) return { lines: [], totalDebit: 0, totalCredit: 0, difference: 0 };
  const clients = sysAcct('clients', '1120', 'العملاء');
  const lines = [];
  if (dir === 'client') {
    const type = journalType();
    const tb = typeBehaviorOf(type);
    if (tb === 'service') {
      lines.push({ account: clients, desc, debit: amount, credit: 0 });
      lines.push({ account: sysAcct('fees_revenue', '4101', 'إيراد الأتعاب'), desc, debit: 0, credit: amount });
    } else if (tb === 'procedures') {
      lines.push({ account: clients, desc, debit: amount, credit: 0 });
      lines.push({ account: sysAcct('procedures_revenue', '4102', 'إيراد الإجراءات'), desc, debit: 0, credit: amount });
      const cost = Number(document.getElementById('j-cost').value || 0);
      const status = document.getElementById('j-status').value;
      if (cost > 0) {
        const pmId = document.getElementById('j-pm').value;
        lines.push({ account: sysAcct('procedures_cost', '5101', 'تكلفة الإجراءات الفعلية'), desc: 'تكلفة — ' + desc, debit: cost, credit: 0 });
        if (status === 'accrued') lines.push({ account: sysAcct('accrued', '2101', 'مصروفات مستحقة'), desc: 'تكلفة — ' + desc, debit: 0, credit: cost });
        else lines.push({ account: journalMethodAccount(pmId), desc: 'تكلفة — ' + desc, debit: 0, credit: cost });
      }
    } else if (tb === 'adjustment') {
      lines.push({ account: clients, desc, debit: amount, credit: 0 });
      lines.push({ account: sysAcct('discounts', '4104', 'خصومات وتسويات'), desc, debit: 0, credit: amount });
    } else if (tb === 'discount') {
      lines.push({ account: sysAcct('discounts', '4104', 'خصومات وتسويات'), desc: discountLabel(Number(document.getElementById('j-disc-pct').value || 0)), debit: amount, credit: 0 });
      lines.push({ account: clients, desc, debit: 0, credit: amount });
    }
  } else if (dir === 'office') {
    const itemName = document.getElementById('j-item').value.trim();
    const itemAcct = journalItemAccount(itemName);
    const status = document.getElementById('j-status').value;
    if (status === 'accrued') {
      lines.push({ account: itemAcct, desc, debit: amount, credit: 0 });
      lines.push({ account: sysAcct('accrued', '2101', 'مصروفات مستحقة'), desc, debit: 0, credit: amount });
    } else if (status === 'prepaid') {
      lines.push({ account: sysAcct('prepaid', '1122', 'مصروفات مقدمة'), desc, debit: amount, credit: 0 });
      lines.push({ account: journalMethodAccount(document.getElementById('j-pm').value), desc, debit: 0, credit: amount });
    } else {
      lines.push({ account: itemAcct, desc, debit: amount, credit: 0 });
      lines.push({ account: journalMethodAccount(document.getElementById('j-pm').value), desc, debit: 0, credit: amount });
    }
  } else { // collection
    if (document.getElementById('j-pm').value === 'cheque') {
      lines.push({ account: sysAcct('cheques', '1121', 'شيكات تحت التحصيل'), desc, debit: amount, credit: 0 });
    } else {
      lines.push({ account: journalMethodAccount(document.getElementById('j-pm').value), desc, debit: amount, credit: 0 });
    }
    lines.push({ account: clients, desc, debit: 0, credit: amount });
  }
  const totalDebit = lines.reduce((s, l) => s + (Number(l.debit) || 0), 0);
  const totalCredit = lines.reduce((s, l) => s + (Number(l.credit) || 0), 0);
  return { lines, totalDebit, totalCredit, difference: Math.round((totalDebit - totalCredit) * 100) / 100 };
}
function updateJournalDcGrid() {
  const wrap = document.getElementById('j-dc-wrap');
  if (!wrap) return;
  const p = deriveJournalPostings();
  const postBtn = document.getElementById('j-post-btn');
  if (!p.lines.length) {
    wrap.innerHTML = '';
    if (postBtn) postBtn.disabled = false;
    return;
  }
  const balanced = p.difference === 0;
  wrap.innerHTML = `<h3>طرفا القيد (مدين / دائن)</h3>
  <div class="tw"><table><tr><th>الحساب</th><th>البيان</th><th>مدين</th><th>دائن</th></tr>
  ${p.lines.map(l => `<tr><td class="desc"><span dir="ltr">${escapeHtml(l.account.code)}</span> — ${escapeHtml(l.account.name)}</td><td class="desc">${escapeHtml(l.desc)}</td><td class="num">${l.debit ? money(l.debit) : ''}</td><td class="num">${l.credit ? money(l.credit) : ''}</td></tr>`).join('')}
  <tr style="font-weight:800;background:var(--row)"><td colspan="2">الإجمالي</td><td class="num">${money(p.totalDebit)}</td><td class="num">${money(p.totalCredit)}</td></tr>
  </table></div>
  <p class="${balanced ? 'pos' : 'neg'}" style="font-weight:700;margin:6px 0 0">${balanced ? '✓ متوازن — إجمالي المدين = إجمالي الدائن' : 'الفرق: ' + money(p.difference) + ' ج.م — القيد غير متوازن ولا يمكن ترحيله'}</p>`;
  if (postBtn) postBtn.disabled = !balanced;
}
// ---------- معاينة القيد قبل الترحيل (محاكاة) ----------
function closeJournalPreview() {
  document.getElementById('preview-modal').classList.add('hidden');
  restoreFocus();
}
document.getElementById('preview-close-btn') && document.getElementById('preview-close-btn').addEventListener('click', closeJournalPreview);
async function previewJournal() {
  const body = buildJournalBody();
  if (!body) return;
  const content = document.getElementById('preview-content');
  content.innerHTML = '<p class="muted">جارٍ تجهيز المعاينة…</p>';
  document.getElementById('preview-modal').classList.remove('hidden');
  let data = null;
  try { data = await api('/api/journal/preview', { method: 'POST', body: JSON.stringify(body) }); } catch (e) { data = null; }
  if (!data) {
    // المعاينة المحلية من الأسطر المشتقة — نفس الأرقام التي يعرضها الجدول الحي،
    // مجمّعة في أزواج مدين/دائن كما سيرحَّل القيد فعلًا.
    const p = deriveJournalPostings();
    const postings = [];
    for (let i = 0; i < p.lines.length; i++) {
      const l = p.lines[i];
      const nx = p.lines[i + 1];
      if (l.debit && nx && nx.credit && Number(l.debit) === Number(nx.credit)) { postings.push({ debit: l.account, credit: nx.account, amount: l.debit, description: l.desc }); i++; }
      else postings.push({ debit: l.debit ? l.account : null, credit: l.credit ? l.account : null, amount: l.debit || l.credit, description: l.desc });
    }
    data = { postings, t_accounts: [], balanced: p.difference === 0, difference: p.difference };
    const seen = {};
    p.lines.forEach(l => {
      const k = l.account.code;
      seen[k] = seen[k] || { code: l.account.code, name: l.account.name, balance_before: null, debit: 0, credit: 0 };
      seen[k].debit += Number(l.debit) || 0;
      seen[k].credit += Number(l.credit) || 0;
    });
    data.t_accounts = Object.values(seen).map(t => ({ ...t, balance_after: null }));
  }
  const postings = data.postings || [];
  const tAccts = data.t_accounts || [];
  const balanced = data.balanced !== false && (Number(data.difference) || 0) === 0;
  content.innerHTML = `
  <p class="${balanced ? 'pos' : 'neg'}" style="font-weight:700">${balanced ? '✓ القيد متوازن — مدين = دائن' : 'القيد غير متوازن — الفرق: ' + money(data.difference || 0) + ' ج.م — لا يمكن ترحيله'}</p>
  <div class="tw"><table><tr><th>مدين</th><th>دائن</th><th>المبلغ</th><th>البيان</th></tr>
  ${postings.length ? postings.map(p => `<tr><td class="desc">${p.debit ? escapeHtml(p.debit.name) + ' <span class="muted small" dir="ltr">(' + escapeHtml(p.debit.code) + ')</span>' : '—'}</td><td class="desc">${p.credit ? escapeHtml(p.credit.name) + ' <span class="muted small" dir="ltr">(' + escapeHtml(p.credit.code) + ')</span>' : '—'}</td><td class="num">${money(p.amount)}</td><td class="desc">${escapeHtml(p.description || '')}</td></tr>`).join('') : '<tr><td colspan="4" class="muted">لا توجد أسطر.</td></tr>'}
  </table></div>
  ${tAccts.length ? `<h3 style="margin:12px 0 6px">حساب T لكل حساب يمسّه القيد</h3>` + tAccts.map(t => `
  <div class="t-mini"><div class="row-between"><b>${escapeHtml(t.name)} <span class="muted small" dir="ltr">${escapeHtml(String(t.code))}</span></b></div>
  <div class="t-mini-grid"><div><small>مدين</small><b>${money(t.debit)}</b></div><div><small>دائن</small><b>${money(t.credit)}</b></div><div><small>الرصيد قبل</small><b>${t.balance_before == null ? '—' : money(t.balance_before)}</b></div><div><small>الرصيد بعد</small><b>${t.balance_after == null ? '—' : money(t.balance_after)}</b></div></div></div>`).join('') : ''}
  <p class="muted small">المعاينة لا تحفظ شيئًا — راجع الأسطر ثم اضغط «ترحيل» أو «إغلاق».</p>`;
  document.getElementById('preview-post-btn').disabled = !balanced;
}
// ---------- ترحيل / حذف مسودة من سجل الحركة ----------
window.postDraft = async function (id) {
  try { await api('/api/journal/' + id + '/post', { method: 'POST', body: JSON.stringify({}) }); await loadJournal(); }
  catch (e) { uiAlert(e.message); }
};
window.deleteDraft = async function (id) {
  if (!(await uiConfirm('حذف هذه المسودة نهائيًا؟'))) return;
  let ok = false;
  try { await api('/api/journal/' + id, { method: 'DELETE' }); ok = true; }
  catch (e1) {
    try { await api('/api/ledger/' + id, { method: 'DELETE' }); ok = true; } catch (e2) { ok = false; }
  }
  if (ok) await loadJournal();
  else uiAlert('تعذّر حذف المسودة.');
};
// ---------- تحميل اليومية: الإجماليات + سجل الحركة للفترة المشتركة ----------
async function loadJournal() {
  renderPeriodSelector('journal-period');
  initJournal();
  // إعادة بناء النموذج عند كل فتح للتبويب — حتى تظهر أسماء أنواع القيود
  // الحالية فورًا (بعد إعادة تسمية أو إضافة نوع من الإعدادات) بلا إعادة تحميل.
  rebuildJournalForm();
  renderPendingAttach(); // فتح صفحة اليومية: العدّاد يُعاد عرضه من القائمة الفعلية (دون مسحها)
  await loadServicesIntoSelect();
  await loadPaymentMethods();
  await loadExpenseItems();
  await loadGlChartCache();
  updateJournalDcGrid();
  fillJournalItemDatalist(journalDirection() === 'office' ? expenseItemsCache.map(x => x.name) : servicesCache.map(s => s.name));
  fillJournalPmSelect(journalDirection() === 'collection');
  const deptSel = document.getElementById('j-dept');
  if (deptSel && !deptSel.options.length) {
    deptSel.innerHTML = Object.entries(DEPT_LABEL).map(([v, l]) => `<option value="${v}">${escapeHtml(l)}</option>`).join('');
    deptSel.value = 'audit';
  }
  const r = periodRange();
  const statusFilter = document.getElementById('journal-status-filter')?.value || 'all';
  let data;
  try {
    const params = new URLSearchParams();
    if (r.from) params.set('from', r.from);
    if (r.to) params.set('to', r.to);
    if (statusFilter !== 'all') params.set('status', statusFilter);
    const q = params.toString() ? '?' + params.toString() : '';
    data = await api('/api/journal' + q);
  } catch (e) {
    document.getElementById('journal-register').innerHTML = '<p class="error">' + escapeHtml(e.message) + '</p>';
    document.getElementById('journal-totals').innerHTML = '';
    return;
  }
  const rows = data.rows || data.entries || data.ledger || (Array.isArray(data) ? data : []);
  renderJournalTotals(rows);
  renderJournalRegister(rows);
  updateJournalDcGrid();
}
function renderJournalTotals(rows) {
  const live = rows.filter(e => !e.voided && e.status !== 'draft'); // المسودات لا تؤثر في أي إجمالي
  const office = live.filter(e => e.direction === 'office' && e.type !== 'accrued_settlement').reduce((s, e) => s + (Number(e.amount) || 0), 0);
  const clientExp = live.filter(e => e.direction === 'client' && ['service', 'procedures', 'adjustment'].includes(typeBehaviorOf(e.type))).reduce((s, e) => s + (Number(e.amount) || 0), 0);
  const discounts = live.filter(e => e.direction === 'client' && typeBehaviorOf(e.type) === 'discount').reduce((s, e) => s + (Number(e.amount) || 0), 0);
  const coll = live.filter(e => e.direction === 'collection');
  const collTotal = coll.reduce((s, e) => s + (Number(e.amount) || 0), 0);
  const byMethod = {};
  coll.forEach(e => {
    const key = (chequeText(e) || e.cheque_id) ? 'شيك (قيد التحصيل)' : (e.payment_method_name || '—');
    byMethod[key] = (byMethod[key] || 0) + (Number(e.amount) || 0);
  });
  document.getElementById('journal-totals').innerHTML = `
  <div class="stats">
    <div class="stat"><small>مصروفات على المكتب</small><b>${money(office)}</b></div>
    <div class="stat"><small>مصروفات على العملاء</small><b>${money(clientExp)}</b></div>
    <div class="stat"><small>تحصيلات من العملاء</small><b class="pos">${money(collTotal)}</b></div>
    ${discounts > 0 ? `<div class="stat"><small>خصومات</small><b>${money(discounts)}</b></div>` : ''}
  </div>
  ${Object.keys(byMethod).length ? `<div class="stats">${Object.entries(byMethod).map(([k, v]) => `<div class="stat"><small>تحصيلات ${escapeHtml(k)}</small><b>${money(v)}</b></div>`).join('')}</div>` : ''}`;
}
function renderJournalRegister(rows) {
  const el = document.getElementById('journal-register');
  const live = [...rows].sort((a, b) => (a.date < b.date ? 1 : a.date > b.date ? -1 : (b.id || 0) - (a.id || 0)));
  if (!live.length) { el.innerHTML = '<p class="muted">لا توجد حركات في هذه الفترة.</p>'; return; }
  // الرصيد الجاري: صافي حركة الخزينة من بداية الفترة المعروضة (دخول − خروج)؛
  // وإن أرسل السيرفر رصيدًا جاريًا لكل قيد يُستخدم هو بدلًا من الحساب المحلي.
  const ordered = [...rows].sort((a, b) => (a.date < b.date ? -1 : a.date > b.date ? 1 : (a.id || 0) - (b.id || 0)));
  let run = 0;
  const runMap = {};
  for (const e of ordered) {
    if (e.running_balance != null) { runMap[e.id] = e.running_balance; continue; }
    if (!e.voided) {
      if (e.direction === 'collection' && !chequeText(e)) run += Number(e.amount) || 0;
      else if (e.direction === 'office' && e.expense_status !== 'accrued' && e.type !== 'accrued_settlement') run -= Number(e.amount) || 0;
      else if (e.direction === 'client' && typeBehaviorOf(e.type) === 'procedures' && e.expense_status !== 'accrued') run -= Number(e.cost) || 0;
    }
    runMap[e.id] = run;
  }
  el.innerHTML = `<div class="tw"><table><tr><th>التاريخ</th><th>الجهة</th><th>العميل / البند</th><th>البيان</th><th>الطرفان (مدين / دائن)</th><th>المبلغ</th><th>رصيد الخزينة</th><th>إجراءات</th></tr>
  ${live.map(e => {
    const desc = typeBehaviorOf(e.type) === 'discount' ? discountLabel(e.discount_percent) : escapeHtml(e.description || e.item || '');
    const who = e.direction === 'office' ? 'المكتب' : escapeHtml(e.client_name || '');
    const item = escapeHtml(e.item || e.service_name || '');
    const chq = chequeText(e);
    const isDraft = e.status === 'draft';
    const draftCell = isDraft ? `<span class="bd b-wn">مسودة</span> <button class="btn sm" onclick="postDraft(${e.id})">ترحيل</button> <button class="btn ghost sm" onclick="editDraft(${e.id})">تعديل</button> <button class="btn danger sm" onclick="deleteDraft(${e.id})">حذف</button>` : (e.voided ? '' : `<button class="btn ghost sm" onclick="correctEntry(${e.id})">تصحيح</button>`);
    return `<tr class="${e.voided ? 'void' : ''}"><td>${fmt(e.date)}</td><td><span class="tag">${escapeHtml(DIR_LABEL[e.direction] || e.direction)}</span></td><td class="desc">${who}${item ? '<br><span class="muted small">' + item + '</span>' : ''}</td><td class="desc">${desc}${chq ? '<br><span class="muted small">' + escapeHtml(chq) + '</span>' : ''}${e.voided ? ' (ملغي: ' + escapeHtml(e.void_reason || '') + ')' : ''}</td><td class="desc small">${postingsText(e) || '—'}</td><td class="num">${money(e.amount)}</td><td class="num">${money(runMap[e.id])}</td><td>${draftCell}</td></tr>`;
  }).join('')}</table></div>
  <p class="muted small">المسودات قابلة للتعديل قبل ترحيلها (زر «تعديل»). أما القيد المرحّل فلا يُعدَّل مباشرة — «تصحيح» يلغي القيد القديم ويفتح قيدًا جديدًا بنفس بياناته، ويبقى القديم في السجل مشطوبًا.</p>`;
}
// ---------- عدّاد المرفقات المعلّقة في اليومية ----------
// قاعدة ملزمة: العدّاد يساوي عدد الملفات المرفقة فعليًا فقط —
// وهو مشتق دائمًا من طول pendingAttach عبر renderPendingAttach()،
// ولا يُلمس إطلاقًا عند إلغاء نافذة اختيار الملفات، ويُصفَّر عند فتح نموذج قيد جديد.
function pendingAttachLabel(n) {
  if (n <= 0) return '';
  if (n === 1) return 'تم إرفاق صورة واحدة';
  if (n === 2) return 'تم إرفاق صورتين';
  if (n <= 10) return 'تم إرفاق ' + n + ' صور';
  return 'تم إرفاق ' + n + ' صورة';
}
function renderPendingAttach() {
  const list = document.getElementById('j-attach-list');
  if (!list) return;
  list.textContent = '';
  if (!pendingAttach.length) return; // لا شيء مرفق — لا عدّاد ولا نص
  const head = document.createElement('span');
  head.textContent = pendingAttachLabel(pendingAttach.length) + ': ';
  list.appendChild(head);
  pendingAttach.forEach((it, i) => {
    const chip = document.createElement('span');
    chip.className = 'att-chip';
    chip.appendChild(document.createTextNode(it.name + ' '));
    const rm = document.createElement('button');
    rm.type = 'button';
    rm.className = 'att-chip-rm';
    rm.textContent = '✕';
    rm.setAttribute('aria-label', 'حذف ' + it.name);
    rm.addEventListener('click', () => { pendingAttach.splice(i, 1); renderPendingAttach(); });
    chip.appendChild(rm);
    list.appendChild(chip);
  });
  const hint = document.createElement('span');
  hint.textContent = ' (ستُرفع بعد حفظ القيد)';
  list.appendChild(hint);
}
window.onJournalAttachPicked = async function () {
  const inp = document.getElementById('j-attach');
  // إلغاء نافذة الاختيار لا يُطلق حدث change أصلًا؛ وإن وصلت قائمة ملفات
  // فارغة لأي سبب، نخرج فورًا دون لمس العدّاد إطلاقًا.
  if (!inp || !inp.files || !inp.files.length) return;
  const files = Array.from(inp.files);
  inp.value = ''; // يُفرَّغ الحقل فورًا — فلا يحتفظ المتصفح بأي عرض ملفات خاص به
  for (const f of files) {
    try {
      const it = await compressImageFile(f);
      if (it.data.length * 0.75 > 1500000) { uiAlert('الصورة «' + f.name + '» كبيرة جدًا بعد الضغط — جرّب صورة أصغر.'); continue; }
      pendingAttach.push(it); // يُضاف فقط الملف الذي ضُغط ونجح فعليًا
    } catch (e) { uiAlert(e.message); }
  }
  renderPendingAttach(); // العدّاد يُعاد حسابه من القائمة الفعلية بعد كل إضافة
};

// ---------- مرفقات القيود (صور) ----------
// الصورة تُضغط في المتصفح (أقصى ضلع 1200px وجودة JPEG 80%) قبل الرفع،
// حتى تبقى قاعدة البيانات بحجم معقول — والحد الأقصى 1.5 ميجابايت للصورة.
function compressImageFile(file) {
  return new Promise((resolve, reject) => {
    const rd = new FileReader();
    rd.onload = () => {
      const img = new Image();
      img.onload = () => {
        const maxSide = 1200;
        const scale = Math.min(1, maxSide / Math.max(img.width, img.height));
        const w = Math.max(1, Math.round(img.width * scale));
        const h = Math.max(1, Math.round(img.height * scale));
        const cv = document.createElement('canvas');
        cv.width = w; cv.height = h;
        cv.getContext('2d').drawImage(img, 0, 0, w, h);
        cv.toBlob(b => {
          if (!b) return reject(new Error('تعذّر تجهيز الصورة'));
          const r2 = new FileReader();
          r2.onload = () => resolve({ name: file.name, mime: 'image/jpeg', data: String(r2.result).split(',')[1] });
          r2.onerror = () => reject(new Error('تعذّر قراءة الصورة'));
          r2.readAsDataURL(b);
        }, 'image/jpeg', 0.8);
      };
      img.onerror = () => reject(new Error('الملف ليس صورة صالحة'));
      img.src = String(rd.result);
    };
    rd.onerror = () => reject(new Error('تعذّر قراءة الصورة'));
    rd.readAsDataURL(file);
  });
}
let attState = { entryId: null, items: [], idx: 0, blobUrl: null };
window.openAttachments = async function (entryId) {
  attState.entryId = entryId;
  attState.items = [];
  attState.idx = 0;
  try { const r = await api('/api/ledger/' + entryId + '/attachments'); attState.items = r.data || []; }
  catch (e) { uiAlert(e.message); return; }
  document.getElementById('att-viewer').classList.remove('hidden');
  document.getElementById('att-delete-btn').style.display = currentClient && currentClient.canSeeCosts ? '' : 'none';
  await showAttachment(0);
};
async function showAttachment(i) {
  const items = attState.items;
  if (!items.length) {
    document.getElementById('att-img').removeAttribute('src');
    document.getElementById('att-name').textContent = 'لا توجد مرفقات بعد — أرفق صورة من زر «إرفاق صورة جديدة».';
    document.getElementById('att-count').textContent = '';
    document.getElementById('att-download-btn').disabled = true;
    document.getElementById('att-delete-btn').disabled = true;
    return;
  }
  attState.idx = ((i % items.length) + items.length) % items.length;
  const it = items[attState.idx];
  document.getElementById('att-title').textContent = 'مرفقات القيد';
  document.getElementById('att-count').textContent = 'صورة ' + (attState.idx + 1) + ' من ' + items.length;
  document.getElementById('att-name').textContent = it.name + ' — ' + Math.round((it.size || 0) / 1024) + ' كيلوبايت';
  document.getElementById('att-download-btn').disabled = false;
  document.getElementById('att-delete-btn').disabled = false;
  try {
    const r = await fetch(serverUrl() + '/api/attachments/' + it.id, { headers: token() ? { Authorization: 'Bearer ' + token() } : {} });
    const blob = await r.blob();
    if (attState.blobUrl) URL.revokeObjectURL(attState.blobUrl);
    attState.blobUrl = URL.createObjectURL(blob);
    document.getElementById('att-img').src = attState.blobUrl;
  } catch (e) { uiAlert('تعذّر عرض الصورة.'); }
}
window.closeAttachments = async function () {
  document.getElementById('att-viewer').classList.add('hidden');
  if (attState.blobUrl) { URL.revokeObjectURL(attState.blobUrl); attState.blobUrl = null; }
  restoreFocus();
  // تحديث عدّادات المرفقات في الصفوف فقط — دون إعادة بناء نموذج القيد
  // (حتى لا يضيع ما كتبه المستخدم فيه).
  if (currentClientId) {
    try { const c = await api('/api/clients/' + currentClientId); currentClient = c; renderLedgerRows(); } catch (e) {}
  }
};
document.getElementById('att-close-btn').addEventListener('click', closeAttachments);
document.getElementById('att-prev-btn').addEventListener('click', () => showAttachment(attState.idx - 1));
document.getElementById('att-next-btn').addEventListener('click', () => showAttachment(attState.idx + 1));
document.getElementById('att-download-btn').addEventListener('click', () => {
  const it = attState.items[attState.idx];
  if (!it || !attState.blobUrl) return;
  const a = document.createElement('a');
  a.href = attState.blobUrl; a.download = it.name || 'مرفق.jpg';
  a.click();
});
document.getElementById('att-delete-btn').addEventListener('click', async () => {
  const it = attState.items[attState.idx];
  if (!it) return;
  if (!(await uiConfirm('حذف هذه الصورة من القيد؟'))) return;
  try {
    await api('/api/attachments/' + it.id, { method: 'DELETE' });
    attState.items.splice(attState.idx, 1);
    await showAttachment(attState.idx);
  } catch (e) { uiAlert(e.message); }
});
document.getElementById('att-add-input').addEventListener('change', async (e) => {
  const files = Array.from(e.target.files || []);
  e.target.value = '';
  if (!files.length || !attState.entryId) return;
  for (const f of files) {
    try {
      const it = await compressImageFile(f);
      if (it.data.length * 0.75 > 1500000) { uiAlert('الصورة «' + f.name + '» كبيرة جدًا بعد الضغط — جرّب صورة أصغر.'); continue; }
      await api('/api/ledger/' + attState.entryId + '/attachments', { method: 'POST', body: JSON.stringify({ file: it.data, name: it.name, mime: it.mime }) });
    } catch (err) { uiAlert(err.message); }
  }
  try { const r = await api('/api/ledger/' + attState.entryId + '/attachments'); attState.items = r.data || []; await showAttachment(attState.items.length - 1); }
  catch (err) { uiAlert(err.message); }
});
// إلغاء قيد: سبب داخل الصفحة (بدل نافذة النظام — نوافذ النظام كانت تفقد تركيز البرنامج أحيانًا فتتعطل الخانات حتى إعادة التشغيل)
let voidTargetId = null;
window.voidEntry = function (id) {
  voidTargetId = id;
  const box = document.getElementById('void-box');
  const inp = document.getElementById('void-reason');
  if (!box || !inp) return;
  inp.value = '';
  box.classList.remove('hidden');
  inp.focus();
};
window.cancelVoid = function () {
  voidTargetId = null;
  const box = document.getElementById('void-box');
  if (box) box.classList.add('hidden');
};
window.confirmVoid = async function () {
  const reason = (document.getElementById('void-reason')?.value || '').trim();
  if (!reason) { uiAlert('اكتب سبب الإلغاء أولاً'); document.getElementById('void-reason')?.focus(); return; }
  if (!voidTargetId) return;
  await api('/api/ledger/' + voidTargetId + '/void', { method: 'POST', body: JSON.stringify({ reason }) });
  window.cancelVoid();
  await openClient(currentClient.id); await loadClients();
};

// ---------- كشف الحساب المطبوع ----------
const MN = MONTHS_AR;
// ---------- ترويسة المستندات المطبوعة (كشف / فاتورة / إيصال) ----------
// علامة AF PILLARS الصغيرة على الطرف، ثم اسم المكتب كبيرًا بخط كحلي عريض،
// وتحته سطر الشعار ثم سطر التواصل، وخط ذهبي رفيع أسفل الترويسة.
// لا تُستخدم صورة اللوجو الكاملة هنا أبدًا — الاسم نصٌّ نظيف، والعلامة صغيرة ومحكمة.
function officeHeaderHTML(o) {
  const contact = [o.address, o.phone, o.email].filter(Boolean).join(' — ');
  // الترويسة المطبوعة تستخدم علامة المكتب الشفافة المضمّنة دائمًا — صورة
  // مرفوعة من الإعدادات قد تحمل خلفية فتظهر كصندوق في الطباعة.
  const mark = `<img class="hd-mark" src="logo-mark.png" alt="AF PILLARS">`;
  return `<div class="hd">${mark}<div class="hd-text"><h4>${escapeHtml(o.name || 'AF PILLARS')}</h4>`
    + `<div class="hd-sub">${escapeHtml(o.logo_text || 'For Accounting and Auditing')}</div>`
    + (contact ? `<div class="hd-contact">${escapeHtml(contact)}</div>` : '')
    + `</div></div>`;
}
// صندوق بيانات العميل: الاسم فقط — بلا عنوان وبلا بيانات ضريبية/تجارية.
function clientBoxHTML(c) {
  const name = (c.name || '').trim();
  return `<div><b>العميل</b><br>${escapeHtml(name)}</div>`;
}
function paymentBoxHTML(o) {
  const methods = o.payment_methods || '';
  const bank = o.bank_account || '';
  if (!methods && !bank) return '';
  return `<div class="pay"><b>طرق السداد:</b> ${escapeHtml(methods || ('تحويل بنكي: ' + bank))}${methods && bank ? '<br>الحساب البنكي: ' + escapeHtml(bank) : ''}</div>`;
}
function stmtPeriodSelectors() {
  const now = new Date();
  const years = []; for (let y = 2020; y <= now.getFullYear() + 1; y++) years.push(y);
  const yOpts = v => years.map(y => `<option${y === v ? ' selected' : ''}>${y}</option>`).join('');
  const mOpts = v => MN.map((m, i) => `<option value="${i + 1}"${i + 1 === v ? ' selected' : ''}>${m}</option>`).join('');
  const from = stmtState.from ? stmtState.from.slice(0, 7).split('-') : [now.getFullYear(), 1];
  const to = stmtState.to ? stmtState.to.slice(0, 7).split('-') : [now.getFullYear(), now.getMonth() + 1];
  return `<span>من</span><select id="m1">${mOpts(+from[1])}</select><select id="y1">${yOpts(+from[0])}</select>
  <span>إلى</span><select id="m2">${mOpts(+to[1])}</select><select id="y2">${yOpts(+to[0])}</select>
  <button class="btn" onclick="stmtPreset(0)">كل الحساب</button>
  <button class="btn" onclick="stmtPreset(1)">الشهر الحالي</button>
  <button class="btn" onclick="stmtPreset(2)">الشهر الماضي</button>
  <button class="btn" onclick="stmtPreset(3)">آخر 3 شهور</button>
  <button class="btn" onclick="stmtPreset(4)">السنة الحالية</button>`;
}
window.stmtPreset = function (k) {
  const n = new Date(), y = n.getFullYear(), m = n.getMonth() + 1;
  const mk = (yy, mm) => yy + '-' + String(mm).padStart(2, '0');
  const lastDay = (yy, mm) => new Date(yy, mm, 0).getDate();
  if (k === 0) { stmtState.from = ''; stmtState.to = ''; }
  else if (k === 1) { stmtState.from = mk(y, m) + '-01'; stmtState.to = mk(y, m) + '-' + lastDay(y, m); }
  else if (k === 2) { const d = new Date(y, m - 2, 1); stmtState.from = mk(d.getFullYear(), d.getMonth() + 1) + '-01'; stmtState.to = mk(d.getFullYear(), d.getMonth() + 1) + '-' + lastDay(d.getFullYear(), d.getMonth() + 1); }
  else if (k === 3) { const d = new Date(y, m - 3, 1); stmtState.from = mk(d.getFullYear(), d.getMonth() + 1) + '-01'; stmtState.to = mk(y, m) + '-' + lastDay(y, m); }
  else { stmtState.from = y + '-01-01'; stmtState.to = y + '-12-31'; }
  drawStatement();
};
function stmtPeriodFromSelectors() {
  const g = id => +document.getElementById(id).value;
  const y1 = g('y1'), m1 = g('m1'), y2 = g('y2'), m2 = g('m2');
  const mk = (yy, mm) => yy + '-' + String(mm).padStart(2, '0');
  stmtState.from = mk(y1, m1) + '-01';
  stmtState.to = mk(y2, m2) + '-' + new Date(y2, m2, 0).getDate();
  drawStatement();
}
// فاتورة/إيصال لأحدث قيد من صفحة العميل (أحدث قيد محمّل / أحدث دفعة غير ملغاة)
window.printClientInvoice = function () {
  if (!currentClient || !currentClient.ledger) return;
  const e = [...currentClient.ledger].filter(x => !x.voided && x.status !== 'draft' && ['service', 'procedures', 'adjustment'].includes(typeBehaviorOf(x.type)))
    .sort((a, b) => (a.date < b.date ? 1 : -1) || (b.id - a.id))[0];
  if (!e) return uiAlert('لا توجد أتعاب أو إجراءات بعد لإصدار فاتورة لها');
  printDoc('invoice', e.id);
};
window.printClientReceipt = function () {
  if (!currentClient || !currentClient.ledger) return;
  const e = [...currentClient.ledger].filter(x => !x.voided && x.status !== 'draft' && typeBehaviorOf(x.type) === 'payment')
    .sort((a, b) => (a.date < b.date ? 1 : -1) || (b.id - a.id))[0];
  if (!e) return uiAlert('لا توجد دفعات بعد لإصدار إيصال لها');
  printDoc('receipt', e.id);
};
window.openStatement = function () {
  if (!currentClient) return;
  overlayMode = 'statement';
  stmtState = { clientId: currentClient.id, from: '', to: '', number: null };
  document.getElementById('pf').innerHTML = stmtPeriodSelectors();
  ['m1', 'y1', 'm2', 'y2'].forEach(id => document.getElementById(id).addEventListener('change', stmtPeriodFromSelectors));
  drawStatement();
  document.getElementById('ov').style.display = 'block';
};
async function drawStatement() {
  const c = currentClient;
  const q = stmtState.from ? `?from=${stmtState.from}&to=${stmtState.to}` : '';
  const st = await api('/api/clients/' + c.id + '/statement' + q);
  const o = st.office;
  const num = stmtState.number ? `<br>رقم الكشف: ${escapeHtml(stmtState.number)}` : '';
  const numTxt = stmtState.number ? ('رقم الكشف: ' + stmtState.number) : '';
  const el = document.getElementById('stmt');
  el.classList.remove('dash');
  el.classList.remove('stmts');
  el.classList.add('paged');
  const COLS = `<colgroup><col style="width:15%"><col style="width:26%"><col style="width:9%"><col style="width:14%"><col style="width:12%"><col style="width:12%"><col style="width:12%"></colgroup>`; // التاريخ 15% — نص التاريخ «05/12/2026» بعرض 86px لا يتسع في عمود 11% (80px) بخط Plex الأعرض؛ أعمدة المبالغ 12% — أرقام من 7 خانات (مثل 1,465,000) بعرض 74px لا تتسع في عمود 10% (72px)؛ البيان يبقى الأوسع (26%)
  const THEAD = `<thead><tr><th class="dt">التاريخ</th><th>البيان</th><th>القسم</th><th>طريقة الدفع</th><th>مدين</th><th>دائن</th><th>الرصيد</th></tr></thead>`;
  const fullHeader = officeHeaderHTML(o) +
    `<div class="ttl"><span>كشف حساب عميل</span><span>Statement of Account</span></div>
    <div class="meta">
      ${clientBoxHTML(c)}
      <div><b>بيانات الكشف</b><br>تاريخ الإصدار: ${escapeHtml(st.issue_date_display)}<br>الفترة: ${escapeHtml(st.period.label)}${num}</div>
    </div>`;
  const slimHeader = `<div class="hd2"><img src="logo-mark.png" alt="AF PILLARS"><b>AF PILLARS</b><span>كشف حساب عميل — تابع</span><span class="hd2-client">العميل: ${escapeHtml(c.name)}</span></div>`;
  const rowHTML = r => { const disc = typeBehaviorOf(r.type) === 'discount'; const pay = typeBehaviorOf(r.type) === 'payment'; const desc = disc ? escapeHtml(discountLabel(r.discount_percent)) : escapeHtml(r.description); return `<tr><td class="dt">${escapeHtml(r.date_display)}</td><td>${desc}</td><td>${disc ? '—' : escapeHtml(DEPT_SHORT[r.department] || (r.type === 'government_fee' ? 'ضرائب' : 'مراجعة'))}</td><td class="pm">${pay ? escapeHtml(chequeText(r) || r.payment_method_name || '') : ''}</td><td class="mny">${(pay || disc) ? '' : (r.type === 'opening_balance' ? (Number(r.amount) > 0 ? money(r.amount) : '') : money(r.amount))}</td><td class="mny">${(pay || disc) ? money(r.amount) : (r.type === 'opening_balance' && Number(r.amount) < 0 ? money(Math.abs(r.amount)) : '')}</td><td class="mny">${money(r.running)}</td></tr>`; };
  const live = st.entries.filter(r => !r.voided);
  const rows = [`<tr><td></td><td><b>رصيد أول المدة</b></td><td></td><td></td><td></td><td></td><td class="mny">${money(st.opening_balance)}</td></tr>`]
    .concat(live.map(rowHTML));
  if (!live.length) rows.push('<tr><td colspan="7">لا توجد حركات في هذه الفترة.</td></tr>');
  const tfoot = `<tfoot><tr><td></td><td>إجمالي حركة الفترة</td><td></td><td></td><td class="mny">${money(st.totals.charged)}</td><td class="mny">${money((st.totals.payments || 0) + (st.totals.discounts || 0))}</td><td></td></tr></tfoot>`;
  const footHTML = `<div class="foot"><div class="tot"><span>${st.balance >= 0 ? 'الرصيد المستحق في نهاية الفترة' : 'رصيد دائن لصالح العميل'}</span><span>${money(Math.abs(st.balance))} ج.م</span></div>
    ${tqline(st.balance)}</div>
    <div class="sig"><div>المحاسب</div><div>ختم المكتب</div></div>`;
  // تقسيم الصفوف على صفحات بقياس فعلي في صندوق مخفي بنفس مقاسات الطباعة،
  // فيدخل كل صف كاملًا في صفحة واحدة ولا ينقطع قيد أبدًا — ويُحجز في القياس
  // مكان سطر ترقيم الصفحات أيضًا حتى لا يُقصّ في الصفحات الممتلئة.
  const m = document.createElement('div');
  m.className = 'pg-measure';
  document.body.appendChild(m);
  const pgnoProbe = `<div class="pgno"><span>AF PILLARS</span><span>صفحة 1 من 1</span><span>${escapeHtml(numTxt)}</span></div>`;
  const fit = (header, list, withFoot) => {
    m.innerHTML = header + `<table>${COLS}${THEAD}<tbody></tbody>${withFoot ? tfoot : ''}</table>` + (withFoot ? footHTML : '') + pgnoProbe;
    const tb = m.querySelector('tbody');
    let n = 0;
    for (const r of list) {
      tb.insertAdjacentHTML('beforeend', r);
      if (m.scrollHeight > m.clientHeight) { tb.lastElementChild.remove(); break; }
      n++;
    }
    return n;
  };
  const pages = [];
  let rest = rows.slice();
  let guard = 0;
  while (rest.length && guard++ < 200) {
    const header = pages.length === 0 ? fullHeader : slimHeader;
    const fitPlain = fit(header, rest, false);
    if (rest.length <= fitPlain) {
      const fitFoot = fit(header, rest, true);
      if (rest.length <= fitFoot) { pages.push({ rows: rest, last: true }); break; }
      let take = rest.length - 1;
      if (take < 1) { pages.push({ rows: rest, last: true }); break; }
      pages.push({ rows: rest.slice(0, take), last: false });
      rest = rest.slice(take);
    } else {
      const take = Math.max(1, fitPlain);
      pages.push({ rows: rest.slice(0, take), last: false });
      rest = rest.slice(take);
    }
  }
  m.remove();
  el.innerHTML = pages.map((p, i) => {
    const pgno = `<div class="pgno"><span>AF PILLARS</span><span>صفحة ${i + 1} من ${pages.length}</span><span>${escapeHtml(numTxt)}</span></div>`;
    return `<div class="pg${p.last ? ' last' : ''}">${i === 0 ? fullHeader : slimHeader}<table>${COLS}${THEAD}<tbody>${p.rows.join('')}</tbody>${p.last ? tfoot : ''}</table>${p.last ? footHTML : ''}${pgno}</div>`;
  }).join('');
}
window.closeOverlay = function () { document.getElementById('ov').style.display = 'none'; restoreFocus(); };
// إغلاق نافذة الكشف بزر الهروب أو بالضغط على الخلفية الداكنة — حتى لا تبقى طبقة شفافة تحجب الخانات
// (إن كانت معاينة الطباعة مفتوحة، يغلقها الهروب أولًا)
document.addEventListener('keydown', e => {
  if (e.key !== 'Escape') return;
  const msgModal = document.getElementById('msg-modal');
  if (msgModal && !msgModal.classList.contains('hidden')) { document.getElementById('msg-cancel-btn').click(); return; }
  const att = document.getElementById('att-viewer');
  if (att && !att.classList.contains('hidden')) { closeAttachments(); return; }
  if (document.getElementById('pv').classList.contains('open')) { closePrintPreview(); return; }
  window.closeOverlay();
});
document.getElementById('ov').addEventListener('click', e => { if (e.target && e.target.id === 'ov') window.closeOverlay(); });
// زر الطباعة في شريط الكشف: يُصدر رقمًا متسلسلًا أولًا (إن لم يُصدر)،
// ثم يفتح معاينة الطباعة داخل البرنامج بدل نافذة النظام التي لا تعرض معاينة
// (للفاتورة/الإيصال الرقم مُصدر بالفعل قبل العرض، فيفتح المعاينة مباشرة)
document.getElementById('stmt-print-btn').addEventListener('click', async () => {
  if (overlayMode === 'statement' && stmtState.clientId && !stmtState.number) {
    try {
      const r = await api('/api/clients/' + stmtState.clientId + '/statements/issue', { method: 'POST', body: JSON.stringify({ from: stmtState.from || null, to: stmtState.to || null }) });
      stmtState.number = r.number;
      await drawStatement();
    } catch (e) { uiAlert('تعذر إصدار رقم الكشف: ' + e.message); return; }
  }
  openPrintPreview();
});

// ---------- معاينة الطباعة داخل البرنامج ----------
// توليد PDF من الكشف/المستند الظاهر الآن وعرضه داخل البرنامج كما سيخرج
// تمامًا، مع طباعة صامتة للطابعة المختارة أو حفظ PDF — بلا نافذة نظام.
function previewFileName() {
  const ttl = (document.querySelector('#stmt .ttl span') || {}).textContent || 'مستند';
  const num = overlayMode === 'dashboard' ? '' : ((stmtState && stmtState.number) || '');
  const name = (overlayMode === 'dashboard' || overlayMode === 'statements') ? '' : ((currentClient && currentClient.name) || '');
  return [ttl, name, num, todayISO()].filter(Boolean).join(' - ').replace(/[\\/:*?"<>|]/g, '') + '.pdf';
}
async function openPrintPreview() {
  const btn = document.getElementById('stmt-print-btn');
  
  if (!window.desktopBridge || !window.desktopBridge.printPreview) { window.print(); return; }
  const msg = document.getElementById('pv-msg');
  msg.textContent = ''; msg.className = '';
  btn.disabled = true;
  try {
    const r = await window.desktopBridge.printPreview();
    if (!r || !r.ok) { uiAlert('تعذّر تجهيز المعاينة: ' + ((r && r.error) || 'خطأ غير معروف')); return; }
    document.getElementById('pv-title').textContent = 'معاينة — ' + ((document.querySelector('#stmt .ttl span') || {}).textContent || 'مستند');
    const sel = document.getElementById('pv-printer');
    sel.innerHTML = '';
    let printers = [];
    try { const pr = await window.desktopBridge.printPrinters(); printers = (pr && pr.printers) || []; } catch (e) {}
    if (printers.length) {
      printers.forEach(p => { const o = document.createElement('option'); o.value = p.name; o.textContent = p.name + (p.isDefault ? ' (افتراضية)' : ''); if (p.isDefault) o.selected = true; sel.appendChild(o); });
      sel.disabled = false;
      document.getElementById('pv-print-btn').disabled = false;
    } else {
      const o = document.createElement('option'); o.textContent = 'لا توجد طابعة متصلة'; sel.appendChild(o);
      sel.disabled = true;
      document.getElementById('pv-print-btn').disabled = true;
    }
    
    
    
    
    const pv = document.getElementById('pv');
    pv.style.display = '';
    pv.classList.add('open');
    const pdfUrl = r.url + (r.url.includes('?') ? '&' : '?') + 'v=' + Date.now();
    requestAnimationFrame(() => {
      const old = document.getElementById('pv-pdf');
      const pdf = document.createElement('embed');
      pdf.id = 'pv-pdf'; pdf.type = 'application/pdf';
      old.replaceWith(pdf);
      pdf.src = pdfUrl;
    });
  } finally { btn.disabled = false; }
}
function closePrintPreview() { const pv = document.getElementById('pv'); pv.classList.remove('open'); pv.style.display = 'none'; restoreFocus(); }
document.getElementById('pv-close-btn').addEventListener('click', closePrintPreview);
document.getElementById('pv-print-btn').addEventListener('click', async () => {
  const msg = document.getElementById('pv-msg');
  const btn = document.getElementById('pv-print-btn');
  msg.textContent = 'جارٍ الإرسال إلى الطابعة…'; msg.className = '';
  btn.disabled = true;
  try {
    const sel = document.getElementById('pv-printer');
    const r = await window.desktopBridge.printPrint(sel.disabled ? '' : sel.value);
    if (r && r.ok) { msg.textContent = 'تم إرسال المستند إلى الطابعة.'; msg.className = 'ok'; setTimeout(closePrintPreview, 1200); }
    else { msg.textContent = 'تعذّرت الطباعة — جرّب حفظ PDF وطباعته من جهازك.'; msg.className = ''; }
  } finally { btn.disabled = false; }
});
document.getElementById('pv-save-btn').addEventListener('click', async () => {
  const msg = document.getElementById('pv-msg');
  const r = await window.desktopBridge.printSave(previewFileName());
  if (r && r.ok) { msg.textContent = 'تم حفظ الملف.'; msg.className = 'ok'; }
  else if (r && r.canceled) {  }
  else { msg.textContent = 'تعذّر حفظ الملف: ' + ((r && r.error) || 'خطأ غير معروف'); msg.className = ''; }
});


window.printDoc = async function (kind, entryId) {
  if (!currentClient) return;
  const entry = currentClient.ledger.find(r => r.id === entryId);
  if (!entry) return;
  
  if (entry.voided) { uiAlert('هذا القيد ملغي ولا يمكن إصدار مستند له'); return; }
  if (typeBehaviorOf(entry.type) === 'discount') { uiAlert('لا يمكن إصدار فاتورة أو إيصال لقيد خصم'); return; }
  const c = currentClient;
  const doc = await api('/api/documents/issue', { method: 'POST', body: JSON.stringify({ kind, ledger_id: entryId }) });
  overlayMode = 'doc';
  const o = settingsCache || await api('/api/settings');
  const isReceipt = kind === 'receipt';
  const title = isReceipt ? 'إيصال استلام مبلغ' : 'فاتورة خدمات / مطالبة بالأتعاب';
  const titleEn = isReceipt ? 'Receipt' : 'Invoice';
  document.getElementById('pf').innerHTML = '';
  const el = document.getElementById('stmt');
  el.classList.remove('dash');
  el.classList.remove('stmts');
  el.classList.add('paged');
  el.innerHTML = `<div class="pg last">${officeHeaderHTML(o)}
    <div class="ttl"><span>${title}</span><span>${titleEn}</span></div>
    <div class="meta">
      ${clientBoxHTML(c)}
      <div><b>بيانات المستند</b><br>التاريخ: ${fmt(entry.date)}<br>رقم المستند: ${escapeHtml(doc.number)}<br>تاريخ الطباعة: ${fmt(todayISO())}${isReceipt ? '<br>طريقة الدفع: ' + escapeHtml(chequeText(entry) || entry.payment_method_name || '') : ''}</div>
    </div>
    <table><colgroup><col style="width:58%"><col style="width:20%"><col style="width:22%"></colgroup>
    <thead><tr><th>البيان</th><th>النوع</th><th>${isReceipt ? 'المبلغ المستلم' : 'المبلغ'}</th></tr></thead>
    <tbody><tr><td>${escapeHtml(entry.description)}</td><td>${escapeHtml(TYPE_LABEL[entry.type] || entry.type)}</td><td class="mny">${money(entry.amount)}</td></tr></tbody></table>
    <div class="foot"><div class="tot"><span>${isReceipt ? 'إجمالي المستلم' : 'الإجمالي المستحق'}</span><span>${money(entry.amount)} ج.م</span></div>
    ${tqline(entry.amount)}
    <p style="margin-top:12px">إجمالي رصيد العميل المتبقي حتى تاريخه: <b>${money(c.balance)} ج.م</b></p>
    ${isReceipt ? '' : paymentBoxHTML(o)}</div>
    <div class="sig"><div>المحاسب</div><div>ختم المكتب</div></div>
    <div class="pgno"><span>AF PILLARS</span><span>صفحة 1 من 1</span><span>رقم المستند: ${escapeHtml(doc.number)}</span></div></div>`;
  document.getElementById('ov').style.display = 'block';
};





function svgMonthlyChart(months, opts) {
  const interactive = !!(opts && opts.interactive);
  const single = !!(opts && opts.context === 'treasury');
  const data = (months || []).map(m => ({ label: m.label, charged: Number(m.charged) || 0, collected: Number(m.collected) || 0 }));
  if (!data.length) return '<p class="muted">لا توجد بيانات بعد.</p>';
  const W = 720, H = 250, base = 200, top = 20, x0 = 96, x1 = W - 16;
  const max = niceCeil(Math.max(1, ...data.map(m => Math.max(m.charged, m.collected))));
  const px0 = x0 + 16; 
  const gw = (x1 - px0) / data.length, bw = Math.max(8, Math.min(30, (gw - 10) / 2)), gap = 4;
  const showValues = data.length <= 6; 
  let grid = '';
  for (let f = 0; f <= 4; f++) {
    const y = base - Math.round((f / 4) * (base - top));
    grid += `<line x1="${x0}" y1="${y}" x2="${x1}" y2="${y}" style="stroke:var(--bd)" stroke-width="1"/>`
      + `<text x="${x0 - 6}" y="${y + 4}" font-size="10" text-anchor="end" style="fill:var(--mt)">${money(Math.round(max * f / 4))}</text>`;
  }
  let bars = '';
  data.forEach((m, i) => {
    const cx = px0 + i * gw + gw / 2;
    const hc = Math.max(m.charged > 0 ? 3 : 0, Math.round((m.charged / max) * (base - top)));
    const hp = Math.max(m.collected > 0 ? 3 : 0, Math.round((m.collected / max) * (base - top)));
    bars += (single ? '' : `<rect x="${cx - bw - gap / 2}" y="${base - hc}" width="${bw}" height="${hc}" style="fill:var(--ac-tx)">${interactive ? '' : `<title>مستحق ${money(m.charged)} ج.م</title>`}</rect>`)
      + `<rect x="${single ? cx - bw / 2 : cx + gap / 2}" y="${base - hp}" width="${bw}" height="${hp}" style="fill:var(--ok)">${interactive ? '' : `<title>محصّل ${money(m.collected)} ج.م</title>`}</rect>`
      + (showValues && !single && m.charged > 0 ? `<text x="${cx - bw / 2 - gap / 2}" y="${base - hc - 5}" font-size="10" text-anchor="middle" style="fill:var(--ac-tx)">${money(m.charged)}</text>` : '')
      + (showValues && m.collected > 0 ? `<text x="${single ? cx : cx + bw / 2 + gap / 2}" y="${Math.max(9, base - hp - 5 - (!single && Math.abs(hc - hp) < 14 ? 13 : 0))}" font-size="10" text-anchor="middle" style="fill:var(--ok)">${money(m.collected)}</text>` : '')
      + `<text x="${cx}" y="${base + 18}" font-size="11" text-anchor="middle" style="fill:var(--mt)">${escapeHtml(m.label)}</text>`
      + (interactive ? `<rect class="chart-hit" x="${px0 + i * gw}" y="${top}" width="${gw}" height="${base - top}" tabindex="0" role="button" data-drill="month" data-drill-id="${escapeHtml(m.label)}" data-tip="${escapeHtml(m.label)} — ${single ? `محصّل ${money(m.collected)} ج.م` : `مستحق ${money(m.charged)} ج.م — محصّل ${money(m.collected)} ج.م`} — اضغط لفتح اليومية لهذا الشهر" aria-label="شهر ${escapeHtml(m.label)}: ${single ? `محصّل ${money(m.collected)} جنيه` : `مستحق ${money(m.charged)} جنيه، محصّل ${money(m.collected)} جنيه`}. فتح اليومية لهذا الشهر"></rect>` : '');
  });
  return `<svg viewBox="0 0 ${W} ${H}" style="width:100%;max-width:720px" class="${opts && opts.animate ? 'chart-in' : ''}" role="${interactive ? 'group' : 'img'}" aria-label="${single ? 'التحصيلات الشهرية' : 'المستحق مقابل المحصّل شهريًا'}">
    ${grid}<line x1="${x0}" y1="${base}" x2="${x1}" y2="${base}" style="stroke:var(--bd)" stroke-width="1"/>${bars}</svg>`;
}
function svgDonut(items, opts) {
  const interactive = !!(opts && opts.interactive);
  const total = items.reduce((s, x) => s + (x.value || 0), 0);
  const C = 2 * Math.PI * 80;
  let offset = 0;
  const segs = total > 0 ? items.map(x => {
    const len = (x.value / total) * C;
    const share = total ? Math.round(x.value / total * 100) : 0;
    const s = `<circle cx="110" cy="110" r="80" fill="none" style="stroke:${x.color}" stroke-width="34" stroke-dasharray="${Math.max(len - 1, 0)} ${C}" stroke-dashoffset="${-offset}" transform="rotate(-90 110 110)"${interactive && x.value > 0 && x.dept ? ` class="donut-seg" data-drill="dept" data-drill-id="${escapeHtml(x.dept)}" data-tip="${escapeHtml(x.label)} — إيراد ${money(x.value)} ج.م (${share}%) — اضغط لعرض ربحية القسم"` : ''}>${interactive ? '' : `<title>${escapeHtml(x.label)}: ${money(x.value)} ج.م</title>`}</circle>`;
    offset += len;
    return s;
  }).join('') : '';
  const legend = items.map(x => {
    const share = total ? Math.round(x.value / total * 100) : 0;
    const inner = `<span><span style="display:inline-block;width:12px;height:12px;background:${x.color};border-radius:2px"></span> ${escapeHtml(x.label)}</span><b>${money(x.value)}${total ? ` (${share}%)` : ''}</b>`;
    return interactive && x.dept
      ? `<div class="row-between donut-legend" tabindex="0" role="button" data-drill="dept" data-drill-id="${escapeHtml(x.dept)}" data-tip="${escapeHtml(x.label)} — إيراد ${money(x.value)} ج.م (${share}%) — اضغط لعرض ربحية القسم" aria-label="${escapeHtml(x.label)}: إيراد ${money(x.value)} جنيه (${share}%). عرض ربحية القسم">${inner}</div>`
      : `<div class="row-between" style="margin:4px 0">${inner}</div>`;
  }).join('');
  return `<div style="display:flex;gap:16px;align-items:center;flex-wrap:wrap">
    <svg viewBox="0 0 220 220" style="width:200px;flex:none" class="${opts && opts.animate ? 'chart-in' : ''}" role="${interactive ? 'group' : 'img'}" aria-label="الإيراد حسب القسم">
      <circle cx="110" cy="110" r="80" fill="none" style="stroke:var(--row)" stroke-width="34"/>${segs}
      <text x="110" y="105" font-size="13" text-anchor="middle" style="fill:var(--mt)">إجمالي الإيراد</text>
      <text x="110" y="128" font-size="17" font-weight="700" text-anchor="middle" style="fill:var(--tx)">${money(total)}</text>
    </svg><div style="flex:1;min-width:180px">${legend || '<p class="muted">لا توجد بيانات بعد.</p>'}</div></div>`;
}




function topServicesHTML(list, opts) {
  const interactive = !!(opts && opts.interactive);
  if (!list || !list.length) return '<p class="muted">لا توجد خدمات مطلوبة بعد.</p>';
  const max = Math.max(1, ...list.map(x => Number(x.times) || 0));
  return `<div class="top-svc">${list.map((x, i) => {
    const times = Number(x.times) || 0;
    const w = Math.max(times / max * 100, 2);
    const label = times === 1 ? 'مرة واحدة' : times + ' مرات';
    return `<div class="ts-row"${interactive ? ` data-tip="${escapeHtml(x.name)} — ${label}${x.revenue != null ? ` — إيراد الفترة ${money(x.revenue)} ج.م` : ''}"` : ''}><span class="ts-rank">${i + 1}</span><span class="ts-name">${escapeHtml(x.name)}</span><span class="ts-bar"><span style="width:${w}%"></span></span><b class="ts-count">${label}</b></div>`;
  }).join('')}</div>`;
}



let dashAlerts = null;
let dashAnalysis = null;
async function loadDashboard() {
  const seq = ++loadSeq.dashboard;
  const animate = animateNext.dashboard; animateNext.dashboard = false;
  
  const r = periodRange();
  const q = (r.from || r.to) ? `?from=${r.from || ''}&to=${r.to || ''}` : '';
  let d;
  try { d = await api('/api/dashboard' + q); }
  catch (e) { document.getElementById('dashboard-content').innerHTML = '<p class="error">' + escapeHtml(e.message) + '</p>'; return; }
  dashData = d;
  try { dashAlerts = await api('/api/alerts'); } catch (e) { dashAlerts = null; }
  try { dashAnalysis = await api('/api/analysis'); } catch (e) { dashAnalysis = null; }
  if (seq !== loadSeq.dashboard) return;
  const a = d.aging_total || [0, 0, 0, 0];
  const deptItems = (d.by_department || []).map((x, i) => ({ label: x.label, value: x.revenue, dept: x.department, color: ['var(--dept1)', 'var(--dept2)', 'var(--dept3)', 'var(--dept4)'][i % 4] }));
  const maxPm = Math.max(1, ...(d.by_payment_method || []).map(x => x.collected));
  const prof = d.profitability || null;
  const deptProf = d.department_profitability || d.by_department || [];
  const chq = d.cheque_followup || null;
  const tm = d.treasury_monthly || null;
  document.getElementById('dashboard-content').innerHTML = `
  <div class="row-between"><h2>لوحة المدير</h2><span class="muted small">${fmt(todayISO())}</span><div class="row" style="margin:0"><button class="btn" onclick="openDashPrint()">طباعة تقرير لوحة المدير</button></div></div>
  ${d.overdue.length ? `<div class="alert"><b>تنبيه متأخرات:</b> ${d.overdue_count} عميل لديهم مبالغ متأخرة أكثر من 30 يومًا:<ul style="margin:6px 0 0;padding-inline-start:18px">${d.overdue.map(o => `<li><button type="button" class="overdue-btn" data-drill="client" data-drill-id="${o.id}" data-tip="${escapeHtml(o.name)} — متأخر ${money(o.overdue31 + o.overdue60)} ج.م — اضغط لفتح حساب العميل">${escapeHtml(o.name)} — ${money(o.overdue31 + o.overdue60)} ج.م</button></li>`).join('')}</ul></div>` : '<p class="pos">✓ لا توجد متأخرات أكثر من 30 يومًا.</p>'}
  <div class="stats">
    <div class="stat main"><small>إجمالي المستحق عند العملاء</small>${cuHTML('mgr.kpi.remaining', d.remaining, { cls: 'neg' })}</div>
    <div class="stat"><small>إجمالي المستحقات</small>${cuHTML('mgr.kpi.dues', d.dues)}</div>
    <div class="stat"><small>إجمالي المحصّل</small>${cuHTML('mgr.kpi.collected', d.collected, { cls: 'pos' })}</div>
    ${(d.discounts || 0) > 0 ? `<div class="stat"><small>إجمالي الخصومات</small>${cuHTML('mgr.kpi.discounts', d.discounts)}</div>` : ''}
    <div class="stat"><small>صافي الربح</small>${cuHTML('mgr.kpi.net', d.net_profit)}</div>
    <div class="stat"><small>عدد العملاء</small>${cuHTML('mgr.kpi.clients', d.clients_count, { fmt: 'int' })}</div>
  </div>
  ${agingHTML(a, null, { animate, ns: 'mgr' })}
  ${prof ? `<h3>بطاقة الربحية</h3>
  <div class="prof-flow">
    <div class="prof-step"><small>الإيراد</small>${cuHTML('mgr.prof.revenue', prof.revenue)}</div><span class="prof-op">−</span>
    <div class="prof-step"><small>التكلفة الفعلية</small>${cuHTML('mgr.prof.cost', prof.actual_cost)}</div><span class="prof-op">=</span>
    <div class="prof-step"><small>مجمل الربح</small>${cuHTML('mgr.prof.gross', prof.gross_profit)}</div><span class="prof-op">−</span>
    <div class="prof-step"><small>مصروفات المكتب</small>${cuHTML('mgr.prof.office', prof.office_expenses)}</div><span class="prof-op">=</span>
    <div class="prof-step main"><small>صافي الربح</small>${cuHTML('mgr.prof.net', prof.net_profit)}</div>
  </div>
  <p class="muted small">التكلفة الفعلية فقط هي المخصومة — التكلفة التقديرية للأتعاب مسجلة ولا تُخصم.</p>` : ''}
  <h3>ربحية الأقسام</h3>
  ${deptProf.length ? `<div class="tw"><table><tr><th>القسم</th><th>الإيراد</th><th>التكلفة المباشرة</th><th>خصومات / تسويات</th><th>مجمل الربح</th></tr>
  ${deptProf.map(x => `<tr data-flash data-department="${escapeHtml(x.department || '')}"><td>${escapeHtml(x.label || DEPT_LABEL[x.department] || x.department)}</td><td>${money(x.revenue)}</td><td>${money(x.direct_cost ?? x.cost_total ?? 0)}</td><td>${money(x.discounts_adjustments ?? 0)}</td><td><b>${money(x.gross_profit ?? x.profit ?? 0)}</b></td></tr>`).join('')}</table></div>
  <p class="muted small">مصروفات المكتب العامة غير موزعة على الأقسام — تُخصم من مجمل الربح للوصول إلى صافي الربح.</p>` : '<p class="muted">لا توجد بيانات أقسام بعد.</p>'}
  ${chq ? `<h3>متابعة الشيكات</h3>
  <div class="grid2">
    <div><h4 style="margin:0 0 6px">شيكات واردة تحت التحصيل (${(chq.under_collection || []).length})</h4>
      ${(chq.under_collection || []).length ? (chq.under_collection || []).map(c => `<button type="button" class="cheque-drill" data-drill="cheque" data-drill-id="${c.id}" data-tip="شيك ${escapeHtml(c.number || '')} — ${money(c.amount)} ج.م تحت التحصيل — اضغط لعرضه في الخزينة"><span>${escapeHtml(c.client_name || c.payee || '')} — شيك ${escapeHtml(c.number || '')} — ${escapeHtml(c.bank || '')} — استحقاق ${fmt(c.due_date)}</span><b>${money(c.amount)}</b></button>`).join('') : '<p class="muted small">لا توجد شيكات تحت التحصيل.</p>'}</div>
    <div><h4 style="margin:0 0 6px">شيكات صادرة (${(chq.issued || []).length})</h4>
      ${(chq.issued || []).length ? (chq.issued || []).map(c => `<button type="button" class="cheque-drill" data-drill="cheque" data-drill-id="${c.id}" data-tip="شيك ${escapeHtml(c.number || '')} — ${money(c.amount)} ج.م صادر — اضغط لعرضه في الخزينة"><span>${escapeHtml(c.payee || c.client_name || '')} — شيك ${escapeHtml(c.number || '')} — ${escapeHtml(c.bank || '')} — استحقاق ${fmt(c.due_date)}</span><b>${money(c.amount)}</b></button>`).join('') : '<p class="muted small">لا توجد شيكات صادرة.</p>'}</div>
  </div>` : ''}
  ${tm ? `<h3>الخزينة الشهرية — دخول / خروج لكل طريقة</h3>
  <div class="tw"><table><tr><th>الشهر</th>${(tm[0] ? tm[0].per : []).map(p => `<th>${escapeHtml(p.name)}</th>`).join('')}</tr>
  ${tm.map(m => `<tr><td>${escapeHtml(m.label)}</td>${m.per.map(p => `<td><div><span class="pos">وارد ${money(p.in)}</span></div><div><span class="neg">صادر ${money(p.out)}</span></div></td>`).join('')}</tr>`).join('')}</table></div>` : ''}
  ${(d.by_payment_method || []).length ? `<h3>ملخص الخزينة</h3>
  <div class="tw"><table><tr><th>طريقة الدفع</th><th>الرصيد الافتتاحي</th><th>المحصّل عليها</th><th>المدفوع منها</th><th>الرصيد الحالي</th></tr>
  ${d.by_payment_method.map(m => { const paidOut = m.paid_out != null ? Number(m.paid_out) : Math.round(((Number(m.opening_balance) || 0) + (Number(m.collected) || 0) - (Number(m.balance) || 0)) * 100) / 100; return `<tr><td>${escapeHtml(m.name)}</td><td>${money(m.opening_balance)}</td><td class="pos">${money(m.collected)}</td><td class="neg">${money(paidOut)}</td><td><b>${money(m.balance)}</b></td></tr>`; }).join('')}</table></div>` : ''}
  ${dashAlerts || dashAnalysis ? `<h3>مركز التنبيهات وتحليل البيانات</h3>
  <div class="grid2">
    <div>${renderAlertsHTML(dashAlerts, { interactive: true })}${renderAnalysisActionsHTML(dashAnalysis)}</div>
    <div>${renderAnalysisHTML(dashAnalysis, { animate })}</div>
  </div>` : ''}
  <h3>أكثر الخدمات طلبًا</h3>
  ${topServicesHTML(d.top_services || [], { interactive: true })}
  <h3>المستحق مقابل المحصل</h3>
  ${svgMonthlyChart(d.months || [], { interactive: true, animate })}
  <p class="muted small"><span style="color:var(--ac-tx)">■</span> كحلي = مستحق على العملاء &nbsp; <span style="color:var(--ok)">■</span> أخضر = محصّل</p>
  <div class="grid2">
    <div><h3>الإيراد حسب القسم</h3>${svgDonut(deptItems, { interactive: true, animate })}</div>
    <div><h3>التحصيلات حسب طريقة الدفع</h3>
      ${(d.by_payment_method || []).length ? d.by_payment_method.map(x => `<div class="drill-block" tabindex="0" role="button" data-drill="method" data-drill-id="${x.id}" data-tip="${escapeHtml(x.name)} — محصّل منذ البداية ${money(x.collected)} ج.م — الرصيد الحالي ${money(x.balance)} ج.م — اضغط لعرضها في الخزينة" aria-label="${escapeHtml(x.name)}: محصّل منذ البداية ${money(x.collected)} جنيه، الرصيد الحالي ${money(x.balance)} جنيه. عرض في الخزينة"><div class="row-between"><span>${escapeHtml(x.name)}</span><b>${money(x.collected)} ج.م</b></div><div class="bar1" style="width:${Math.max(x.collected / maxPm * 100, 2)}%;background:var(--ok)"></div><div class="small muted">الرصيد الحالي: ${money(x.balance)} ج.م (افتتاحي ${money(x.opening_balance)})</div></div>`).join('') : '<p class="muted">لا توجد تحصيلات بعد.</p>'}
    </div>
  </div>
  <div><h3>أكبر الأرصدة المستحقة</h3>${d.top_debts.length ? d.top_debts.map(x => { const mx = Math.max(1, d.top_debts[0].balance); return `<div class="drill-block" tabindex="0" role="button" data-drill="client" data-drill-id="${x.id}" data-tip="${escapeHtml(x.name)} — الرصيد الحالي ${money(x.balance)} ج.م — اضغط لفتح حساب العميل" aria-label="${escapeHtml(x.name)}: الرصيد الحالي ${money(x.balance)} جنيه. فتح حساب العميل"><div class="row-between"><span>${escapeHtml(x.name)}</span><b>${money(x.balance)}</b></div><div class="bar1" style="width:${Math.max(x.balance / mx * 100, 2)}%"></div></div>`; }).join('') : '<p class="muted">لا توجد مديونيات.</p>'}</div>
  <h3>أحدث الحركات</h3>
  <div class="tw"><table><tr><th>التاريخ</th><th>العميل</th><th>النوع</th><th>البيان</th><th>المبلغ</th></tr>
  ${d.recent.map(r => `<tr><td>${fmt(r.date)}</td><td>${escapeHtml(r.client_name)}</td><td>${escapeHtml(TYPE_LABEL[r.type] || r.type)}</td><td class="desc">${escapeHtml(r.description)}</td><td>${money(r.amount)}</td></tr>`).join('') || '<tr><td colspan="5" class="muted">لا توجد حركات بعد.</td></tr>'}</table></div>`;
  const dashEl = document.getElementById('dashboard-content');
  runCountUps(dashEl, animate);
  if (animate) animateBars(dashEl);
  consumePendingFlash();
}

async function loadAlertsPage() {
  const el = document.getElementById('alerts-content');
  if (!el) return;
  el.innerHTML = '<h2>التنبيهات</h2><p class="muted">جارٍ التحميل…</p>';
  let alerts = null, analysis = null;
  try { alerts = await api('/api/alerts'); } catch (e) { alerts = null; }
  try { analysis = await api('/api/analysis'); } catch (e) { analysis = null; }
  el.innerHTML = '<h2>التنبيهات</h2>'
    + ((alerts || analysis) ? `<div class="grid2"><div>${renderAlertsHTML(alerts, { interactive: true })}</div><div>${renderAnalysisHTML(analysis)}</div></div>${renderAnalysisActionsHTML(analysis)}` : '<p class="muted">لا توجد تنبيهات حاليًا.</p>');
}
const ALERT_SEV = { high: ['b-bad', 'عاجل'], medium: ['b-wn', 'متوسط'], low: ['b-ok', 'عادي'] };
function renderAlertsHTML(alerts, opts) {
  const interactive = !!(opts && opts.interactive);
  if (!alerts) return '';
  const list = alerts.alerts || alerts.rows || (Array.isArray(alerts) ? alerts : []);
  if (!list.length) return '<p class="pos">✓ لا توجد تنبيهات حاليًا.</p>';
  return '<h4 style="margin:0 0 6px">التنبيهات</h4>' + list.map(a => {
    const sev = ALERT_SEV[a.severity] || ALERT_SEV.low;
    const inner = `<span class="bd ${sev[0]}">${sev[1]}</span><div><b>${escapeHtml(a.title)}</b><br><span class="muted small">${escapeHtml(a.detail || '')}</span></div>`;
    if (interactive && a.link && a.link.type) {
      return `<button type="button" class="alert-item alert-btn" data-drill="alert" data-link-type="${escapeHtml(a.link.type)}" data-drill-id="${a.link.id != null ? a.link.id : ''}">${inner}</button>`;
    }
    return `<div class="alert-item">${inner}</div>`;
  }).join('');
}
function renderAnalysisHTML(analysis, opts) {
  const animate = !!(opts && opts.animate);
  if (!analysis) return '';
  const indicators = analysis.indicators || [];
  const cards = analysis.cards || [];
  let html = '';
  if (indicators.length) html += '<h4 style="margin:0 0 6px">مؤشرات</h4><div class="stats">' + indicators.map((i, ix) => `<div class="stat"><small>${escapeHtml(i.label)}</small>${i.value == null ? '<b>—</b>' : animate ? cuHTML('mgr.ind.' + ix, i.value, { suffix: i.unit === '%' ? '%' : (i.unit || '') }) : `<b>${money(i.value) + (i.unit === '%' ? '%' : i.unit ? ' ' + escapeHtml(i.unit) : '')}</b>`}${i.note ? `<small>${escapeHtml(i.note)}</small>` : ''}</div>`).join('') + '</div>';
  if (cards.length) html += '<h4 style="margin:10px 0 6px">تحليل البيانات</h4>' + cards.map(c => {
    const nums = (c.numbers || []).map(n => `<div class="row-between"><span>${escapeHtml(n.label || n.key || '')}</span><b>${n.value == null ? '—' : typeof n.value === 'number' ? money(n.value) + (n.unit ? ' ' + escapeHtml(n.unit) : '') : escapeHtml(String(n.value))}</b></div>`).join('');
    return `<div class="analysis-card"><b>${escapeHtml(c.title)}</b>${nums}${c.action ? `<p class="muted small" style="margin:6px 0 0">الإجراء المقترح: ${escapeHtml(c.action)}</p>` : ''}</div>`;
  }).join('');
  return html;
}
function renderAnalysisActionsHTML(analysis) {
  if (!analysis || !(analysis.actions || []).length) return '';
  const acts = [...analysis.actions].sort((a, b) => (a.rank || 99) - (b.rank || 99));
  return '<h4 style="margin:12px 0 6px">ما الذي يجب فعله؟</h4><ol class="actions-list">' + acts.map(a => `<li><b>${escapeHtml(a.text)}</b>${a.impact ? ` <span class="muted small">— ${escapeHtml(a.impact)}</span>` : ''}</li>`).join('') + '</ol>';
}




window.openDashPrint = function () {
  if (!dashData) { uiAlert('افتح لوحة المدير أولاً.'); return; }
  document.getElementById('report-picker').classList.remove('hidden');
};
document.getElementById('report-picker-cancel').addEventListener('click', () => {
  document.getElementById('report-picker').classList.add('hidden');
  restoreFocus();
});
document.getElementById('report-picker-ok').addEventListener('click', async () => {
  const chosen = [...document.querySelectorAll('#report-picker-options input[type="checkbox"]')].filter(c => c.checked).map(c => c.dataset.sec);
  document.getElementById('report-picker').classList.add('hidden');
  if (!chosen.length) { uiAlert('اختر قسمًا واحدًا على الأقل.'); return; }
  await buildDashPrint(chosen);
});
async function buildDashPrint(sections) {
  const d = dashData;
  const o = settingsCache || await api('/api/settings');
  const a = d.aging_total || [0, 0, 0, 0];
  const deptItems = (d.by_department || []).map((x, i) => ({ label: x.label, value: x.revenue, color: ['var(--dept1)', 'var(--dept2)', 'var(--dept3)', 'var(--dept4)'][i % 4] }));
  const maxPm = Math.max(1, ...(d.by_payment_method || []).map(x => x.collected));
  const prof = d.profitability || null;
  const deptProf = d.department_profitability || d.by_department || [];
  const chq = d.cheque_followup || null;
  const tm = d.treasury_monthly || null;
  const has = s => sections.includes(s);
  const el = document.getElementById('stmt');
  el.classList.remove('paged');
  el.classList.add('dash');
  el.classList.remove('stmts');
  overlayMode = 'dashboard';
  stmtState.number = null;
  el.innerHTML = `<div class="dpg">${officeHeaderHTML(o)}
    <div class="ttl"><span>تقرير لوحة المدير</span><span>Manager Dashboard Report</span></div>
    <p class="muted small" style="margin:6px 0 12px">التاريخ: ${fmt(todayISO())} — الفترة: ${escapeHtml(periodLabel())}</p>
    ${has('kpi') ? `<div class="dsec"><div class="stats">
      <div class="stat main"><small>إجمالي المستحق عند العملاء</small><b class="neg">${money(d.remaining)}</b></div>
      <div class="stat"><small>إجمالي المستحقات</small><b>${money(d.dues)}</b></div>
      <div class="stat"><small>إجمالي المحصّل</small><b class="pos">${money(d.collected)}</b></div>
      ${(d.discounts || 0) > 0 ? `<div class="stat"><small>إجمالي الخصومات</small><b>${money(d.discounts)}</b></div>` : ''}
      <div class="stat"><small>صافي الربح</small><b>${money(d.net_profit)}</b></div>
      <div class="stat"><small>عدد العملاء</small><b>${d.clients_count}</b></div>
    </div></div>
    <div class="dsec">${agingHTML(a, null)}</div>` : ''}
    ${has('profitability') && prof ? `<div class="dsec"><h3>بطاقة الربحية</h3>
    <div class="prof-flow">
      <div class="prof-step"><small>الإيراد</small><b>${money(prof.revenue)}</b></div><span class="prof-op">−</span>
      <div class="prof-step"><small>التكلفة الفعلية</small><b>${money(prof.actual_cost)}</b></div><span class="prof-op">=</span>
      <div class="prof-step"><small>مجمل الربح</small><b>${money(prof.gross_profit)}</b></div><span class="prof-op">−</span>
      <div class="prof-step"><small>مصروفات المكتب</small><b>${money(prof.office_expenses)}</b></div><span class="prof-op">=</span>
      <div class="prof-step main"><small>صافي الربح</small><b>${money(prof.net_profit)}</b></div>
    </div></div>` : ''}
    ${has('departments') && deptProf.length ? `<div class="dsec"><h3>ربحية الأقسام</h3>
    <div class="tw"><table><tr><th>القسم</th><th>الإيراد</th><th>التكلفة المباشرة</th><th>خصومات / تسويات</th><th>مجمل الربح</th></tr>
    ${deptProf.map(x => `<tr><td>${escapeHtml(x.label || DEPT_LABEL[x.department] || x.department)}</td><td>${money(x.revenue)}</td><td>${money(x.direct_cost ?? x.cost_total ?? 0)}</td><td>${money(x.discounts_adjustments ?? 0)}</td><td><b>${money(x.gross_profit ?? x.profit ?? 0)}</b></td></tr>`).join('')}</table></div></div>` : ''}
    ${has('charts') ? `<div class="dsec"><h3>المستحق مقابل المحصل</h3>
    ${svgMonthlyChart(d.months || [])}
    <p class="muted small"><span style="color:var(--ac-tx)">■</span> كحلي = مستحق على العملاء &nbsp; <span style="color:var(--ok)">■</span> أخضر = محصّل</p></div>
    <div class="dsec"><div class="grid2">
      <div><h3>الإيراد حسب القسم</h3>${svgDonut(deptItems)}</div>
      <div><h3>التحصيلات حسب طريقة الدفع</h3>
        ${(d.by_payment_method || []).length ? d.by_payment_method.map(x => `<div style="margin:10px 0"><div class="row-between"><span>${escapeHtml(x.name)}</span><b>${money(x.collected)} ج.م</b></div><div class="bar1" style="width:${Math.max(x.collected / maxPm * 100, 2)}%;background:var(--ok)"></div><div class="small muted">الرصيد الحالي: ${money(x.balance)} ج.م (افتتاحي ${money(x.opening_balance)})</div></div>`).join('') : '<p class="muted">لا توجد تحصيلات بعد.</p>'}
      </div>
    </div></div>
    <div class="dsec"><div><h3>أكبر الأرصدة المستحقة</h3>${d.top_debts.length ? d.top_debts.map(x => { const mx = Math.max(1, d.top_debts[0].balance); return `<div style="margin:8px 0"><div class="row-between"><span>${escapeHtml(x.name)}</span><b>${money(x.balance)}</b></div><div class="bar1" style="width:${Math.max(x.balance / mx * 100, 2)}%"></div></div>`; }).join('') : '<p class="muted">لا توجد مديونيات.</p>'}</div></div>` : ''}
    ${has('treasury') && tm ? `<div class="dsec"><h3>الخزينة الشهرية — دخول / خروج لكل طريقة</h3>
    <div class="tw"><table><tr><th>الشهر</th>${(tm[0] ? tm[0].per : []).map(p => `<th>${escapeHtml(p.name)}</th>`).join('')}</tr>
    ${tm.map(m => `<tr><td>${escapeHtml(m.label)}</td>${m.per.map(p => `<td><div><span class="pos">وارد ${money(p.in)}</span></div><div><span class="neg">صادر ${money(p.out)}</span></div></td>`).join('')}</tr>`).join('')}</table></div></div>` : ''}
    ${has('treasury') && (d.by_payment_method || []).length ? `<div class="dsec"><h3>ملخص الخزينة</h3>
    <div class="tw"><table><tr><th>طريقة الدفع</th><th>الرصيد الافتتاحي</th><th>المحصّل عليها</th><th>المدفوع منها</th><th>الرصيد الحالي</th></tr>
    ${d.by_payment_method.map(m => { const paidOut = m.paid_out != null ? Number(m.paid_out) : Math.round(((Number(m.opening_balance) || 0) + (Number(m.collected) || 0) - (Number(m.balance) || 0)) * 100) / 100; return `<tr><td>${escapeHtml(m.name)}</td><td>${money(m.opening_balance)}</td><td>${money(m.collected)}</td><td>${money(paidOut)}</td><td><b>${money(m.balance)}</b></td></tr>`; }).join('')}</table></div></div>` : ''}
    ${has('alerts') && (dashAlerts || dashAnalysis) ? `<div class="dsec"><h3>التنبيهات وما الذي يجب فعله</h3>${renderAlertsHTML(dashAlerts)}${renderAnalysisActionsHTML(dashAnalysis)}${renderAnalysisHTML(dashAnalysis)}</div>` : ''}
    ${has('cheques') && chq ? `<div class="dsec"><h3>متابعة الشيكات</h3>
    <p><b>تحت التحصيل:</b> ${(chq.under_collection || []).map(c => escapeHtml(c.client_name || '') + ' — شيك ' + escapeHtml(c.number || '') + ' (' + money(c.amount) + ' ج.م)').join('، ') || 'لا يوجد'}</p>
    <p><b>صادرة:</b> ${(chq.issued || []).map(c => escapeHtml(c.payee || '') + ' — شيك ' + escapeHtml(c.number || '') + ' (' + money(c.amount) + ' ج.م)').join('، ') || 'لا يوجد'}</p></div>` : ''}
    ${has('recent') ? `<div class="dsec"><h3>أحدث الحركات</h3>
    <div class="tw"><table><tr><th>التاريخ</th><th>العميل</th><th>النوع</th><th>البيان</th><th>المبلغ</th></tr>
    ${d.recent.map(r => `<tr><td>${fmt(r.date)}</td><td>${escapeHtml(r.client_name)}</td><td>${escapeHtml(TYPE_LABEL[r.type] || r.type)}</td><td class="desc">${escapeHtml(r.description)}</td><td>${money(r.amount)}</td></tr>`).join('') || '<tr><td colspan="5" class="muted">لا توجد حركات بعد.</td></tr>'}</table></div></div>` : ''}
  </div>`;
  document.getElementById('ov').style.display = 'block';
}


let editingChequeId = null;
function chequeRowHTML(c, isReceived, pmOptions) {
  const open = c.status === 'under_collection' || c.status === 'issued';
  const ed = editingChequeId === c.id;
  const numCell = ed ? `<input id="chq-edit-number-${c.id}" value="${escapeHtml(c.number || '')}" dir="ltr" style="text-align:left;width:110px">` : escapeHtml(c.number);
  const bankCell = ed ? `<input id="chq-edit-bank-${c.id}" value="${escapeHtml(c.bank || '')}" style="width:120px">` : escapeHtml(c.bank);
  const dueCell = ed ? `<input id="chq-edit-due-${c.id}" type="date" lang="en-GB" value="${escapeHtml(c.due_date || '')}" style="width:140px">` : fmt(c.due_date);
  const whoCell = isReceived ? escapeHtml(c.client_name || '') : (ed ? `<input id="chq-edit-payee-${c.id}" value="${escapeHtml(c.payee || '')}" style="width:130px">` : escapeHtml(c.payee || ''));
  let actions = '';
  if (ed) actions = `<button class="btn sm" onclick="saveChequeEdit(${c.id})">حفظ</button> <button class="btn ghost sm" onclick="cancelChequeEdit()">إلغاء</button>`;
  else if (open) actions = `<button class="btn ghost sm" onclick="editCheque(${c.id})">تعديل</button> ` + (isReceived
    ? `<select id="chq-pm-${c.id}" style="min-width:100px"><option value="">حساب الإيداع</option>${pmOptions}</select> <button class="btn sm" onclick="confirmCheque(${c.id})">تأكيد التحصيل</button> <button class="btn danger sm" onclick="bounceCheque(${c.id})">ارتداد</button>`
    : `<button class="btn sm" onclick="clearCheque(${c.id})">تأكيد الصرف</button> <button class="btn danger sm" onclick="cancelCheque(${c.id})">إلغاء</button>`);
  return `<tr data-flash data-cheque-id="${c.id}"><td dir="ltr">${numCell}</td><td>${bankCell}</td><td>${whoCell}</td><td>${dueCell}</td><td>${money(c.amount)}</td><td><span class="tag">${escapeHtml(chequeStatusLabel(c.status))}</span></td><td style="white-space:nowrap">${actions}</td></tr>`;
}
window.editCheque = function (id) { editingChequeId = id; loadTreasury(); };
window.cancelChequeEdit = function () { editingChequeId = null; loadTreasury(); };
window.saveChequeEdit = async function (id) {
  const body = {
    number: document.getElementById('chq-edit-number-' + id).value.trim(),
    bank: document.getElementById('chq-edit-bank-' + id).value.trim(),
    due_date: document.getElementById('chq-edit-due-' + id).value
  };
  const payeeEl = document.getElementById('chq-edit-payee-' + id);
  if (payeeEl) body.payee = payeeEl.value.trim();
  if (!body.number || !body.bank || !body.due_date) return uiAlert('أكمل بيانات الشيك (الرقم والبنك وتاريخ الاستحقاق)');
  try { await api('/api/cheques/' + id, { method: 'PUT', body: JSON.stringify(body) }); editingChequeId = null; await loadTreasury(); }
  catch (e) { uiAlert(e.message); }
};
async function loadTreasury() {
  let t;
  try { t = await api('/api/treasury'); }
  catch (e) { document.getElementById('treasury-content').innerHTML = '<p class="error">' + escapeHtml(e.message) + '</p>'; return; }
  let cheques = [];
  try { cheques = await api('/api/cheques'); cheques = cheques.cheques || cheques.rows || (Array.isArray(cheques) ? cheques : []); } catch (e) { cheques = []; }
  const methods = t.methods || [];
  const maxM = Math.max(1, ...t.months.map(m => m.total));
  const methodCols = methods.map(m => `<th>${escapeHtml(m.name)}</th>`).join('');
  const pmOptions = methods.map(m => `<option value="${m.id}">${escapeHtml(m.name)}</option>`).join('');
  const accrued = t.accrued || [];
  const prepaid = t.prepaid || [];
  const monthly = t.monthly || null;
  const chqIn = cheques.filter(c => c.direction === 'received');
  const chqOut = cheques.filter(c => c.direction === 'issued');
  document.getElementById('treasury-content').innerHTML = `
  <h2>الخزينة والحسابات — ${fmt(todayISO())}</h2>
  <p class="muted">رصيد كل طريقة دفع = رصيدها الافتتاحي + تحصيلاتها − مصروفاتها المدفوعة منها − تكاليف الإجراءات − مشتريات الأصول − سداد المستحقات.</p>
  <div class="stats">
    ${(methods || []).map(m => `<div class="stat" data-flash data-method-id="${m.id}"><small>${escapeHtml(m.name)}</small><b>${money(m.balance)}</b><small>افتتاحي: ${money(m.opening_balance)} — محصّل: ${money(m.collected)}</small></div>`).join('') || '<p class="muted">لا توجد طرق دفع بعد.</p>'}
    <div class="stat main"><small>إجمالي أرصدة طرق الدفع</small><b>${money(t.totals.balance)}</b><small>إجمالي المحصّل: ${money(t.totals.collected)}</small></div>
  </div>
  <h3>تقرير التحصيلات الشهري — آخر 6 شهور (لكل طريقة دفع)</h3>
  ${svgMonthlyChart(t.months.map(m => ({ label: m.label, charged: 0, collected: m.total_in })), { interactive: true, context: 'treasury', animate: animateNext.treasury })}
  <div class="tw"><table><tr><th>الشهر</th>${methodCols}<th>الإجمالي</th></tr>
  ${t.months.map(m => `<tr><td>${escapeHtml(m.label)}</td>${m.per.map(p => `<td>${money(p.in)}</td>`).join('')}<td><b>${money(m.total_in)}</b></td></tr>`).join('')}
  </table></div>
  ${monthly ? `<h3>التقرير الشهري — دخول / خروج لكل طريقة (آخر 6 شهور)</h3>
  <div class="tw"><table><tr><th>الشهر</th>${(monthly[0] ? monthly[0].per : []).map(p => `<th>${escapeHtml(p.name)}</th>`).join('')}</tr>
  ${monthly.map(m => `<tr><td>${escapeHtml(m.label)}</td>${m.per.map(p => `<td><div><span class="pos">وارد ${money(p.in)}</span></div><div><span class="neg">صادر ${money(p.out)}</span></div></td>`).join('')}</tr>`).join('')}</table></div>` : ''}
  <h3>مصروفات مستحقة — بانتظار السداد</h3>
  ${accrued.length ? `<div class="tw"><table><tr><th>التاريخ</th><th>البند</th><th>الجهة</th><th>المبلغ</th><th>تاريخ الاستحقاق</th><th>السداد من</th><th></th></tr>
  ${accrued.map(a => `<tr><td>${fmt(a.date)}</td><td class="desc">${escapeHtml(a.item || a.description || '')}</td><td>${escapeHtml(a.client_name || 'المكتب')}</td><td>${money(a.amount)}</td><td>${fmt(a.due_date)}</td><td><select id="settle-pm-${a.id}" style="min-width:130px"><option value="">— اختر الطريقة —</option>${pmOptions}</select></td><td><button class="btn sm" onclick="settleAccrued(${a.id})">سداد</button></td></tr>`).join('')}</table></div>
  <p class="muted small">السداد ينشئ قيد سداد مستحق ويخصم من الطريقة المختارة — دون تكرار المصروف.</p>` : '<p class="muted">لا توجد مصروفات مستحقة مفتوحة.</p>'}
  <h3>مصروفات مقدمة</h3>
  ${prepaid.length ? `<div class="tw"><table><tr><th>البند</th><th>المبلغ</th><th>المتبقي</th><th>القسط الشهري</th><th>الشهور المتبقية</th></tr>
  ${prepaid.map(p => `<tr><td class="desc">${escapeHtml(p.item || p.description || '')}</td><td>${money(p.amount)}</td><td>${money(p.remaining)}</td><td>${money(p.monthly_installment)}</td><td>${p.months_left}</td></tr>`).join('')}</table></div>` : '<p class="muted">لا توجد مصروفات مقدمة.</p>'}
  <h3>سجل الشيكات</h3>
  <div class="stats">
    <div class="stat"><small>شيكات تحت التحصيل</small><b>${money((t.cheques && t.cheques.under_collection && t.cheques.under_collection.total) || 0)}</b><small>${(t.cheques && t.cheques.under_collection && t.cheques.under_collection.count) || 0} شيك</small></div>
    <div class="stat"><small>شيكات صادرة</small><b>${money((t.cheques && t.cheques.issued && t.cheques.issued.total) || 0)}</b><small>${(t.cheques && t.cheques.issued && t.cheques.issued.count) || 0} شيك</small></div>
  </div>
  <div class="grid2">
    <div><h4 style="margin:0 0 6px">شيكات واردة</h4>
    ${chqIn.length ? `<div class="tw"><table><tr><th>الرقم</th><th>البنك</th><th>العميل</th><th>الاستحقاق</th><th>المبلغ</th><th>الحالة</th><th></th></tr>
    ${chqIn.map(c => chequeRowHTML(c, true, pmOptions)).join('')}</table></div>` : '<p class="muted small">لا توجد شيكات واردة.</p>'}</div>
    <div><h4 style="margin:0 0 6px">شيكات صادرة</h4>
    ${chqOut.length ? `<div class="tw"><table><tr><th>الرقم</th><th>البنك</th><th>المستفيد</th><th>الاستحقاق</th><th>المبلغ</th><th>الحالة</th><th></th></tr>
    ${chqOut.map(c => chequeRowHTML(c, false, pmOptions)).join('')}</table></div>` : '<p class="muted small">لا توجد شيكات صادرة.</p>'}</div>
  </div>
  <h3>حركة الخزينة (أحدث 100)</h3>
  ${t.movements.length ? `<div class="tw"><table><tr><th>التاريخ</th><th>العميل</th><th>طريقة الدفع</th><th>البيان</th><th>المبلغ</th></tr>${t.movements.map(r => `<tr><td>${escapeHtml(r.date_display)}</td><td>${escapeHtml(r.client_name)}</td><td>${escapeHtml(r.method_name || '')}</td><td class="desc">${escapeHtml(r.description)}</td><td>${r.in ? `<span class="pos">+${money(r.in)}</span>` : `<span class="neg">−${money(r.out)}</span>`}</td></tr>`).join('')}</table></div>` : '<p class="muted">لا توجد حركات مسجلة بعد.</p>'}`;
  animateNext.treasury = false;
  consumePendingFlash();
}
const CHEQUE_STATUS_LABEL = { under_collection: 'قيد التحصيل', cleared: 'تم تحصيله', bounced: 'مرتد', issued: 'صادر', cancelled: 'ملغي' };
function chequeStatusLabel(s) { return CHEQUE_STATUS_LABEL[s] || s || ''; }
window.settleAccrued = async function (id) {
  const methodId = Number(document.getElementById('settle-pm-' + id)?.value || 0) || null;
  if (!methodId) return uiAlert('اختر طريقة الدفع التي سيُسدَّد منها أولاً');
  try {
    await api('/api/treasury/accrued/' + id + '/settle', { method: 'POST', body: JSON.stringify({ method_id: methodId }) });
    await loadTreasury();
  } catch (e) { uiAlert(e.message); }
};
window.confirmCheque = async function (id) {
  const methodId = Number(document.getElementById('chq-pm-' + id)?.value || 0) || null;
  if (!methodId) return uiAlert('اختر حساب الإيداع أولاً');
  try { await api('/api/cheques/' + id + '/confirm', { method: 'POST', body: JSON.stringify({ method_id: methodId }) }); await loadTreasury(); }
  catch (e) { uiAlert(e.message); }
};
window.bounceCheque = async function (id) {
  if (!(await uiConfirm('تأكيد ارتداد هذا الشيك؟ سيُعاد المبلغ على العميل ويُلغى قيد الدفعة.'))) return;
  try { await api('/api/cheques/' + id + '/bounce', { method: 'POST', body: JSON.stringify({}) }); await loadTreasury(); }
  catch (e) { uiAlert(e.message); }
};
window.clearCheque = async function (id) {
  if (!(await uiConfirm('تأكيد صرف هذا الشيك الصادر؟'))) return;
  try { await api('/api/cheques/' + id + '/clear', { method: 'POST', body: JSON.stringify({}) }); await loadTreasury(); }
  catch (e) { uiAlert(e.message); }
};
window.cancelCheque = async function (id) {
  if (!(await uiConfirm('إلغاء هذا الشيك الصادر؟ سيُعاد المبلغ إلى طريقة الدفع.'))) return;
  try { await api('/api/cheques/' + id + '/cancel', { method: 'POST', body: JSON.stringify({}) }); await loadTreasury(); }
  catch (e) { uiAlert(e.message); }
};


let glView = 'chart'; 
let glAccountCode = null;
let glStatementsData = null;
let glDrillItem = null; 

function glDates() {
  return {
    from: document.getElementById('gl-from').value || '',
    to: document.getElementById('gl-to').value || '',
    as_of: document.getElementById('gl-asof').value || todayISO()
  };
}
function loadLedgerPage() {
  const now = new Date();
  const fromEl = document.getElementById('gl-from');
  const toEl = document.getElementById('gl-to');
  const asofEl = document.getElementById('gl-asof');
  if (!fromEl.value) fromEl.value = now.getFullYear() + '-01-01';
  if (!toEl.value) toEl.value = todayISO();
  if (!asofEl.value) asofEl.value = todayISO();
  document.querySelectorAll('#page-ledger [data-gl]').forEach(b => {
    b.classList.toggle('on', b.dataset.gl === glView || (glView === 'taccount' && b.dataset.gl === 'chart'));
    b.onclick = () => { glView = b.dataset.gl; glStmtFilter = 'all'; glAccountCode = null; glDrillItem = null; loadLedgerPage(); };
  });
  document.getElementById('gl-refresh-btn').onclick = () => loadLedgerPage();
  const tools = document.getElementById('gl-stmt-tools');
  if (tools) tools.style.display = glView === 'statements' ? '' : 'none';
  document.getElementById('gl-fold-btn').onclick = () => {
    const secs = [...document.querySelectorAll('#gl-content .inc-sec')];
    const allCollapsed = secs.length > 0 && secs.every(s => s.classList.contains('collapsed'));
    secs.forEach(s => s.classList.toggle('collapsed', !allCollapsed));
    updateFoldBtn();
  };
  document.getElementById('gl-hide-zero').onchange = applyGlHideZero;
  document.getElementById('gl-cmp-from').onchange = () => { if (glView === 'statements') renderGlStatements(); };
  document.getElementById('gl-cmp-to').onchange = () => { if (glView === 'statements') renderGlStatements(); };
  updateNavActive('ledger');
  if (glView === 'chart') renderGlChart();
  else if (glView === 'trial') renderGlTrial();
  else if (glView === 'statements') renderGlStatements();
  else if (glView === 'tview') renderTView();
  else if (glView === 'taccount' && glAccountCode) renderGlTAccount(glAccountCode);
}
let glChartData = null, glChartType = 'all', glChartQuery = '';

function loadAssetsPage() {
  updateNavActive('assets');
  renderAssetsLedger();
}
let assetsRowsCache = [];
let editingAssetId = null;
async function renderAssetsLedger() {
  const el = document.getElementById('assets-content');
  el.innerHTML = '<p class="muted">جارٍ تحميل الأصول الثابتة…</p>';
  let rows;
  try { const d = await api('/api/assets'); rows = d.rows || []; }
  catch (e) { el.innerHTML = '<p class="error">' + escapeHtml(e.message) + '</p>'; return; }
  assetsRowsCache = rows;
  const pmOptions = (paymentMethodsCache || []).map(m => `<option value="${m.id}">${escapeHtml(m.name)}</option>`).join('');
  el.innerHTML = `<h3>الأصول الثابتة</h3>
  <p class="muted small">تكلفة الأصل تظهر في الميزانية (تكلفة − مجمع الإهلاك = صافي القيمة الدفترية)؛ وقسط الإهلاك الشهري فقط هو ما يظهر في قائمة الدخل. شراء الأصل يخصم من طريقة الدفع فورًا.</p>
  <form id="asset-form" class="form" style="margin:12px 0">
    <div><label>اسم الأصل *</label><input id="asset-name" autocomplete="off" placeholder="مثال: طابعة"></div>
    <div><label>التكلفة (ج.م.) *</label><input id="asset-cost" type="number" min="0" step="0.01" placeholder="0"></div>
    <div><label>تاريخ الشراء *</label><input id="asset-date" type="date" lang="en-GB"></div>
    <div><label>معدل الإهلاك السنوي % *</label><input id="asset-rate" type="number" min="0" step="0.01" placeholder="مثال: 25"></div>
    <div><label>دُفع من *</label><select id="asset-method">${pmOptions}</select></div>
    <div style="grid-column:1/-1" class="row"><button class="btn" type="submit" id="asset-submit">إضافة الأصل</button>
    <button class="btn ghost hidden" type="button" id="asset-cancel-edit">إلغاء التعديل</button></div>
  </form>
  <p class="muted" id="asset-form-msg"></p>
  ${rows.length ? `<table><tr><th>الأصل</th><th>التكلفة</th><th>تاريخ الشراء</th><th>المعدل %</th><th>القسط الشهري</th><th>مجمع الإهلاك</th><th>صافي القيمة</th><th>دُفع من</th><th></th></tr>${rows.map(a => `<tr><td class="desc">${escapeHtml(a.name)}</td><td class="num">${money(a.cost)}</td><td>${fmt(a.purchase_date)}</td><td class="num">${money(a.rate)}</td><td class="num">${money(a.monthly_installment)}</td><td class="num">${money(a.accumulated)}</td><td class="num">${money(a.nbv)}</td><td>${escapeHtml(a.method_name || '')}</td><td><button class="btn ghost sm" onclick="editAsset(${a.id})">تعديل</button> <button class="btn danger sm" onclick="deleteAsset(${a.id})">حذف</button></td></tr>`).join('')}</table>` : '<p class="muted">لا توجد أصول ثابتة بعد.</p>'}`;
  document.getElementById('asset-form').addEventListener('submit', async e => {
    e.preventDefault();
    const msgEl = document.getElementById('asset-form-msg');
    const body = {
      name: document.getElementById('asset-name').value.trim(),
      cost: Number(document.getElementById('asset-cost').value || 0),
      purchase_date: document.getElementById('asset-date').value,
      rate: Number(document.getElementById('asset-rate').value || 0),
      method_id: Number(document.getElementById('asset-method').value || 0)
    };
    try {
      let r;
      if (editingAssetId) { r = await api('/api/assets/' + editingAssetId, { method: 'PUT', body: JSON.stringify(body) }); editingAssetId = null; document.getElementById('asset-submit').textContent = 'إضافة الأصل'; document.getElementById('asset-cancel-edit').classList.add('hidden'); }
      else r = await api('/api/assets', { method: 'POST', body: JSON.stringify(body) });
      msgEl.textContent = 'تم الحفظ.' + (r && r.warning ? ' ' + r.warning : '');
      renderAssetsLedger();
    } catch (err) { msgEl.textContent = err.message; }
  });
  document.getElementById('asset-cancel-edit').addEventListener('click', () => {
    editingAssetId = null;
    document.getElementById('asset-form').reset();
    document.getElementById('asset-submit').textContent = 'إضافة الأصل';
    document.getElementById('asset-cancel-edit').classList.add('hidden');
    document.getElementById('asset-form-msg').textContent = '';
  });
}
window.editAsset = function (id) {
  const a = (assetsRowsCache || []).find(x => x.id === id);
  if (!a) return;
  editingAssetId = id;
  document.getElementById('asset-name').value = a.name || '';
  document.getElementById('asset-cost').value = (a.cost ?? '');
  document.getElementById('asset-date').value = a.purchase_date || '';
  document.getElementById('asset-rate').value = (a.rate ?? '');
  if (a.method_id) document.getElementById('asset-method').value = String(a.method_id);
  document.getElementById('asset-submit').textContent = 'حفظ التعديل';
  document.getElementById('asset-cancel-edit').classList.remove('hidden');
  document.getElementById('asset-form').scrollIntoView({ behavior: 'smooth', block: 'start' });
  document.getElementById('asset-name').focus();
};
window.deleteAsset = async function (id) {
  if (!await uiConfirm('حذف هذا الأصل؟ سيُزال من الميزانية ومن الإهلاك المحسوب.')) return;
  try { await api('/api/assets/' + id, { method: 'DELETE' }); renderAssetsLedger(); }
  catch (e) { uiAlert(e.message); }
};
async function renderGlChart() {
  const el = document.getElementById('gl-content');
  el.innerHTML = '<p class="muted">جارٍ تحميل دليل الحسابات…</p>';
  let data;
  try { data = await api('/api/gl/chart?as_of=' + glDates().as_of); }
  catch (e) { el.innerHTML = '<p class="error">' + escapeHtml(e.message) + '</p>'; return; }
  glChartData = flattenGlAccounts(data);
  const admin = isAdmin();
  el.innerHTML = `<div class="row-between"><h3>دليل الحسابات — كما في ${fmt(glDates().as_of)}</h3><span class="row" style="gap:6px">${admin ? '<button class="btn sm" id="gl-add-account-btn">＋ إضافة حساب</button>' : ''}<button class="btn ghost sm" onclick="printGlChart()">طباعة دليل الحسابات</button></span></div>
  ${admin ? '<p class="muted small">أضف أي حساب جديد أو عدّل أو احذف — الحسابات النظامية المرتبطة باليومية (مثل العملاء وإيراد الأتعاب) تُعاد تسميتها فقط ولا تُحذف، وحسابات طرق الدفع وبنود المصروف تُدار من جهتها. ولا يمكن حذف حساب عليه قيود مسجلة.</p>' : ''}
  <div id="gl-account-form-wrap"></div>
  <div class="row" style="gap:6px">
    ${[['all', 'الكل'], ['1', 'أصول'], ['2', 'التزامات'], ['3', 'حقوق ملكية'], ['4', 'إيرادات'], ['5', 'مصروفات']].map(([v, l]) => `<button class="btn ghost sm gl-chip${glChartType === v ? ' on' : ''}" data-t="${v}">${l}</button>`).join('')}
    <input id="gl-chart-search" placeholder="بحث بالاسم أو الكود…" style="max-width:240px" value="${escapeHtml(glChartQuery)}">
  </div>
  <div id="gl-chart-table"></div>`;
  el.querySelectorAll('.gl-chip').forEach(b => b.addEventListener('click', () => { glChartType = b.dataset.t; renderGlChart(); }));
  el.querySelector('#gl-chart-search').addEventListener('input', e => { glChartQuery = e.target.value; renderGlChartTable(); });
  const addBtn = document.getElementById('gl-add-account-btn');
  if (addBtn) addBtn.addEventListener('click', () => openChartAccountForm(null));
  renderGlChartTable();
}



function flattenGlAccounts(data) {
  const out = [];
  const walk = (list, groupName, subgroupName) => (list || []).forEach(a => {
    if (a.code != null) out.push({ id: a.id ?? null, code: String(a.code), name: a.name || '', type: a.type || glTypeName(String(a.code)[0]), balance: a.balance ?? ((Number(a.debit) || 0) - (Number(a.credit) || 0)), group: groupName || a.group || '', subgroup: subgroupName || a.subgroup || '', normal: a.normal || '', contra: !!a.contra, role: a.role || null, source: a.source || 'system', source_id: a.source_id ?? null, is_system: !!a.is_system, is_summary: !!a.is_summary, opening_balance: a.opening_balance ?? 0, has_postings: !!a.has_postings, managed_by: a.managed_by || null });
    if (a.accounts) walk(a.accounts, groupName, subgroupName);
    if (a.subgroups) a.subgroups.forEach(s => walk(s.accounts || [], groupName, s.name || subgroupName));
    if (a.children) walk(a.children, groupName, subgroupName);
  });
  if (data.groups) data.groups.forEach(g => { walk(g.accounts || [], g.name, ''); (g.subgroups || []).forEach(s => walk(s.accounts || [], g.name, s.name)); });
  else if (data.accounts) walk(data.accounts);
  else if (Array.isArray(data)) walk(data);
  return out;
}
function glTypeName(d) { return { '1': 'أصول', '2': 'التزامات', '3': 'حقوق ملكية', '4': 'إيرادات', '5': 'مصروفات' }[d] || ''; }
const GL_TYPE_AR = { asset: 'أصول', liability: 'التزامات', equity: 'حقوق ملكية', revenue: 'إيرادات', expense: 'مصروفات' };
function glTypeLabel(a) { return GL_TYPE_AR[a.type] || glTypeName(String(a.code)[0]); }
function renderGlChartTable() {
  const el = document.getElementById('gl-chart-table');
  if (!el || !glChartData) return;
  const q = glChartQuery.trim();
  const admin = isAdmin();
  const rows = glChartData.filter(a => (glChartType === 'all' || String(a.code)[0] === glChartType) && (!q || a.name.includes(q) || String(a.code).includes(q)));
  el.innerHTML = rows.length ? `<div class="tw"><table class="dense"><tr><th>الكود</th><th>الاسم</th><th>النوع</th><th>الرصيد</th>${admin ? '<th>إجراءات</th>' : ''}</tr>
  ${rows.map(a => {
    const lock = a.is_system ? ' <span class="muted small lock-ic" title="حساب نظامي مرتبط باليومية — إعادة التسمية فقط">' + LOCK_ICON + '</span>' : '';
    const managed = a.managed_by ? ' <span class="muted small">(' + escapeHtml(a.managed_by) + ')</span>' : '';
    const acts = admin ? `<td onclick="event.stopPropagation()">${a.is_system ? '<button class="btn ghost sm" onclick="openChartAccountForm(' + a.id + ')">تعديل</button>' : (a.source === 'method' || a.source === 'item' ? '<button class="btn ghost sm" onclick="openChartAccountForm(' + a.id + ')">تعديل</button>' : '<button class="btn ghost sm" onclick="openChartAccountForm(' + a.id + ')">تعديل</button> <button class="btn danger sm" onclick="deleteChartAccount(' + a.id + ')">حذف</button>')}</td>` : '';
    return `<tr class="gl-row" onclick="openTAccount('${escapeHtml(a.code)}')"><td dir="ltr">${escapeHtml(a.code)}</td><td class="desc">${escapeHtml(a.name)}${lock}${managed}</td><td>${escapeHtml(glTypeLabel(a))}</td><td class="num${a.contra ? ' neg' : ''}">${a.contra ? moneyDeduct(a.balance) : money(a.balance)}</td>${acts}</tr>`;
  }).join('')}</table></div>
  <p class="muted small">اضغط على أي حساب لفتح دفتره. (${rows.length} حساب)</p>` : '<p class="muted">لا توجد حسابات مطابقة.</p>';
}

const CHART_TYPE_OPTS = [['asset', 'أصول'], ['liability', 'التزامات'], ['equity', 'حقوق ملكية'], ['revenue', 'إيرادات'], ['expense', 'مصروفات']];
const CHART_GROUPS_BY_TYPE = { asset: ['الأصول المتداولة', 'الأصول الثابتة'], liability: ['الالتزامات المتداولة'], equity: ['حقوق الملكية'], revenue: ['الإيرادات'], expense: ['تكلفة الإيراد', 'مصروفات المكتب'] };
let editingChartId = null;
function chartGroupOptions(type) {
  const seen = new Set(CHART_GROUPS_BY_TYPE[type] || []);
  (glChartData || []).forEach(a => { if (a.type === type && a.group) seen.add(a.group); });
  return [...seen];
}
function chartSubgroupOptions() {
  const seen = new Set();
  (glChartData || []).forEach(a => { if (a.subgroup) seen.add(a.subgroup); });
  return [...seen];
}
function openChartAccountForm(id) {
  const wrap = document.getElementById('gl-account-form-wrap');
  if (!wrap) return;
  const a = id ? (glChartData || []).find(x => x.id === id) : null;
  editingChartId = id || null;
  const isSystem = !!(a && a.is_system);
  const isDerived = !!(a && (a.source === 'method' || a.source === 'item'));
  const lockedGroup = isSystem || isDerived || !!(a && a.has_postings);
  const type = a ? a.type : 'asset';
  
  
  const normalVal = (a && a.normal) || (type === 'asset' || type === 'expense' ? 'debit' : 'credit');
  wrap.innerHTML = `<form id="gl-account-form" class="form" style="margin:12px 0">
    <div><label>اسم الحساب *</label><input id="gaf-name" autocomplete="off" placeholder="مثال: بنك مصر — الحساب الجاري" value="${escapeHtml(a ? a.name : '')}" ${isDerived ? 'disabled' : ''}></div>
    <div><label>الكود *</label><input id="gaf-code" type="number" min="1000" max="999999" placeholder="يُقترح تلقائيًا" value="${escapeHtml(a ? a.code : '')}"></div>
    <div><label>النوع *</label><select id="gaf-type" ${a ? 'disabled' : ''}>${CHART_TYPE_OPTS.map(([v, l]) => `<option value="${v}"${type === v ? ' selected' : ''}>${l}</option>`).join('')}</select></div>
    <div><label>المجموعة *</label><select id="gaf-group" ${lockedGroup ? 'disabled' : ''}>${chartGroupOptions(type).map(g => `<option${a && a.group === g ? ' selected' : ''}>${escapeHtml(g)}</option>`).join('')}</select></div>
    <div><label>المجموعة الفرعية *</label><input id="gaf-subgroup" list="gaf-subgroups" autocomplete="off" value="${escapeHtml(a ? a.subgroup : '')}" ${lockedGroup ? 'disabled' : ''}><datalist id="gaf-subgroups">${chartSubgroupOptions().map(s => `<option value="${escapeHtml(s)}">`).join('')}</datalist></div>
    <div><label>الطبيعة</label><select id="gaf-normal" ${lockedGroup ? 'disabled' : ''}><option value="debit"${normalVal === 'debit' ? ' selected' : ''}>مدين</option><option value="credit"${normalVal === 'credit' ? ' selected' : ''}>دائن</option></select></div>
    ${!a ? `<div><label>رصيد افتتاحي (اختياري)</label><input id="gaf-opening" type="number" step="0.01" placeholder="0"></div>
    <div><label>تاريخ الرصيد الافتتاحي</label><input id="gaf-opening-date" type="date" lang="en-GB" value="${todayISO()}"></div>` : ''}
    <div style="grid-column:1/-1" class="row"><button class="btn" type="submit" id="gaf-submit">${a ? 'حفظ التعديل' : 'إضافة الحساب'}</button>
    <button class="btn ghost" type="button" id="gaf-suggest">اقتراح كود</button>
    <button class="btn ghost" type="button" id="gaf-cancel">إلغاء</button></div>
  </form>
  <p class="muted small" id="gaf-msg">${a ? (isSystem ? 'حساب نظامي مرتبط باليومية — يمكن إعادة تسميته وتغيير كوده فقط.' : isDerived ? 'هذا الحساب يُدار من ' + escapeHtml(a.managed_by || '') + ' — الاسم يُعدَّل من هناك، والكود يُعدَّل من هنا.' : a.has_postings ? 'هذا الحساب عليه قيود مسجلة — يمكن إعادة تسميته وتغيير كوده فقط.' : 'تعديل كامل متاح — الاسم والكود والمجموعة والطبيعة.') : 'الكود يُقترح تلقائيًا حسب النوع والمجموعة، ويمكن تغييره. كود الأصول يبدأ بـ 1، الالتزامات 2، حقوق الملكية 3، الإيرادات 4، المصروفات 5.'}</p>`;
  const typeEl = document.getElementById('gaf-type');
  const groupEl = document.getElementById('gaf-group');
  const refreshGroups = () => {
    const t = typeEl.value;
    groupEl.innerHTML = chartGroupOptions(t).map(g => `<option>${escapeHtml(g)}</option>`).join('');
    if (!a) document.getElementById('gaf-normal').value = (t === 'asset' || t === 'expense') ? 'debit' : 'credit';
  };
  if (!a) typeEl.addEventListener('change', refreshGroups);
  document.getElementById('gaf-suggest').addEventListener('click', async () => {
    try {
      const d = await api('/api/chart-accounts/next-code?type=' + encodeURIComponent(typeEl.value) + '&group_name=' + encodeURIComponent(groupEl.value) + '&subgroup=' + encodeURIComponent(document.getElementById('gaf-subgroup').value));
      document.getElementById('gaf-code').value = d.code;
    } catch (e) { document.getElementById('gaf-msg').textContent = e.message; }
  });
  document.getElementById('gaf-cancel').addEventListener('click', () => { editingChartId = null; wrap.innerHTML = ''; });
  document.getElementById('gl-account-form').addEventListener('submit', async e => {
    e.preventDefault();
    const msgEl = document.getElementById('gaf-msg');
    const body = {
      name: document.getElementById('gaf-name').value.trim(),
      code: document.getElementById('gaf-code').value ? Number(document.getElementById('gaf-code').value) : undefined,
      type: typeEl.value,
      group_name: groupEl.value,
      subgroup: document.getElementById('gaf-subgroup').value.trim(),
      normal: document.getElementById('gaf-normal').value
    };
    if (!a) {
      body.opening_balance = Number(document.getElementById('gaf-opening').value || 0);
      body.opening_date = document.getElementById('gaf-opening-date').value || todayISO();
    }
    try {
      if (editingChartId) await api('/api/chart-accounts/' + editingChartId, { method: 'PUT', body: JSON.stringify(body) });
      else await api('/api/chart-accounts', { method: 'POST', body: JSON.stringify(body) });
      msgEl.textContent = 'تم الحفظ.';
      editingChartId = null;
      renderGlChart();
    } catch (err) { msgEl.textContent = err.message; }
  });
  wrap.scrollIntoView({ behavior: 'smooth', block: 'start' });
}
window.deleteChartAccount = async function (id) {
  const a = (glChartData || []).find(x => x.id === id);
  if (!a) return;
  if (!await uiConfirm('حذف الحساب «' + a.name + '» (' + a.code + ') نهائيًا؟')) return;
  try { await api('/api/chart-accounts/' + id, { method: 'DELETE' }); renderGlChart(); }
  catch (e) { uiAlert(e.message); }
};



function glTreeHTML(data) {
  const groups = data.groups || data.tree || null;
  if (groups) {
    return groups.map(g => {
      const subs = g.subgroups || g.children || [];
      const accts = g.accounts || [];
      const subHTML = subs.map(s => {
        const sa = s.accounts || [];
        return `<div class="gl-sub"><h5>${escapeHtml(s.name)}</h5>` +
          sa.map(a => glAcctRow(a)).join('') + (s.total != null ? `<div class="gl-acct" style="cursor:default"><span class="gl-code"></span><span class="gl-name">إجمالي ${escapeHtml(s.name)}</span><span class="muted small"></span><span class="gl-bal"><b>${money(s.total)}</b></span></div>` : '') + `</div>`;
      }).join('');
      const ownHTML = accts.map(a => glAcctRow(a)).join('');
      return `<div class="gl-group"><h4>${escapeHtml(g.name)}</h4>${subHTML}${ownHTML}${g.total != null ? `<div class="gl-acct" style="cursor:default"><span class="gl-code"></span><span class="gl-name">إجمالي ${escapeHtml(g.name)}</span><span class="muted small"></span><span class="gl-bal"><b>${money(g.total)}</b></span></div>` : ''}</div>`;
    }).join('') + (data.totals ? `<div class="gl-total"><span>إجمالي الحسابات</span><span>${money(data.totals.debit ?? data.totals.total ?? 0)} ج.م</span></div>` : '');
  }
  const accounts = data.accounts || (Array.isArray(data) ? data : []);
  if (accounts.length) {
    const byGroup = {};
    accounts.forEach(a => { const k = glGroupName(a.code); (byGroup[k] = byGroup[k] || []).push(a); });
    return Object.entries(byGroup).map(([name, list]) => `<div class="gl-group"><h4>${escapeHtml(name)}</h4>${list.map(a => glAcctRow(a)).join('')}</div>`).join('');
  }
  return '<p class="muted">لا توجد حسابات بعد.</p>';
}
function glGroupName(code) {
  const c = String(code || '');
  return { '1': 'الأصول', '2': 'الالتزامات', '3': 'حقوق الملكية', '4': 'الإيرادات', '5': 'المصروفات' }[c[0]] || 'حسابات أخرى';
}
function glAcctRow(a) {
  const bal = a.balance ?? ((a.debit || 0) - (a.credit || 0));
  
  if (a.contra) return `<div class="gl-acct" style="padding-inline-start:26px" onclick="openTAccount('${escapeHtml(String(a.code))}')"><span class="gl-code">${escapeHtml(String(a.code))}</span><span class="gl-name">${escapeHtml(a.name)}</span><span class="muted small">${escapeHtml(glTypeLabel(a))}</span><span class="gl-bal neg">${moneyDeduct(bal)}</span></div>`;
  return `<div class="gl-acct" onclick="openTAccount('${escapeHtml(String(a.code))}')"><span class="gl-code">${escapeHtml(String(a.code))}</span><span class="gl-name">${escapeHtml(a.name)}</span><span class="muted small">${escapeHtml(glTypeLabel(a))}</span><span class="gl-bal">${money(bal)}</span></div>`;
}
async function renderGlTrial() {
  const el = document.getElementById('gl-content');
  el.innerHTML = '<p class="muted">جارٍ تحميل ميزان المراجعة…</p>';
  const d = glDates();
  const movement = !!(d.from && d.to);
  let data;
  try { data = await api('/api/gl/trial-balance?' + (movement ? `from=${d.from}&to=${d.to}` : `as_of=${d.as_of}`)); }
  catch (e) { el.innerHTML = '<p class="error">' + escapeHtml(e.message) + '</p>'; return; }
  const accounts = data.accounts || [];
  const totals = data.totals || {};
  
  
  
  if (movement && accounts.length && accounts[0].opening_debit != null) {
    const t = k => Math.round(accounts.reduce((s, a) => s + (Number(a[k]) || 0), 0) * 100) / 100;
    const tOpenD = t('opening_debit'), tOpenC = t('opening_credit'), tDebit = t('debit'), tCredit = t('credit'), tCloseD = t('closing_debit'), tCloseC = t('closing_credit');
    const diff = Math.round((tDebit - tCredit) * 100) / 100;
    const flagBalanced = data.balanced != null ? !!data.balanced : diff === 0;
    el.innerHTML = `<h3>ميزان المراجعة — حركة الفترة من ${fmt(d.from)} إلى ${fmt(d.to)}</h3>
    <div class="tw"><table><tr><th>الكود</th><th>الحساب</th><th>أول الفترة مدين</th><th>أول الفترة دائن</th><th>الحركة مدين</th><th>الحركة دائن</th><th>آخر الفترة مدين</th><th>آخر الفترة دائن</th></tr>
    ${accounts.map(a => `<tr><td dir="ltr">${escapeHtml(String(a.code))}</td><td class="desc">${escapeHtml(a.name)}</td><td class="num">${money(a.opening_debit)}</td><td class="num">${money(a.opening_credit)}</td><td class="num">${money(a.debit)}</td><td class="num">${money(a.credit)}</td><td class="num">${money(a.closing_debit)}</td><td class="num">${money(a.closing_credit)}</td></tr>`).join('')}
    <tr style="font-weight:800;background:var(--row)"><td></td><td>الإجمالي</td><td class="num">${money(totals.opening_debit ?? tOpenD)}</td><td class="num">${money(totals.opening_credit ?? tOpenC)}</td><td class="num">${money(totals.debit ?? tDebit)}</td><td class="num">${money(totals.credit ?? tCredit)}</td><td class="num">${money(totals.closing_debit ?? tCloseD)}</td><td class="num">${money(totals.closing_credit ?? tCloseC)}</td></tr>
    </table></div>
    ${flagBalanced ? '<p class="pos">✓ ميزان الحركة متوازن — حركة المدين = حركة الدائن.</p>' : '<p class="neg">ميزان الحركة غير متوازن — الفرق: ' + moneyParen(diff) + ' ج.م — راجع القيود.</p>'}
    <p class="muted small">رصيد أول الفترة + حركة مدين/دائن في الفترة = رصيد آخر الفترة لكل حساب.</p>`;
    return;
  }
  el.innerHTML = `<h3>ميزان المراجعة — كما في ${fmt(glDates().as_of)}</h3>
  <div class="tw"><table><tr><th>الكود</th><th>الحساب</th><th>مدين</th><th>دائن</th></tr>
  ${accounts.map(a => `<tr><td dir="ltr">${escapeHtml(String(a.code))}</td><td class="desc">${escapeHtml(a.name)}</td><td class="num">${money(a.debit)}</td><td class="num">${money(a.credit)}</td></tr>`).join('') || '<tr><td colspan="4" class="muted">لا توجد حسابات بعد.</td></tr>'}
  <tr style="font-weight:800;background:var(--row)"><td></td><td>الإجمالي</td><td class="num">${money(totals.debit)}</td><td class="num">${money(totals.credit)}</td></tr>
  </table></div>
  ${Number(totals.debit) === Number(totals.credit) ? '<p class="pos">✓ الميزان متوازن — المدين = الدائن.</p>' : '<p class="neg">الميزان غير متوازن — راجع القيود.</p>'}`;
}
async function renderGlStatements() {
  const el = document.getElementById('gl-content');
  el.innerHTML = '<p class="muted">جارٍ تحميل القوائم المالية…</p>';
  const d = glDates();
  const cmpFrom = document.getElementById('gl-cmp-from').value, cmpTo = document.getElementById('gl-cmp-to').value;
  let url = '/api/gl/statements?from=' + d.from + '&to=' + d.to + '&as_of=' + d.as_of;
  if (cmpFrom && cmpTo) url += '&compare_from=' + cmpFrom + '&compare_to=' + cmpTo;
  let data;
  try { data = await api(url); }
  catch (e) { el.innerHTML = '<p class="error">' + escapeHtml(e.message) + '</p>'; return; }
  glStatementsData = data;
  el.innerHTML = glStatementsHTML(data, d);
  wireStatementsTools();
}

function wireStatementsTools() {
  const inc = document.querySelector('#gl-content .gl-part-income');
  const bal = document.querySelector('#gl-content .gl-part-balance');
  if (inc) inc.style.display = glStmtFilter === 'balance' ? 'none' : '';
  if (bal) bal.style.display = glStmtFilter === 'income' ? 'none' : '';
  document.querySelectorAll('#gl-content .inc-sec>h4').forEach(h => {
    h.style.cursor = 'pointer';
    h.title = 'اضغط لطي هذا القسم أو فتحه';
    h.addEventListener('click', () => { h.parentElement.classList.toggle('collapsed'); updateFoldBtn(); });
  });
  updateFoldBtn();
  applyGlHideZero();
}
function updateFoldBtn() {
  const btn = document.getElementById('gl-fold-btn');
  if (!btn) return;
  const secs = [...document.querySelectorAll('#gl-content .inc-sec')];
  const allCollapsed = secs.length > 0 && secs.every(s => s.classList.contains('collapsed'));
  btn.textContent = allCollapsed ? 'فك الكل' : 'طي الكل';
}
function applyGlHideZero() {
  const on = document.getElementById('gl-hide-zero')?.checked;
  document.querySelectorAll('#gl-content .inc-row[data-amt]').forEach(r => {
    r.style.display = (on && Number(r.dataset.amt) === 0) ? 'none' : '';
  });
}

window.openStatementLedger = function (code) {
  const d = glDates();
  if (d.to) document.getElementById('gl-asof').value = d.to;
  glView = 'taccount';
  glAccountCode = code;
  updateNavActive('ledger');
  renderGlTAccount(code);
};



function moneyParen(n) { const v = Number(n) || 0; return v < 0 ? '(' + money(Math.abs(v)) + ')' : money(v); }
function moneyDeduct(n) { const v = Number(n) || 0; return v ? '(' + money(Math.abs(v)) + ')' : money(0); }





let glDrillItems = {}; 
function glStatementsHTML(data, d, forPrint) {
  const inc = data.income || {};
  const rev = inc.revenue || {};
  const bs = data.balance_sheet || {};
  const assets = bs.assets || {};
  const liab = bs.liabilities || {};
  const eq = bs.equity || {};
  const operating = normalizeExpenseSection(inc.operating);
  const ga = normalizeExpenseSection(inc.ga);
  const otherExp = normalizeExpenseSection(inc.other_expenses);
  const byAcct = inc.by_account || [];
  
  
  const revLines = (rev && rev.lines && rev.lines.length) ? rev.lines : [
    { code: '4101', name: 'إيراد الأتعاب', amount: rev.fees },
    { code: '4102', name: 'إيراد الإجراءات', amount: rev.procedures },
    { code: '4103', name: 'إيرادات أخرى', amount: rev.other }
  ].filter(x => x.amount !== undefined);
  const discLines = (rev && rev.discount_lines && rev.discount_lines.length) ? rev.discount_lines : (rev.discounts ? [{ code: '4104', name: 'خصومات وتسويات', amount: rev.discounts }] : []);
  const costLines = (inc.cost_of_revenue_lines && inc.cost_of_revenue_lines.length) ? inc.cost_of_revenue_lines : (inc.cost_of_revenue ? [{ code: '5101', name: 'تكلفة الإجراءات الفعلية', amount: inc.cost_of_revenue }] : []);
  const deprLines = (inc.depreciation_lines && inc.depreciation_lines.length) ? inc.depreciation_lines : (inc.depreciation ? [{ code: '5203', name: 'إهلاك الأصول الثابتة', amount: inc.depreciation }] : []);
  
  const cmpInc = (data.comparison && data.comparison.income) || null;
  const cmpRev = (cmpInc && cmpInc.revenue) || {};
  const cmpItems = {};
  if (cmpInc) [...(cmpInc.operating?.items || []), ...(cmpInc.ga?.items || []), ...(cmpInc.by_account || [])].forEach(it => { if (it.code && cmpItems[String(it.code)] == null) cmpItems[String(it.code)] = it.amount; });
  const cmpSpan = v => (cmpInc && v != null) ? `<span class="inc-amt num cmp">${money(v)}</span>` : '';
  
  
  const amtBtn = (code, val, neg) => { const isNeg = !!neg || Number(val) < 0; const txt = neg ? moneyDeduct(val) : moneyParen(val); return forPrint
    ? `<span class="inc-amt num${isNeg ? ' neg' : ''}">${txt}</span>`
    : `<button class="amt-link num${isNeg ? ' neg' : ''}" onclick="openStatementLedger('${escapeHtml(String(code))}')">${txt}</button>`; };
  const drillCell = it => {
    if (it.code) glDrillItems[String(it.code)] = it;
    const label = `${escapeHtml(it.name)} <span class="muted small" dir="ltr">${escapeHtml(String(it.code || ''))}</span>`;
    return forPrint ? `<span>${label}</span>` : `<span class="drill" onclick="openDrilldownByCode('${escapeHtml(String(it.code || ''))}')">${label}</span>`;
  };
  const incomeRows = (sec, title, cmpSec) => {
    if (!sec) return '';
    let html = `<div class="inc-sec"><h4>${escapeHtml(title)}</h4>`;
    if (sec.items && sec.items.length) {
      html += sec.items.map(it => `<div class="inc-row inc-item" data-amt="${Number(it.amount) || 0}">${drillCell(it)}${amtBtn(it.code, it.amount)}${cmpSpan(cmpItems[String(it.code)])}</div>`).join('');
    } else if (sec.total != null && sec.total !== 0) {
      html += `<div class="inc-row inc-item" data-amt="${Number(sec.total) || 0}"><span>${escapeHtml(title)}</span><span class="inc-amt num">${money(sec.total)}</span></div>`;
    }
    html += `<div class="inc-row total" data-amt="${Number(sec.total) || 0}"><span>إجمالي ${escapeHtml(title)}</span><span class="inc-amt num">${money(sec.total ?? 0)}</span>${cmpSpan(cmpSec ? cmpSec.total : null)}</div></div>`;
    return html;
  };
  const bsRow = (label, val, code) => `<div class="inc-row" data-amt="${Number(val) || 0}"><span>${escapeHtml(label)}</span>${code ? amtBtn(code, val) : `<span class="inc-amt num${Number(val) < 0 ? ' neg' : ''}">${moneyParen(val)}</span>`}</div>`;
  const bsDeductRow = (label, val, code) => `<div class="inc-row inc-indent" data-amt="${Number(val) || 0}"><span>${escapeHtml(label)}</span>${code ? amtBtn(code, val, true) : `<span class="inc-amt num neg">${moneyDeduct(val)}</span>`}</div>`;
  const bsSubtotal = (label, val) => `<div class="inc-row total" data-amt="${Number(val) || 0}"><span>${escapeHtml(label)}</span><span class="inc-amt num${Number(val) < 0 ? ' neg' : ''}">${moneyParen(val)}</span></div>`;
  const bsGrand = (label, val) => `<div class="inc-row total grand" data-amt="${Number(val) || 0}"><span>${escapeHtml(label)}</span><span class="inc-amt num${Number(val) < 0 ? ' neg' : ''}">${moneyParen(val)}</span></div>`;
  
  const treasuryTotal = assets.treasury_total ?? (Array.isArray(assets.treasury) ? assets.treasury.reduce((s, m) => s + (Number(m.balance) || 0), 0) : Number(assets.treasury) || 0);
  const signedOther = (ls) => (ls || []).reduce((s, x) => s + (Number(x.balance) || 0) * (x.contra ? -1 : 1), 0);
  const currentTotal = assets.current_assets_total ?? (treasuryTotal + (Number(assets.clients) || 0) + (Number(assets.debtors) || 0) + (Number(assets.cheques_under_collection) || 0) + (Number(assets.prepaid) || 0) + signedOther(assets.other_current));
  const fixedNet = assets.equipment_net ?? assets.fixed_assets_total ?? ((Number(assets.equipment) || 0) - (Number(assets.accumulated_depreciation) || 0) + signedOther(assets.other_fixed));
  const assetsTotal = assets.total ?? (currentTotal + fixedNet);
  const liabTotal = liab.total ?? ((Number(liab.accrued_expenses) || 0) + (Number(liab.creditors) || 0) + signedOther(liab.other));
  const eqTotal = eq.total ?? ((Number(eq.capital) || 0) + (Number(eq.retained_earnings) || 0) + signedOther(eq.other));
  const liabEqTotal = (bs.totals && (bs.totals.liabilities_equity ?? bs.totals.total)) ?? (liabTotal + eqTotal);
  const bsDiff = Math.round((Number(assetsTotal) - Number(liabEqTotal)) * 100) / 100;
  return `<div class="gl-part-income"><h3>قائمة الدخل — من ${fmt(d.from)} إلى ${fmt(d.to)}</h3>
  ${cmpInc ? `<div class="inc-row inc-head"><span></span><span class="inc-amt num">الفترة الحالية</span><span class="inc-amt num cmp">فترة المقارنة</span></div>` : ''}
  <div class="inc-sec"><h4>الإيرادات</h4>
    ${revLines.map(it => `<div class="inc-row" data-amt="${Number(it.amount) || 0}">${drillCell(it)}${amtBtn(it.code, it.amount)}${cmpSpan(cmpItems[String(it.code)])}</div>`).join('')}
    ${discLines.map(it => `<div class="inc-row" data-amt="${Number(it.amount) || 0}">${drillCell(it)}${amtBtn(it.code, it.amount, true)}${cmpSpan(cmpItems[String(it.code)])}</div>`).join('')}
    <div class="inc-row total" data-amt="${Number(rev.net) || 0}"><span>صافي الإيراد</span><span class="inc-amt num">${money(rev.net)}</span>${cmpSpan(cmpRev.net)}</div>
  </div>
  <div class="inc-sec"><h4>التكلفة ومجمل الربح</h4>
    ${costLines.map(it => `<div class="inc-row" data-amt="${Number(it.amount) || 0}">${drillCell(it)}${amtBtn(it.code, it.amount, true)}${cmpSpan(cmpItems[String(it.code)])}</div>`).join('')}
    <div class="inc-row total" data-amt="${Number(inc.gross_profit) || 0}"><span>مجمل الربح</span><span class="inc-amt num">${money(inc.gross_profit)}</span>${cmpSpan(cmpInc && cmpInc.gross_profit)}</div>
  </div>
  ${incomeRows(operating, 'مصروفات تشغيلية', cmpInc && cmpInc.operating)}
  ${incomeRows(ga, 'مصروفات عمومية وإدارية', cmpInc && cmpInc.ga)}
  ${otherExp && (otherExp.items.length || otherExp.total) ? incomeRows(otherExp, 'مصروفات أخرى', cmpInc && cmpInc.other_expenses) : ''}
  ${(!operating && !ga && !otherExp && byAcct.length) ? `<div class="inc-sec"><h4>المصروفات حسب الحساب</h4>${byAcct.map(it => `<div class="inc-row inc-item" data-amt="${Number(it.amount) || 0}">${drillCell(it)}${amtBtn(it.code, it.amount)}${cmpSpan(cmpItems[String(it.code)])}</div>`).join('')}</div>` : ''}
  <div class="inc-sec"><h4>المصروفات — الإهلاك</h4>
    ${deprLines.map(it => `<div class="inc-row" data-amt="${Number(it.amount) || 0}">${drillCell(it)}${amtBtn(it.code, it.amount, true)}${cmpSpan(cmpItems[String(it.code)])}</div>`).join('')}
  </div>
  <div class="inc-sec"><h4>النتيجة</h4>
    <div class="inc-row total grand" data-amt="${Number(inc.net_profit) || 0}"><span>صافي الربح</span><span class="inc-amt num${Number(inc.net_profit) < 0 ? ' neg' : ''}">${moneyParen(inc.net_profit)}</span>${cmpSpan(cmpInc && cmpInc.net_profit)}</div>
  </div></div>
  <div class="gl-part-balance"><h3>الميزانية — كما في ${fmt(d.as_of)}</h3>
  <div class="inc-sec"><h4>الأصول المتداولة</h4>
    ${bsRow('الخزينة (كل الطرق)', treasuryTotal)}
    ${bsRow('العملاء', assets.clients, assets.clients_code || '1120')}
    ${bsRow('مدينون', assets.debtors, assets.debtors_code || '1123')}
    ${bsRow('شيكات تحت التحصيل', assets.cheques_under_collection, assets.cheques_code || '1121')}
    ${bsRow('مصروفات مقدمة', assets.prepaid, assets.prepaid_code || '1122')}
    ${(assets.other_current || []).map(o => o.contra ? bsDeductRow(o.name, o.balance, o.code) : bsRow(o.name, o.balance, o.code)).join('')}
    ${bsSubtotal('إجمالي الأصول المتداولة', currentTotal)}
  </div>
  <div class="inc-sec"><h4>الأصول الثابتة</h4>
    ${bsRow('الأصول الثابتة (أجهزة ومعدات) — بالتكلفة', assets.equipment, assets.equipment_code || '1201')}
    ${bsDeductRow('يُخصم: مجمع الإهلاك', assets.accumulated_depreciation, assets.accum_code || '1202')}
    ${(assets.other_fixed || []).map(o => o.contra ? bsDeductRow(o.name, o.balance, o.code) : bsRow(o.name, o.balance, o.code)).join('')}
    ${bsSubtotal('صافي الأصول الثابتة', fixedNet)}
  </div>
  ${bsGrand('إجمالي الأصول', assetsTotal)}
  <div class="inc-sec"><h4>الالتزامات</h4>
    ${bsRow('مصروفات مستحقة', liab.accrued_expenses, liab.accrued_code || '2101')}
    ${bsRow('دائنون', liab.creditors, liab.creditors_code || '2102')}
    ${(liab.other || []).map(o => o.contra ? bsDeductRow(o.name, o.balance, o.code) : bsRow(o.name, o.balance, o.code)).join('')}
    ${bsSubtotal('إجمالي الالتزامات', liabTotal)}
  </div>
  <div class="inc-sec"><h4>حقوق الملكية</h4>
    ${bsRow('رأس المال', eq.capital, eq.capital_code || '3101')}
    ${bsRow('أرباح محتجزة', eq.retained_earnings, eq.retained_code || '3102')}
    ${(eq.other || []).map(o => o.contra ? bsDeductRow(o.name, o.balance, o.code) : bsRow(o.name, o.balance, o.code)).join('')}
    ${bsSubtotal('إجمالي حقوق الملكية', eqTotal)}
  </div>
  ${bsGrand('إجمالي الالتزامات وحقوق الملكية', liabEqTotal)}
  <div class="inc-row check"><span>تحقق: إجمالي الأصول = إجمالي الالتزامات وحقوق الملكية</span><span class="inc-amt num ${bsDiff === 0 ? 'pos' : 'neg'}">${bsDiff === 0 ? '✓ متوازنة' : 'فرق ' + moneyParen(bsDiff)}</span></div></div>
  <div id="gl-drill"></div>`;
}
const BS_LABELS = { treasury_total: 'الخزينة (كل الطرق)', clients: 'العملاء', debtors: 'مدينون', cheques_under_collection: 'شيكات تحت التحصيل', prepaid: 'مصروفات مقدمة', equipment: 'الأصول الثابتة (أجهزة ومعدات) — بالتكلفة', accumulated_depreciation: 'يُخصم: مجمع الإهلاك', equipment_net: 'صافي الأصول الثابتة', fixed_assets: 'الأصول الثابتة', accrued_expenses: 'مصروفات مستحقة', creditors: 'دائنون', capital: 'رأس المال', retained_earnings: 'أرباح محتجزة', total: 'الإجمالي' };
function normalizeExpenseSection(sec) {
  if (sec == null) return null;
  if (typeof sec === 'number') return { items: [], total: sec };
  if (Array.isArray(sec)) return { items: sec, total: sec.reduce((s, x) => s + (Number(x.amount) || 0), 0) };
  return { items: sec.items || [], total: sec.total ?? 0 };
}

window.openDrilldownByCode = function (code) {
  const item = glDrillItems[String(code)];
  if (item) openDrilldown(item);
};
function openDrilldown(item) {
  glDrillItem = item;
  const box = document.getElementById('gl-drill');
  if (!box) return;
  const entries = item.entries || [];
  const monthly = item.monthly || [];
  box.innerHTML = `<div class="card" style="margin-top:14px">
    <div class="row-between"><h3 style="margin:0">تفصيل الحساب: ${escapeHtml(item.name)} <span class="muted small" dir="ltr">${escapeHtml(String(item.code || ''))}</span> — الإجمالي: ${money(item.amount)} ج.م</h3>
    <button class="btn ghost sm" onclick="openTAccount('${escapeHtml(String(item.code || ''))}')">فتح حساب T الكامل</button></div>
    ${entries.length ? `<div class="tw"><table><tr><th>التاريخ</th><th>البيان</th><th>طريقة الدفع</th><th>المبلغ</th></tr>
    ${entries.map(e => `<tr><td>${fmt(e.date)}</td><td class="desc">${escapeHtml(e.description || e.item || '')}</td><td>${escapeHtml(e.payment_method_name || e.method_name || '')}</td><td>${money(e.amount ?? e.debit ?? e.credit)}</td></tr>`).join('')}</table></div>` : '<p class="muted">لا توجد حركات في هذه الفترة.</p>'}
    ${monthly.length ? `<h4 style="margin:12px 0 4px">التفصيل الشهري</h4><div class="tw"><table><tr><th>الشهر</th><th>المبلغ</th></tr>${monthly.map(m => `<tr><td>${escapeHtml(m.label || m.month)}</td><td>${money(m.amount)}</td></tr>`).join('')}</table></div>` : ''}
  </div>`;
  box.scrollIntoView({ behavior: 'smooth', block: 'start' });
};
let glLedgerView = 'table'; 
window.setGlLedgerView = function (v) { glLedgerView = v; if (glAccountCode) renderGlTAccount(glAccountCode); };
window.openTAccount = async function (code) {
  glView = 'taccount';
  glAccountCode = code;
  glLedgerView = 'table';
  document.querySelectorAll('[data-gl]').forEach(b => b.classList.toggle('on', b.dataset.gl === 'chart'));
  await renderGlTAccount(code);
};


function accountSignedBalance(data) {
  const totals = data.totals || {};
  if (data.balance != null && data.normal) return data.normal === 'credit' ? -Number(data.balance) : Number(data.balance);
  return (Number(totals.debit) || 0) - (Number(totals.credit) || 0);
}


function tAccountHTML(data) {
  const entries = data.entries || [];
  const totals = data.totals || {};
  const bal = accountSignedBalance(data);
  const debitEntries = entries.filter(e => (Number(e.debit) || 0) > 0);
  const creditEntries = entries.filter(e => (Number(e.credit) || 0) > 0);
  

  const tLine = (e, amt) => `<div class="t-line"><span class="t-date" dir="ltr">${fmt(e.date)}</span><span class="t-desc">${escapeHtml(e.description || '')}</span><b class="num">${money(amt)}</b></div>`;
  
  return `<div class="t-view">
    <div class="t-side"><h4>منه (مدين)</h4>
      ${debitEntries.length ? debitEntries.map(e => tLine(e, e.debit)).join('') : '<div class="t-empty">لا توجد حركات مدينة.</div>'}
      <div class="t-total"><span>إجمالي مدين</span><b>${money(totals.debit)}</b></div></div>
    <div class="t-side"><h4>له (دائن)</h4>
      ${creditEntries.length ? creditEntries.map(e => tLine(e, e.credit)).join('') : '<div class="t-empty">لا توجد حركات دائنة.</div>'}
      <div class="t-total"><span>إجمالي دائن</span><b>${money(totals.credit)}</b></div></div>
  </div>
  <div class="t-balance-bar"><span>الرصيد</span><b>${moneyParen(bal)}${bal > 0 ? ' مدين' : bal < 0 ? ' دائن' : ''}</b></div>`;
}
async function renderGlTAccount(code) {
  const el = document.getElementById('gl-content');
  el.innerHTML = '<p class="muted">جارٍ تحميل الحساب…</p>';
  let data;
  try { data = await api('/api/gl/account/' + encodeURIComponent(code) + '?as_of=' + glDates().as_of); }
  catch (e) { el.innerHTML = '<p class="error">' + escapeHtml(e.message) + '</p>'; return; }
  const entries = data.entries || [];
  const totals = data.totals || {};
  const bal = accountSignedBalance(data);
  const toggleHTML = `<div class="row" style="gap:6px"><span class="small muted">العرض:</span>
    <button class="btn ghost sm${glLedgerView === 'table' ? ' on' : ''}" onclick="setGlLedgerView('table')">جدول</button>
    <button class="btn ghost sm${glLedgerView === 't' ? ' on' : ''}" onclick="setGlLedgerView('t')">حساب T</button></div>`;
  
  
  const balDir = bal === 0 ? '' : (bal > 0 ? ' مدين' : ' دائن');
  const tableHTML = entries.length ? `<div class="tw"><table class="gl-ledger"><tr><th>التاريخ</th><th>البيان</th><th>منه (مدين)</th><th>له (دائن)</th><th>الرصيد الجاري</th></tr>
  ${entries.map(e => `<tr><td>${fmt(e.date)}</td><td class="desc">${escapeHtml(e.description || '')}</td><td class="num">${e.debit ? money(e.debit) : ''}</td><td class="num">${e.credit ? money(e.credit) : ''}</td><td class="num">${money(e.balance)}</td></tr>`).join('')}
  <tfoot><tr><td colspan="2">الإجمالي</td><td class="num">${money(totals.debit)}</td><td class="num">${money(totals.credit)}</td><td class="num">${moneyParen(bal)}${balDir}</td></tr></tfoot></table></div>` : '<p class="muted">لا توجد حركات في هذا الحساب حتى التاريخ المختار.</p>';
  el.innerHTML = `<div class="row-between"><h3>${glLedgerView === 't' ? 'حساب T' : 'دفتر حساب'}: ${escapeHtml(data.name || '')} <span class="muted small" dir="ltr">${escapeHtml(String(data.code || code))}</span> <span class="muted small">(${escapeHtml(glTypeLabel(data))})</span></h3>
  <button class="btn ghost sm" onclick="glView='chart';loadLedgerPage()">رجوع إلى دليل الحسابات</button></div>
  ${toggleHTML}
  <div class="stats"><div class="stat"><small>إجمالي مدين</small><b>${money(totals.debit)}</b></div>
  <div class="stat"><small>إجمالي دائن</small><b>${money(totals.credit)}</b></div>
  <div class="stat main"><small>الرصيد</small><b>${moneyParen(bal)}</b></div></div>
  ${glLedgerView === 't' ? tAccountHTML(data) : tableHTML}`;
}


async function renderTView() {
  const el = document.getElementById('gl-content');
  el.innerHTML = '<p class="muted">جارٍ تحميل الحسابات…</p>';
  let chart;
  try { chart = await api('/api/gl/chart?as_of=' + glDates().as_of); }
  catch (e) { el.innerHTML = '<p class="error">' + escapeHtml(e.message) + '</p>'; return; }
  const accounts = flattenGlAccounts(chart);
  if (!accounts.length) { el.innerHTML = '<p class="muted">لا توجد حسابات بعد.</p>'; return; }
  el.innerHTML = `<div class="row-between"><h3 style="margin:0">حساب T</h3><span class="muted small">اختر الحساب فيظهر حساب الـ T فورًا — مدين على جهة ودائن على الجهة الأخرى، بإجماليات ورصيد.</span></div>
  <div class="row" style="gap:8px;align-items:flex-end;margin-top:8px">
    <div style="flex:2;min-width:240px"><label>الحساب</label><select id="tview-select" style="width:100%">${accounts.map(a => `<option value="${escapeHtml(a.code)}"${a.role === 'clients' ? ' selected' : ''}>${escapeHtml(a.code)} — ${escapeHtml(a.name)}</option>`).join('')}</select></div>
    <div style="flex:1;min-width:180px"><label>بحث بالاسم أو الكود</label><input id="tview-search" placeholder="مثال: العملاء أو 1120" autocomplete="off"></div>
  </div>
  <div id="tview-body"></div>`;
  const sel = document.getElementById('tview-select');
  const search = document.getElementById('tview-search');
  search.addEventListener('input', () => {
    const q = search.value.trim();
    if (!q) return;
    const hit = accounts.find(a => a.name.includes(q) || String(a.code).includes(q));
    if (hit) { sel.value = String(hit.code); loadTViewAccount(); }
  });
  sel.addEventListener('change', loadTViewAccount);
  await loadTViewAccount();
}
async function loadTViewAccount() {
  const sel = document.getElementById('tview-select');
  const body = document.getElementById('tview-body');
  if (!sel || !body) return;
  const code = sel.value;
  body.innerHTML = '<p class="muted">جارٍ تحميل الحساب…</p>';
  let data;
  try { data = await api('/api/gl/account/' + encodeURIComponent(code) + '?as_of=' + glDates().as_of); }
  catch (e) { body.innerHTML = '<p class="error">' + escapeHtml(e.message) + '</p>'; return; }
  const totals = data.totals || {};
  body.innerHTML = `<div class="row-between" style="margin-top:10px"><h3 style="margin:0">حساب T: ${escapeHtml(data.name || '')} <span class="muted small" dir="ltr">${escapeHtml(String(data.code || code))}</span></h3><button class="btn ghost sm" onclick="openTAccount('${escapeHtml(String(data.code || code))}')">فتح دفتر الحساب الكامل</button></div>
  <div class="stats"><div class="stat"><small>إجمالي مدين</small><b>${money(totals.debit)}</b></div>
  <div class="stat"><small>إجمالي دائن</small><b>${money(totals.credit)}</b></div>
  <div class="stat main"><small>الرصيد</small><b>${moneyParen(accountSignedBalance(data))}</b></div></div>
  ${tAccountHTML(data)}`;
}




window.openStatementsPrint = async function () {
  const box = document.getElementById('gl-report-picker-accounts');
  box.innerHTML = '<p class="muted small">جارٍ تحميل الحسابات…</p>';
  document.getElementById('gl-report-picker').classList.remove('hidden');
  let chart;
  try { chart = await api('/api/gl/chart?as_of=' + glDates().as_of); } catch (e) { box.innerHTML = '<p class="error">' + escapeHtml(e.message) + '</p>'; return; }
  const accounts = flattenGlAccounts(chart);
  box.innerHTML = accounts.length ? accounts.map(a => `<label><input type="checkbox" data-code="${escapeHtml(a.code)}" checked style="width:auto"> <span dir="ltr">${escapeHtml(a.code)}</span> — ${escapeHtml(a.name)}</label>`).join('') : '<p class="muted">لا توجد حسابات بعد.</p>';
};
document.getElementById('gl-report-picker-cancel').addEventListener('click', () => {
  document.getElementById('gl-report-picker').classList.add('hidden');
  restoreFocus();
});
document.getElementById('gl-picker-all').addEventListener('click', () => {
  document.querySelectorAll('#gl-report-picker-accounts input[type="checkbox"]').forEach(c => c.checked = true);
});
document.getElementById('gl-picker-none').addEventListener('click', () => {
  document.querySelectorAll('#gl-report-picker-accounts input[type="checkbox"]').forEach(c => c.checked = false);
});
document.getElementById('gl-report-picker-ok').addEventListener('click', async () => {
  const sections = [...document.querySelectorAll('#gl-report-picker-options input[type="checkbox"]')].filter(c => c.checked).map(c => c.dataset.sec);
  const codes = [...document.querySelectorAll('#gl-report-picker-accounts input[type="checkbox"]')].filter(c => c.checked).map(c => c.dataset.code);
  document.getElementById('gl-report-picker').classList.add('hidden');
  if (!sections.length) { uiAlert('اختر قسمًا واحدًا على الأقل.'); return; }
  if ((sections.includes('chart') || sections.includes('taccounts')) && !codes.length) { uiAlert('اختر حسابًا واحدًا على الأقل لدليل الحسابات / حسابات T.'); return; }
  await buildGlPrint(sections, codes);
});

function filterChartData(data, codes) {
  const set = new Set((codes || []).map(String));
  const groups = (data.groups || []).map(g => {
    const subs = (g.subgroups || []).map(s => {
      const accts = (s.accounts || []).filter(a => set.has(String(a.code)));
      return { ...s, accounts: accts, total: Math.round(accts.reduce((x, a) => x + (a.contra ? -1 : 1) * (Number(a.balance) || 0), 0) * 100) / 100 };
    }).filter(s => s.accounts.length);
    const own = (g.accounts || []).filter(a => set.has(String(a.code)));
    return { ...g, subgroups: subs, accounts: own };
  }).filter(g => g.subgroups.length || (g.accounts || []).length);
  return { groups };
}
async function buildGlPrint(sections, codes) {
  const d = glDates();
  const has = s => sections.includes(s);
  let data = glStatementsData;
  let trial = null, chart = null;
  try { data = await api('/api/gl/statements?from=' + d.from + '&to=' + d.to + '&as_of=' + d.as_of); glStatementsData = data; } catch (e) { if (!data) { uiAlert(e.message); return; } }
  try { trial = await api('/api/gl/trial-balance?as_of=' + d.as_of); } catch (e) { trial = null; }
  if (has('chart') || has('taccounts')) {
    try { chart = await api('/api/gl/chart?as_of=' + d.as_of); } catch (e) { chart = null; }
  }
  const o = settingsCache || await api('/api/settings');
  const el = document.getElementById('stmt');
  el.classList.remove('paged');
  el.classList.add('dash', 'stmts');
  overlayMode = 'statements';
  stmtState.number = null;
  
  const full = glStatementsHTML(data, d, true);
  const balIdx = full.indexOf('<div class="gl-part-balance">');
  const incomeHTML = balIdx >= 0 ? full.slice(0, balIdx) : full;
  const balanceHTML = balIdx >= 0 ? full.slice(balIdx).replace('<div id="gl-drill"></div>', '') : '';
  const trialHTML = (has('trial') && trial) ? `<div class="dsec"><h3>ميزان المراجعة — كما في ${fmt(d.as_of)}</h3>
    <div class="tw"><table><tr><th>الكود</th><th>الحساب</th><th>مدين</th><th>دائن</th></tr>
    ${(trial.accounts || []).map(a => `<tr><td dir="ltr">${escapeHtml(String(a.code))}</td><td class="desc">${escapeHtml(a.name)}</td><td class="num">${money(a.debit)}</td><td class="num">${money(a.credit)}</td></tr>`).join('')}
    <tr style="font-weight:800"><td></td><td>الإجمالي</td><td class="num">${money(trial.totals.debit)}</td><td class="num">${money(trial.totals.credit)}</td></tr></table></div></div>` : '';
  const chartHTML = (has('chart') && chart) ? `<div class="dsec"><h3>دليل الحسابات — كما في ${fmt(d.as_of)}</h3>${glTreeHTML(filterChartData(chart, codes))}</div>` : '';
  let tHTML = '';
  if (has('taccounts') && chart) {
    const flat = flattenGlAccounts(chart).filter(a => codes.includes(String(a.code)));
    const parts = [];
    for (const a of flat) {
      try {
        const acc = await api('/api/gl/account/' + encodeURIComponent(a.code) + '?as_of=' + d.as_of);
        parts.push(`<div class="dsec"><h3>حساب T: ${escapeHtml(acc.name || a.name)} <span class="muted small" dir="ltr">${escapeHtml(String(acc.code || a.code))}</span></h3>${tAccountHTML(acc)}</div>`);
      } catch (e) {  }
    }
    tHTML = parts.join('');
  }
  el.innerHTML = `<div class="dpg">${officeHeaderHTML(o)}
    <div class="ttl"><span>القوائم المالية</span><span>Financial Statements</span></div>
    <p class="muted small" style="margin:6px 0 12px">الفترة: من ${fmt(d.from)} إلى ${fmt(d.to)} — كما في ${fmt(d.as_of)}</p>
    ${has('income') ? `<div class="dsec">${incomeHTML}</div>` : ''}
    ${has('balance') ? `<div class="dsec">${balanceHTML}</div>` : ''}
    ${trialHTML}
    ${chartHTML}
    ${tHTML}
  </div>`;
  document.getElementById('ov').style.display = 'block';
}

window.printGlChart = async function () {
  const o = settingsCache || await api('/api/settings');
  let data;
  try { data = await api('/api/gl/chart?as_of=' + glDates().as_of); }
  catch (e) { uiAlert(e.message); return; }
  const el = document.getElementById('stmt');
  el.classList.remove('paged');
  el.classList.add('dash', 'stmts');
  overlayMode = 'statements';
  stmtState.number = null;
  el.innerHTML = `<div class="dpg">${officeHeaderHTML(o)}
    <div class="ttl"><span>دليل الحسابات</span><span>Chart of Accounts</span></div>
    <p class="muted small" style="margin:6px 0 12px">كما في ${fmt(glDates().as_of)}</p>
    <div class="dsec">${glTreeHTML(data)}</div>
  </div>`;
  document.getElementById('ov').style.display = 'block';
};


function fileToBase64(file) {
  return new Promise((res, rej) => {
    const rd = new FileReader();
    rd.onload = () => res(String(rd.result).split(',')[1]);
    rd.onerror = rej;
    rd.readAsDataURL(file);
  });
}
let importPreviewRows = null;
document.getElementById('import-clients-preview-btn').addEventListener('click', async () => {
  const f = document.getElementById('import-clients-file').files[0];
  if (!f) return uiAlert('اختر ملف الشيت أولاً');
  const el = document.getElementById('import-report');
  el.innerHTML = '<p class="muted">جارٍ فحص الشيت…</p>';
  try {
    const b64 = await fileToBase64(f);
    const r = await api('/api/clients/import/preview', { method: 'POST', body: JSON.stringify({ file: b64, filename: f.name }) });
    importPreviewRows = r.rows;
    const bad = r.rows.filter(x => x.status === 'error');
    const good = r.rows.filter(x => x.status === 'ok');
    el.innerHTML = `<p><b>الصفوف: ${r.total}</b> — صالحة: ${r.okCount}، فيها مشاكل: ${r.errorCount}</p>`
      + (bad.length ? `<div class="tw"><table><tr><th>الصف</th><th>العميل</th><th>المشكلة</th></tr>${bad.map(x => `<tr><td>${x.rowNo}</td><td>${escapeHtml(x.name || '—')}</td><td class="neg">${escapeHtml(x.errors.join('، '))}</td></tr>`).join('')}</table></div>` : '<p class="pos">✓ كل الصفوف سليمة.</p>')
      + (good.length ? `<p class="muted small" style="margin:8px 0 4px">العملاء الذين سيتم استيرادهم — «اسم العميل» هو الاسم الظاهر في النظام:</p><div class="tw"><table><tr><th>الصف</th><th>اسم العميل</th><th>الكود</th><th>مسؤول</th><th>التليفون</th><th>الرصيد الافتتاحي</th></tr>${good.map(x => `<tr><td>${x.rowNo}</td><td>${escapeHtml(x.name)}</td><td dir="ltr">${escapeHtml(x.code || '—')}</td><td>${escapeHtml(x.contact_person || '—')}</td><td>${escapeHtml(x.phone || '—')}</td><td>${money(x.opening_balance)} ج.م (${escapeHtml(x.balance_type || 'مدين')})</td></tr>`).join('')}</table></div>` : '')
      + (r.okCount ? `<div class="row"><button class="btn br" id="import-confirm-btn">تأكيد الاستيراد (${r.okCount} عميل)</button></div>` : '');
    const cb = document.getElementById('import-confirm-btn');
    if (cb) cb.addEventListener('click', confirmImport);
  } catch (e) { el.innerHTML = '<p class="error">' + escapeHtml(e.message) + '</p>'; }
});
async function confirmImport() {
  if (!importPreviewRows) return;
  const el = document.getElementById('import-report');
  try {
    const r = await api('/api/clients/import/confirm', { method: 'POST', body: JSON.stringify({ rows: importPreviewRows }) });
    el.innerHTML = `<p class="pos">✓ تم استيراد ${r.imported} عميل${r.openingEntries ? ` (منهم ${r.openingEntries} برصيد افتتاحي)` : ''}${r.skipped ? ` — وتُرك ${r.skipped} صف به مشاكل` : ''}.</p>`;
    importPreviewRows = null;
    document.getElementById('import-clients-file').value = '';
    await loadClients();
  } catch (e) { el.innerHTML = '<p class="error">' + escapeHtml(e.message) + '</p>'; }
}


async function loadActivity() {
  try {
    const rows = await api('/api/activity');
    document.getElementById('activity-list').innerHTML = rows.length ? `<table><tr><th>الوقت</th><th>المستخدم</th><th>الإجراء</th><th>التفاصيل</th></tr>${rows.map(l => `<tr><td>${escapeHtml(new Date(l.created_at).toLocaleString('en-GB'))}</td><td>${escapeHtml(l.username)}</td><td>${escapeHtml(l.action)}</td><td class="desc">${escapeHtml(l.details)}</td></tr>`).join('')}</table>` : '<p class="muted">لا توجد أنشطة مسجلة بعد.</p>';
  } catch (e) { document.getElementById('activity-list').innerHTML = '<p class="error">' + escapeHtml(e.message) + '</p>'; }
}


let servicesRowsCache = [];
let editingServiceId = null;
async function loadServices() {
  const admin = isAdmin();
  
  document.getElementById('service-form-card').style.display = admin ? '' : 'none';
  const filter = document.getElementById('service-dept-filter')?.value || '';
  const rows = await api('/api/services' + (filter ? '?department=' + filter : ''));
  servicesRowsCache = rows;
  if (!rows.length) {
    document.getElementById('services-list').innerHTML = admin
      ? '<p class="muted">لا توجد خدمات في هذا القسم بعد — أضف أول خدمة من النموذج أعلاه.</p>'
      : '<p class="muted">لا توجد خدمات في هذا القسم بعد.</p>';
    return;
  }
  document.getElementById('services-list').innerHTML = admin
    ? `<table><tr><th>الخدمة</th><th>القسم</th><th>التكلفة</th><th>السعر</th><th></th></tr>${rows.map(s => `<tr><td class="desc">${escapeHtml(s.name)}</td><td><span class="tag">${escapeHtml(DEPT_LABEL[s.department] || '')}</span></td><td>${money(s.cost)}</td><td>${money(s.price)}</td><td><button class="btn ghost sm" onclick="editService(${s.id})">تعديل</button> <button class="btn danger sm" onclick="deleteService(${s.id})">حذف</button></td></tr>`).join('')}</table>`
    : `<table><tr><th>الخدمة</th><th>القسم</th><th>السعر على العميل</th></tr>${rows.map(s => `<tr><td class="desc">${escapeHtml(s.name)}</td><td><span class="tag">${escapeHtml(DEPT_LABEL[s.department] || '')}</span></td><td>${money(s.price)}</td></tr>`).join('')}</table>`;
}
document.getElementById('service-dept-filter').addEventListener('change', loadServices);
window.deleteService = async function (id) {
  const sv = (servicesRowsCache || []).find(x => x.id === id);
  const used = sv ? (sv.used_count || 0) : 0;
  const msg = used > 0
    ? 'هذه الخدمة مستخدمة في ' + used + ' قيد مسجل — ستُزال من القوائم فقط، وتبقى القيود المسجلة باسمها وترحيلها كما هي. حذف الخدمة؟'
    : 'حذف هذه الخدمة؟';
  if (!await uiConfirm(msg)) return;
  try { await api('/api/services/' + id, { method: 'DELETE' }); loadServices(); }
  catch (e) { uiAlert(e.message); }
};
window.editService = function (id) {
  const sv = (servicesRowsCache || []).find(x => x.id === id);
  if (!sv) return;
  editingServiceId = id;
  const form = document.getElementById('service-form');
  form.elements.name.value = sv.name || '';
  form.elements.department.value = sv.department || 'audit';
  form.elements.description.value = sv.description || '';
  form.elements.cost.value = (sv.cost ?? '');
  form.elements.price.value = (sv.price ?? '');
  form.querySelector('button[type=submit]').textContent = 'حفظ التعديل';
  document.getElementById('service-cancel-edit').classList.remove('hidden');
  document.getElementById('service-form-card').scrollIntoView({ behavior: 'smooth', block: 'start' });
  form.elements.name.focus();
};
document.getElementById('service-cancel-edit').addEventListener('click', () => {
  editingServiceId = null;
  const form = document.getElementById('service-form');
  form.reset();
  form.querySelector('button[type=submit]').textContent = 'حفظ الخدمة';
  document.getElementById('service-cancel-edit').classList.add('hidden');
  document.getElementById('service-form-error').textContent = '';
});


document.getElementById('service-form').addEventListener('submit', async e => {
  e.preventDefault();
  const errEl = document.getElementById('service-form-error');
  const form = e.target;
  const nameEl = form.elements.name, costEl = form.elements.cost, priceEl = form.elements.price;
  const fail = (msg, el) => { errEl.textContent = msg; el.focus(); if (el.select) el.select(); };
  errEl.textContent = '';
  const name = (nameEl.value || '').trim();
  if (!name) return fail('اكتب اسم الخدمة أولاً — الحقل فارغ.', nameEl);
  if (costEl.value === '' || costEl.value === null || isNaN(Number(costEl.value)) || Number(costEl.value) < 0)
    return fail('أدخل التكلفة على المكتب — رقم صفر أو أكثر (اكتب 0 إذا لم توجد تكلفة).', costEl);
  if (priceEl.value === '' || priceEl.value === null || isNaN(Number(priceEl.value)) || Number(priceEl.value) < 0)
    return fail('أدخل السعر على العميل — رقم صفر أو أكثر.', priceEl);
  const fd = new FormData(form); const b = Object.fromEntries(fd.entries());
  b.name = name;
  try {
    if (editingServiceId) {
      await api('/api/services/' + editingServiceId, { method: 'PUT', body: JSON.stringify(b) });
      editingServiceId = null;
      form.querySelector('button[type=submit]').textContent = 'حفظ الخدمة';
      document.getElementById('service-cancel-edit').classList.add('hidden');
    } else {
      await api('/api/services', { method: 'POST', body: JSON.stringify(b) });
    }
    errEl.textContent = '';
    form.reset();
    nameEl.focus();
    loadServices();
  } catch (err) { errEl.textContent = err.message; }
});


async function loadPermissionsSummary(elId) {
  const el = document.getElementById(elId);
  if (!el) return;
  try {
    const s = await api('/api/permissions/summary');
    const allowed = s.allowed || [];
    const denied = s.denied || [];
    el.innerHTML = `<p class="muted small">الدور الحالي: <b>${s.role === 'admin' ? 'مدير' : 'محاسب'}</b> — ملخص ما يستطيع حساب المحاسب رؤيته وفعله وما لا يستطيع:</p>
    <div class="grid2"><div><h4 class="small perm-allowed" style="margin:0 0 4px">✓ يستطيع</h4><ul class="perm-list">${allowed.map(x => `<li>${escapeHtml(x)}</li>`).join('') || '<li>—</li>'}</ul></div>
    <div><h4 class="small perm-denied" style="margin:0 0 4px">✕ لا يستطيع</h4><ul class="perm-list">${denied.map(x => `<li>${escapeHtml(x)}</li>`).join('') || '<li>—</li>'}</ul></div></div>`;
  } catch (e) { el.innerHTML = '<p class="error">' + escapeHtml(e.message) + '</p>'; }
}

let usersCache = [];
let editingUserId = null;
async function loadUsers() {
  loadPermissionsSummary('users-perm-summary');
  try {
    const users = await api('/api/users');
    usersCache = users;
    document.getElementById('users-list').innerHTML = `<table><tr><th>اسم المستخدم</th><th>الدور</th><th>الحالة</th><th>تاريخ الإنشاء</th><th></th></tr>${users.map(u => `<tr><td>${escapeHtml(u.username)}</td><td>${u.role === 'admin' ? 'مدير' : 'محاسب'}</td><td>${Number(u.active) === 0 ? '<span class="bd b-bad">معطّل</span>' : '<span class="bd b-ok">نشط</span>'}</td><td>${fmt(u.created_at)}</td><td><button class="btn ghost sm" onclick="editUser(${u.id})">تعديل</button> <button class="btn ghost sm" onclick="toggleUserActive(${u.id})">${Number(u.active) === 0 ? 'تفعيل' : 'تعطيل'}</button> <button class="btn danger sm" onclick="deleteUser(${u.id})">حذف</button></td></tr>`).join('')}</table>`;
  } catch (e) { document.getElementById('users-list').innerHTML = '<p class="error">' + escapeHtml(e.message) + '</p>'; }
}
window.editUser = function (id) {
  const u = (usersCache || []).find(x => x.id === id);
  if (!u) return;
  editingUserId = id;
  document.getElementById('user-edit-name').textContent = u.username;
  const form = document.getElementById('user-edit-form');
  form.elements.role.value = u.role || 'user';
  form.elements.password.value = '';
  form.elements.active.value = String(Number(u.active) === 0 ? 0 : 1);
  document.getElementById('user-edit-result').textContent = '';
  document.getElementById('user-edit-card').classList.remove('hidden');
  document.getElementById('user-edit-card').scrollIntoView({ behavior: 'smooth', block: 'start' });
};
document.getElementById('user-edit-cancel').addEventListener('click', () => {
  editingUserId = null;
  document.getElementById('user-edit-card').classList.add('hidden');
});
document.getElementById('user-edit-form').addEventListener('submit', async e => {
  e.preventDefault();
  if (!editingUserId) return;
  const form = e.target;
  const body = { role: form.elements.role.value, active: Number(form.elements.active.value) };
  if (form.elements.password.value) body.password = form.elements.password.value;
  try {
    await api('/api/users/' + editingUserId, { method: 'PUT', body: JSON.stringify(body) });
    document.getElementById('user-edit-result').textContent = 'تم حفظ التعديل.';
    editingUserId = null;
    document.getElementById('user-edit-card').classList.add('hidden');
    loadUsers();
  } catch (err) { document.getElementById('user-edit-result').textContent = err.message; }
});
window.toggleUserActive = async function (id) {
  const u = (usersCache || []).find(x => x.id === id);
  if (!u) return;
  const toActive = Number(u.active) === 0;
  if (!await uiConfirm(toActive ? ('تفعيل حساب «' + u.username + '»؟') : ('تعطيل حساب «' + u.username + '»؟ لن يستطيع الدخول حتى يُفعَّل من جديد.'))) return;
  try { await api('/api/users/' + id, { method: 'PUT', body: JSON.stringify({ active: toActive ? 1 : 0 }) }); loadUsers(); }
  catch (e) { uiAlert(e.message); }
};
window.deleteUser = async function (id) { if (!await uiConfirm('حذف هذا المستخدم؟')) return; try { await api('/api/users/' + id, { method: 'DELETE' }); loadUsers(); } catch (e) { uiAlert(e.message); } };
document.getElementById('user-form').addEventListener('submit', async e => {
  e.preventDefault();
  const fd = new FormData(e.target); const b = Object.fromEntries(fd.entries());
  try { await api('/api/users', { method: 'POST', body: JSON.stringify(b) }); e.target.reset(); loadUsers(); }
  catch (err) { uiAlert(err.message); }
});
document.getElementById('password-form').addEventListener('submit', async e => {
  e.preventDefault();
  const fd = new FormData(e.target);
  try { await api('/api/auth/change-password', { method: 'POST', body: JSON.stringify({ current: fd.get('current'), next: fd.get('next') }) }); document.getElementById('password-result').textContent = 'تم تغيير كلمة المرور بنجاح.'; e.target.reset(); }
  catch (err) { document.getElementById('password-result').textContent = err.message; }
});


function downloadBlob(blob, filename) {
  const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = filename; a.click();
  setTimeout(() => URL.revokeObjectURL(a.href), 5000);
}
async function exportJSON() {
  if (!isAdmin()) { uiAlert('تصدير البيانات للمدير فقط'); return; }
  const data = await api('/api/export');
  downloadBlob(new Blob([JSON.stringify(data, null, 2)], { type: 'application/json' }), 'accounting-export-' + todayISO() + '.json');
}
async function exportXLSX() {
  if (!isAdmin()) { uiAlert('تصدير البيانات للمدير فقط'); return; }
  try {
    const r = await fetch(serverUrl() + '/api/export/xlsx', { headers: { Authorization: 'Bearer ' + token() } });
    if (!r.ok) throw new Error('تعذر إنشاء ملف Excel');
    downloadBlob(await r.blob(), 'AF-PILLARS-export-' + todayISO() + '.xlsx');
    const el = document.getElementById('data-result');
    if (el) el.textContent = 'تم تصدير ملف Excel بنجاح.';
  } catch (e) { uiAlert(friendlyErr(e)); }
}
async function downloadBackup() {
  if (!isAdmin()) { uiAlert('تنزيل النسخة الاحتياطية للمدير فقط'); return; }
  let r;
  try {
    r = await fetch(serverUrl() + '/api/backup/download', { headers: { Authorization: 'Bearer ' + token() } });
  } catch (e) { throw new Error(friendlyErr(e)); }
  if (!r.ok) throw new Error('تعذر تنزيل النسخة الاحتياطية');
  downloadBlob(await r.blob(), 'office-backup-' + todayISO() + '.db');
  const el = document.getElementById('data-result');
  if (el) el.textContent = 'تم تنزيل النسخة الاحتياطية بنجاح.';
}
document.getElementById('export-btn').addEventListener('click', exportJSON);
document.getElementById('export-json-btn2').addEventListener('click', exportJSON);
document.getElementById('export-csv-btn').addEventListener('click', exportXLSX);
document.getElementById('backup-db-btn').addEventListener('click', async () => { try { await downloadBackup(); } catch (e) { uiAlert(e.message); } });

function fmtBackupTime(iso) {
  if (!iso) return '—';
  const d = new Date(iso);
  return d.toLocaleDateString('en-GB') + ' — ' + d.toLocaleTimeString('en-GB', { hour: '2-digit', minute: '2-digit' });
}
async function loadBackupList() {
  const listEl = document.getElementById('backup-list');
  const lastEl = document.getElementById('last-backup-time');
  try {
    const r = await api('/api/backup/list');
    const files = r.files || [];
    if (lastEl) lastEl.textContent = files.length ? fmtBackupTime(files[0].mtime) + ' (' + files[0].name + ')' : 'لا توجد نسخة بعد';
    if (listEl) {
      listEl.innerHTML = files.length ? '<p class="muted small" style="margin:4px 0">النسخ المحفوظة بجانب ملف البيانات:</p>' + files.slice(0, 7).map(f =>
        `<div class="row-between" style="padding:4px 0;border-bottom:1px solid var(--bd)"><span class="small">${escapeHtml(f.name)} — ${fmtBackupTime(f.mtime)} — ${Math.round((f.size || 0) / 1024)} كيلوبايت</span><button class="btn ghost sm" onclick="restoreFromBackup('${escapeHtml(f.name)}')">استعادة هذه النسخة</button></div>`).join('') : '<p class="muted small">لا توجد نسخ احتياطية بعد.</p>';
    }
  } catch (e) {
    if (lastEl) lastEl.textContent = 'تعذّر التحقق';
    if (listEl) listEl.innerHTML = '<p class="muted small">تعذّر عرض النسخ الاحتياطية.</p>';
  }
}
document.getElementById('backup-now-btn').addEventListener('click', async () => {
  const el = document.getElementById('data-result');
  try {
    const r = await api('/api/backup/now', { method: 'POST' });
    if (el) el.textContent = 'تم إنشاء نسخة احتياطية الآن (' + r.name + ').';
    loadBackupList();
  } catch (e) { uiAlert(e.message); }
});
async function doRestoreRequest(body, isRaw) {
  const r = await fetch(serverUrl() + (isRaw ? '/api/backup/restore' : '/api/backup/restore-file'), {
    method: 'POST',
    headers: { ...(isRaw ? { 'Content-Type': 'application/octet-stream' } : { 'Content-Type': 'application/json' }), ...(token() ? { Authorization: 'Bearer ' + token() } : {}) },
    body
  });
  const data = await r.json().catch(() => ({}));
  if (!r.ok) throw new Error(data.error || ('خطأ ' + r.status));
  return data;
}
window.restoreFromBackup = async function (name) {
  if (!(await uiConfirm('استعادة النسخة «' + name + '»؟\nستستبدل البيانات الحالية ببيانات هذه النسخة (مع حفظ نسخة أمان من الحالي أولًا)، ثم يُعاد تشغيل البرنامج.'))) return;
  try {
    await doRestoreRequest(JSON.stringify({ name }), false);
    await uiAlert('تمت الاستعادة بنجاح — سيُعاد تشغيل البرنامج الآن ليفتح البيانات المستعادة.');
    if (window.desktopBridge && window.desktopBridge.restartApp) await window.desktopBridge.restartApp();
  } catch (e) { uiAlert(e.message); }
};
document.getElementById('restore-btn').addEventListener('click', async () => {
  const f = document.getElementById('restore-file').files[0];
  if (!f) return uiAlert('اختر ملف النسخة الاحتياطية أولاً');
  if (!(await uiConfirm('استعادة النسخة «' + f.name + '»؟\nستستبدل البيانات الحالية ببيانات هذه النسخة (مع حفظ نسخة أمان من الحالي أولًا)، ثم يُعاد تشغيل البرنامج.'))) return;
  try {
    const buf = await f.arrayBuffer();
    await doRestoreRequest(buf, true);
    await uiAlert('تمت الاستعادة بنجاح — سيُعاد تشغيل البرنامج الآن ليفتح البيانات المستعادة.');
    if (window.desktopBridge && window.desktopBridge.restartApp) await window.desktopBridge.restartApp();
  } catch (e) { uiAlert(e.message); }
});
async function importFile(file) {
  const data = JSON.parse(await file.text());
  const r = await api('/api/import', { method: 'POST', body: JSON.stringify(data) });
  return r;
}
document.getElementById('import-btn').addEventListener('click', async () => {
  const f = document.getElementById('import-file').files[0]; if (!f) return uiAlert('اختر ملفًا أولاً');
  try { const r = await importFile(f); document.getElementById('import-result').textContent = `تم الاستيراد: عملاء ${r.clients}، خدمات ${r.services}، قيود ${r.ledger}`; loadClients(); loadServices(); }
  catch (e) { uiAlert(e.message); }
});
document.getElementById('import-btn2').addEventListener('click', async () => {
  const f = document.getElementById('import-file2').files[0]; if (!f) return uiAlert('اختر ملفًا أولاً');
  try { const r = await importFile(f); document.getElementById('data-result').textContent = `تم الاستيراد: عملاء ${r.clients}، خدمات ${r.services}، قيود ${r.ledger}`; loadClients(); loadServices(); }
  catch (e) { uiAlert(e.message); }
});


function isCentralUrl(u) { return !!u && !/local|127\.0\.0\.1/i.test(u); }

document.getElementById('setup-reset-btn').addEventListener('click', async () => {
  if (!await uiConfirm('ستُعاد شاشة الإعداد الأولى — اختر طريقة العمل من جديد. متابعة؟')) return;
  try { await window.desktopBridge.setupReset(); } catch (e) { uiAlert('تعذّرت إعادة الإعداد. أعد تشغيل البرنامج.'); }
});
async function refreshModeUI() {
  const url = serverUrl();
  const central = isCentralUrl(url);
  document.getElementById('mode-standalone').checked = !central;
  document.getElementById('mode-central').checked = central;
  document.getElementById('central-url-row').classList.toggle('hidden', !central);
  document.getElementById('mode-status').textContent = central
    ? 'الحالي: جميع الأجهزة معًا — سجّل دخولك من أي جهاز وستجد كل شيء كما تركته.'
    : 'الحالي: هذا الجهاز فقط.';
  
  
  try {
    const st = await (window.desktopBridge && window.desktopBridge.setupGetState ? window.desktopBridge.setupGetState() : null);
    const m = st && st.choice && st.choice.mode;
    const statusEl = document.getElementById('setup-mode-status');
    if (statusEl) {
      statusEl.textContent = m === 'shared'
        ? 'طريقة عمل البرنامج الحالية: فولدر مشترك على الشبكة' + (st.choice.dataDir ? ' (' + st.choice.dataDir + ')' : '') + '.'
        : m === 'server'
          ? 'طريقة عمل البرنامج الحالية: هذا الجهاز هو سيرفر المكتب.'
          : m === 'employee'
            ? 'طريقة عمل البرنامج الحالية: جهاز موظف — متصل بسيرفر المكتب.'
            : 'طريقة عمل البرنامج الحالية: هذا الجهاز فقط.';
    }
    const showRadios = !m || m === 'employee';
    const so = document.getElementById('mode-standalone');
    const ce = document.getElementById('mode-central');
    if (so && so.closest('label')) so.closest('label').style.display = showRadios ? '' : 'none';
    if (ce && ce.closest('label')) ce.closest('label').style.display = showRadios ? '' : 'none';
    document.getElementById('server-form').style.display = showRadios ? '' : 'none';
    if (!showRadios) {
      document.getElementById('mode-status').textContent = m === 'shared'
        ? 'الحالي: فولدر مشترك على الشبكة — كل الأجهزة تفتح نفس الملف.'
        : 'الحالي: هذا الجهاز هو سيرفر المكتب.';
    }
  } catch (e) {}
}
async function loadSettings() {
  syncMotionSwitch();
  refreshModeUI();
  const s = await api('/api/settings');
  const f = document.getElementById('settings-form');
  for (const k of ['name', 'logo_text', 'phone', 'address', 'email', 'tax_no', 'bank_account', 'payment_methods']) f.elements[k].value = s[k] || '';
  document.getElementById('logo-preview').innerHTML = s.logo_image ? `<img src="${escapeHtml(s.logo_image)}" style="max-width:120px;max-height:60px;object-fit:contain">` : '<span class="muted small">لا توجد صورة لوجو بعد.</span>';
  document.getElementById('server-url-input').value = serverUrl();
  loadPaymentMethodsManage();
  loadBackupList();
  loadExpenseItemsManage();
  loadEntryTypesManage();
  loadPermissionsSummary('perm-summary');
}


async function loadExpenseItemsManage() {
  const el = document.getElementById('expense-items-list');
  if (!el) return;
  let items;
  try { const d = await api('/api/expense-items'); items = d.rows || d; } catch (e) { el.innerHTML = '<p class="error">' + escapeHtml(e.message) + '</p>'; return; }
  expenseItemsCache = items;
  el.innerHTML = items.length ? `<div class="tw"><table><tr><th>البند</th><th>التصنيف</th><th></th></tr>${items.map(x => `<tr><td><input id="ei-name-${x.id}" value="${escapeHtml(x.name)}" style="min-width:160px"></td><td><select id="ei-class-${x.id}" style="min-width:150px"><option value="operating"${x.class === 'operating' ? ' selected' : ''}>تشغيلي</option><option value="ga"${x.class === 'ga' ? ' selected' : ''}>عمومي وإداري</option></select></td><td><button class="btn sm" onclick="saveExpenseItem(${x.id})">حفظ</button> <button class="btn danger sm" onclick="deleteExpenseItem(${x.id})">حذف</button></td></tr>`).join('')}</table></div>` : '<p class="muted">لا توجد بنود بعد — أضف أول بند من النموذج أدناه.</p>';
}
window.saveExpenseItem = async function (id) {
  const name = document.getElementById('ei-name-' + id).value.trim();
  const cls = document.getElementById('ei-class-' + id).value;
  if (!name) return uiAlert('اكتب اسم البند أولاً');
  try { await api('/api/expense-items/' + id, { method: 'PUT', body: JSON.stringify({ name, class: cls }) }); document.getElementById('ei-result').textContent = 'تم الحفظ.'; loadExpenseItemsManage(); }
  catch (e) { document.getElementById('ei-result').textContent = e.message; }
};
window.deleteExpenseItem = async function (id) {
  const it = (expenseItemsCache || []).find(x => x.id === id);
  const used = it ? (it.used_count || 0) : 0;
  const msg = used > 0
    ? 'هذا البند مستخدم في ' + used + ' قيد مسجل — سيُزال من القوائم المنسدلة فقط، وتبقى القيود المسجلة باسمها وترحيلها كما هي. حذف البند؟'
    : 'حذف هذا البند؟ سيختفي من القوائم المنسدلة.';
  if (!await uiConfirm(msg)) return;
  try { await api('/api/expense-items/' + id, { method: 'DELETE' }); loadExpenseItemsManage(); }
  catch (e) { uiAlert(e.message); }
};
document.getElementById('ei-add-btn').addEventListener('click', async () => {
  const name = document.getElementById('ei-new-name').value.trim();
  const cls = document.getElementById('ei-new-class').value;
  if (!name) return uiAlert('اكتب اسم البند أولاً');
  try {
    await api('/api/expense-items', { method: 'POST', body: JSON.stringify({ name, class: cls }) });
    document.getElementById('ei-new-name').value = '';
    document.getElementById('ei-result').textContent = 'تمت الإضافة — أخذ البند حساب أستاذ مستقلًا تلقائيًا.';
    loadExpenseItemsManage();
  } catch (e) { document.getElementById('ei-result').textContent = e.message; }
});



async function loadEntryTypesManage() {
  const el = document.getElementById('entry-types-list');
  if (!el) return;
  let rows;
  try { const d = await api('/api/entry-types'); rows = d.rows || []; } catch (e) { el.innerHTML = '<p class="error">' + escapeHtml(e.message) + '</p>'; return; }
  entryTypesCache = rows;
  for (const t of rows) TYPE_LABEL[t.key] = t.label;
  el.innerHTML = rows.length ? `<div class="tw"><table><tr><th>النوع</th><th>السلوك المحاسبي</th><th>قيود مسجلة</th><th></th></tr>${rows.map(t => `<tr><td><input id="et-name-${t.id}" value="${escapeHtml(t.label)}" style="min-width:160px">${t.is_builtin ? ' <span class="bd">أساسي</span>' : ''}</td><td>${escapeHtml(t.behavior_label || t.behavior)}</td><td>${t.usage || 0}</td><td style="white-space:nowrap"><button class="btn sm" onclick="saveEntryTypeName(${t.id})">حفظ الاسم</button>${t.is_builtin ? '' : ` <button class="btn danger sm" onclick="deleteEntryType(${t.id})">حذف</button>`}</td></tr>`).join('')}</table></div>` : '<p class="muted">لا توجد أنواع بعد.</p>';
}
window.saveEntryTypeName = async function (id) {
  const label = document.getElementById('et-name-' + id).value.trim();
  if (!label) return uiAlert('اكتب اسم النوع أولاً');
  try {
    await api('/api/entry-types/' + id, { method: 'PUT', body: JSON.stringify({ label }) });
    document.getElementById('et-result').textContent = 'تم حفظ الاسم الجديد — ظهر فورًا في اليومية والدفتر والكشف والتقارير.';
    await loadEntryTypes(true);
    loadEntryTypesManage();
  } catch (e) { document.getElementById('et-result').textContent = e.message; }
};
window.deleteEntryType = async function (id) {
  const t = (entryTypesCache || []).find(x => x.id === id);
  const n = t ? (t.usage || 0) : 0;
  if (n > 0) { uiAlert('لا يمكن حذف هذا النوع — عليه ' + n + ' قيد مسجل. ألغِ القيود أو غيّر نوعها أولاً.'); return; }
  if (!await uiConfirm('حذف نوع القيد «' + (t ? t.label : '') + '» نهائيًا؟')) return;
  try { await api('/api/entry-types/' + id, { method: 'DELETE' }); await loadEntryTypes(true); loadEntryTypesManage(); }
  catch (e) { uiAlert(e.message); }
};
document.getElementById('et-add-btn').addEventListener('click', async () => {
  const label = document.getElementById('et-new-label').value.trim();
  const behavior = document.getElementById('et-new-behavior').value;
  if (!label) return uiAlert('اكتب اسم النوع أولاً');
  try {
    await api('/api/entry-types', { method: 'POST', body: JSON.stringify({ label, behavior }) });
    document.getElementById('et-new-label').value = '';
    document.getElementById('et-result').textContent = 'تمت إضافة النوع — ظهر فورًا في قائمة اليومية لجهته.';
    await loadEntryTypes(true);
    loadEntryTypesManage();
  } catch (e) { document.getElementById('et-result').textContent = e.message; }
});

async function loadPaymentMethodsManage() {
  const el = document.getElementById('pm-manage');
  if (!el) return;
  let methods;
  try { methods = await api('/api/payment-methods'); } catch (e) { el.innerHTML = '<p class="error">' + escapeHtml(e.message) + '</p>'; return; }
  el.innerHTML = methods.length ? `<div class="tw"><table><tr><th>طريقة الدفع</th><th>الرصيد الافتتاحي (ج.م.)</th><th>المحصّل عليها</th><th>الرصيد الحالي</th><th></th></tr>${methods.map(m => `<tr><td><input id="pm-name-${m.id}" value="${escapeHtml(m.name)}" style="min-width:140px"></td><td><input id="pm-open-${m.id}" type="text" inputmode="decimal" value="${money(m.opening_balance ?? 0)}" style="min-width:110px"></td><td>${money(m.collected ?? 0)}</td><td><b>${money(m.balance ?? 0)}</b></td><td><button class="btn sm" onclick="savePaymentMethod(${m.id})">حفظ</button> <button class="btn danger sm" onclick="deletePaymentMethod(${m.id})">حذف</button></td></tr>`).join('')}</table></div>` : '<p class="muted">لا توجد طرق دفع بعد.</p>';
}
window.savePaymentMethod = async function (id) {
  const name = document.getElementById('pm-name-' + id).value.trim();
  const opening = Number(String(document.getElementById('pm-open-' + id).value || '').replace(/,/g, '')) || 0;
  if (!name) return uiAlert('اكتب اسم طريقة الدفع أولاً');
  try { await api('/api/payment-methods/' + id, { method: 'PUT', body: JSON.stringify({ name, opening_balance: opening }) }); document.getElementById('pm-result').textContent = 'تم الحفظ.'; loadPaymentMethodsManage(); }
  catch (e) { document.getElementById('pm-result').textContent = e.message; }
};
window.deletePaymentMethod = async function (id) {
  if (!await uiConfirm('حذف طريقة الدفع هذه؟ (لا يمكن حذف طريقة عليها أي حركات مسجلة — تحصيل أو مصروف أو شراء أصل)')) return;
  try { await api('/api/payment-methods/' + id, { method: 'DELETE' }); loadPaymentMethodsManage(); }
  catch (e) { uiAlert(e.message); }
};
document.getElementById('pm-add-btn').addEventListener('click', async () => {
  const name = document.getElementById('pm-new-name').value.trim();
  const opening = Number(String(document.getElementById('pm-new-opening').value || '').replace(/,/g, '')) || 0;
  if (!name) return uiAlert('اكتب اسم طريقة الدفع أولاً');
  try {
    await api('/api/payment-methods', { method: 'POST', body: JSON.stringify({ name, opening_balance: opening }) });
    document.getElementById('pm-new-name').value = '';
    document.getElementById('pm-new-opening').value = '';
    document.getElementById('pm-result').textContent = 'تمت الإضافة.';
    loadPaymentMethodsManage();
  } catch (e) { document.getElementById('pm-result').textContent = e.message; }
});

document.addEventListener('change', e => { const t = e.target; if (t && t.type === 'file' && t.id) { const s = document.getElementById(t.id + '-name'); if (s) s.textContent = t.files && t.files.length ? t.files[0].name : ''; } });
let pendingLogo = null;
document.getElementById('logo-file').addEventListener('change', e => {
  const f = e.target.files[0]; if (!f) return;
  if (f.size > 200000) return uiAlert('صورة اللوجو كبيرة جدًا — استخدم صورة أصغر.');
  const rd = new FileReader();
  rd.onload = () => { pendingLogo = rd.result; document.getElementById('logo-preview').innerHTML = `<img src="${escapeHtml(pendingLogo)}" style="max-width:120px;max-height:60px;object-fit:contain">`; };
  rd.readAsDataURL(f);
});
document.getElementById('settings-form').addEventListener('submit', async e => {
  e.preventDefault();
  const fd = new FormData(e.target); const b = Object.fromEntries(fd.entries());
  if (pendingLogo) b.logo_image = pendingLogo;
  try { await api('/api/settings', { method: 'PUT', body: JSON.stringify(b) }); pendingLogo = null; await loadSettingsCache(); uiAlert('تم حفظ بيانات المكتب — ستظهر على الكشف والفاتورة والإيصال'); }
  catch (err) { uiAlert(err.message); }
});
['mode-standalone', 'mode-central'].forEach(id => document.getElementById(id).addEventListener('change', () => {
  const central = document.getElementById('mode-central').checked;
  document.getElementById('central-url-row').classList.toggle('hidden', !central);
  if (!central) document.getElementById('server-url-input').value = DEFAULT_SERVER;
}));
document.getElementById('server-form').addEventListener('submit', async e => {
  e.preventDefault();
  const central = document.getElementById('mode-central').checked;
  const url = central ? (document.getElementById('server-url-input').value.trim() || '') : DEFAULT_SERVER;
  if (central && !url) return uiAlert('اكتب عنوان الاتصال أولاً.');
  const statusEl = document.getElementById('server-status');
  if (central) {
    
    statusEl.textContent = 'جارٍ تأكيد الاتصال…';
    let ok = false;
    try {
      const ctrl = new AbortController();
      const timer = setTimeout(() => ctrl.abort(), 5000);
      try {
        const r = await fetch(url.replace(/\/$/, '') + '/api/health', { signal: ctrl.signal });
        const d = await r.json().catch(() => null);
        ok = r.ok && !!(d && d.ok);
      } finally { clearTimeout(timer); }
    } catch (err) { ok = false; }
    if (!ok) {
      statusEl.textContent = 'تعذّر الاتصال بهذا العنوان — تأكد من العنوان وأن الجهاز المركزي يعمل، ثم أعد المحاولة.';
      uiAlert('تعذّر الاتصال بهذا العنوان — تأكد من العنوان وأن الجهاز المركزي يعمل، ثم أعد المحاولة.');
      return;
    }
  }
  setServerUrl(url);
  try { if (window.desktopBridge && window.desktopBridge.setCentralServer) await window.desktopBridge.setCentralServer(url); } catch (err) {}
  statusEl.textContent = 'تم الحفظ — أعد تشغيل البرنامج.';
  uiAlert('تم الحفظ — أعد تشغيل البرنامج.');
  location.reload();
});
document.getElementById('test-server-btn').addEventListener('click', async () => {
  const url = document.getElementById('server-url-input').value.trim() || serverUrl();
  const el = document.getElementById('server-status');
  el.textContent = 'جارٍ تأكيد الاتصال…';
  try {
    const r = await fetch(url.replace(/\/$/, '') + '/api/health');
    const d = await r.json();
    el.textContent = d.ok ? 'الاتصال يعمل بنجاح.' : 'تعذّر الاتصال. تأكد من عنوان الاتصال ثم أعد المحاولة.';
  } catch (err) { el.textContent = 'تعذّر الاتصال. تأكد من عنوان الاتصال ثم أعد المحاولة.'; }
});


document.getElementById('reset-data-btn').addEventListener('click', () => {
  document.getElementById('reset-data-confirm').classList.remove('hidden');
  document.getElementById('reset-data-btn').classList.add('hidden');
  document.getElementById('reset-data-result').textContent = 'سيتم حذف كل العملاء والقيود والخدمات والكشوفات والمستندات نهائيًا — تأكد أنك نزّلت نسخة احتياطية أولاً.';
});
document.getElementById('reset-data-no').addEventListener('click', () => {
  document.getElementById('reset-data-confirm').classList.add('hidden');
  document.getElementById('reset-data-btn').classList.remove('hidden');
  document.getElementById('reset-data-result').textContent = '';
});
document.getElementById('reset-data-yes').addEventListener('click', async () => {
  const el = document.getElementById('reset-data-result');
  el.textContent = 'جارٍ المسح…';
  try {
    const r = await api('/api/admin/reset-data', { method: 'POST', body: JSON.stringify({}) });
    el.textContent = `تم المسح: عملاء ${r.deleted.clients}، قيود ${r.deleted.ledger}، خدمات ${r.deleted.services} — البرنامج الآن فاضٍ تمامًا.`;
    document.getElementById('reset-data-confirm').classList.add('hidden');
    document.getElementById('reset-data-btn').classList.remove('hidden');
    currentClient = null; currentClientId = null;
    loadClients(); loadServices(); loadPaymentMethodsManage();
  } catch (e) { el.textContent = e.message; }
});






const IS_SETUP_SCREEN = new URLSearchParams(location.search).get('setup') === '1';
if (IS_SETUP_SCREEN) {
  initFirstSetup();
} else {
  initAuth();
  if (token()) {
    api('/api/auth/me', { retries: 1, timeoutMs: 2500 }).then(me => {
      localStorage.setItem('office_user', me.user.username);
      localStorage.setItem('office_role', me.user.role);
      document.getElementById('auth-screen').classList.add('hidden');
      document.getElementById('app').classList.remove('hidden');
      document.getElementById('user-label').textContent = me.user.username + (me.user.role === 'admin' ? ' (مدير)' : ' (محاسب)');
      applyRole();
      loadSettingsCache().then(() => showPage('home'));
    }).catch((e) => {
      
      
      
      
      if (/غير مسموح/.test((e && e.message) || '')) {
        localStorage.removeItem('office_token'); localStorage.removeItem('office_role'); localStorage.removeItem('office_user');
      }
    });
  }
  loadServicesIntoSelect().catch(() => {});
}
