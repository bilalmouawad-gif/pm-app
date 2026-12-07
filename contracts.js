/* PM-App — contracts module (طلبات التعاقد / BOQ).
   One request = kind + project + header + meta (the kind's form) + items[].
   kind: contract | addendum | withdraw | escalation
   item = one cost-center line {id, type, cc_code, cc_name, description, unit, qty, price, note}
   Everything (buildings, activity search, old-items library) is scoped to the request's project.
   Output: Excel "BOQ" sheet in the contracts format, and a print/PDF = kind form + BOQ. */
(() => {
'use strict';
const PM = window.PM;
const { toast, esc, norm, today, loadScript, loadXLSX } = PM;
const S = () => PM.store;
const $ = (s, r = document) => r.querySelector(s);
const $$ = (s, r = document) => [...r.querySelectorAll(s)];

const UNITS = ['م3', 'م2', 'م.ط', 'عدد', 'طن', 'كجم', 'مقطوعية'];
// stages a request passes after Bilal sends it (patch 11); the date of each move is kept in meta.stages [{s, d}]
const STAGES = [['draft', 'عندي (مسودة)'], ['dc', 'DC'], ['tender', 'م. طه – تندر'], ['cost1', 'الكوست كنترول'],
  ['proc', 'التعاقدات'], ['cost2', 'الكوست كنترول (تاني)'], ['sign', 'توقيع المقاول'], ['done', '✅ خلص']];
const OLD_STAT = { sent: 'dc', approved: 'cost2', signed: 'done' };
const stageOf = r => OLD_STAT[r.status] || (STAGES.some(s => s[0] === r.status) ? r.status : 'draft');
const stageLabel = (s, kind) => s === 'proc' ? (kind === 'need' ? 'المشتريات' : 'التعاقدات') : (STAGES.find(x => x[0] === s) || STAGES[0])[1];
const stageOpts = (sel, kind) => STAGES.map(([k], i) =>
  `<option value="${k}"${k === sel ? ' selected' : ''}>${i && k !== 'done' ? i + '. ' : ''}${esc(stageLabel(k, kind))}</option>`).join('');
function stageSince(r) {
  const l = (r.meta?.stages || []).filter(x => x.s === stageOf(r)).pop();
  if (!l?.d) return '';
  const n = Math.round((Date.parse(today()) - Date.parse(l.d)) / 864e5);
  return n <= 0 ? 'من النهارده' : n === 1 ? 'من امبارح' : `من ${n} يوم`;
}
function setStage(r, s) { r.status = s; r.meta ||= {}; (r.meta.stages ||= []).push({ s, d: today() }); }
let stageFilter = '';
const HEAD = ['TYPE', 'Cost Center Code', 'Cost Center Name', 'البيان', 'الوحدة', 'الكمية', 'السعر الجديد', 'الإجمالى', 'ملاحـظـــــــــــــات'];
const WIDTHS = [30, 27.9, 46.9, 81.8, 7.1, 11.8, 11.2, 18.7, 27.9];
const EXCELJS = 'https://cdn.jsdelivr.net/npm/exceljs@4.4.0/dist/exceljs.min.js';
const WD_NOTE = 'يتم سحب الاعمال من ';
const LIBS = { h2c: 'https://cdn.jsdelivr.net/npm/html2canvas@1.4.1/dist/html2canvas.min.js',
  jspdf: 'https://cdn.jsdelivr.net/npm/jspdf@2.5.1/dist/jspdf.umd.min.js', zip: 'https://cdn.jsdelivr.net/npm/jszip@3.10.1/dist/jszip.min.js' };
// archive folders (same as the finished contract folders)
const FOLDERS = [['Descoped Contracts', 'عقود المقاولين المسحوب منهم'], ['DWG', 'الرسومات (PDF / DWG)'], ['MTR', 'اعتماد الخامات'], ['Other', 'مرفقات أخرى']];
const safeName = s => String(s || '').replace(/[\\/:*?"<>|]+/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 120);
const fmtSize = b => b > 1048576 ? (b / 1048576).toFixed(1) + ' MB' : Math.max(1, Math.ceil(b / 1024)) + ' KB';

// ---------- request kinds: form fields (from the old "نظام التعاقدات" site) ----------
const SIGS6 = ['مهندس التعاقدات', 'مدير المشروع', 'مدير ادارة التكاليف', 'مدير الحصر والمستخلصات', 'مدير المكتب الفنى', 'المدير المالي'];
const team = (p, who) => ['معماري', 'دراسات تربه', 'إنشائي', 'بنيه تحتيه', 'كهروميكانيكي', 'عام']
  .map((x, i) => ({ k: `${p}${i}`, l: `${who} – ${x}`, s: 1 }));
const KINDS = {
  contract: { label: 'طلب تعاقد', icon: '📋', hint: 'أعمال جديدة لمقاول', who: 'المقاول (لو معروف)',
    cost: 'التكلفة (إجمالي جدول الكميات)', sigs: SIGS6, secs: [
      { t: '📌 بيانات عامة', f: [{ k: 'address', l: 'عنوان المشروع', s: 1, w: 1 }, { k: 'scope', l: 'الأعمال (نطاق العمل)', t: 'area' },
        { k: 'duration', l: 'مدة التنفيذ المطلوبة', ph: 'مثال: 3 شهور' }, { k: 'site_ready', l: 'تاريخ جاهزية الموقع', t: 'date' }] },
      { t: '👷 فريق العمل بالمشروع', f: [{ k: 'owner', l: 'الشركة المالكة', s: 1, w: 1 }, ...team('d', 'استشاري التصميم'), ...team('s', 'استشاري الإشراف')] },
      { t: '📄 وصف البند – Fact Sheet', f: [{ k: 'general', l: 'وصف عام', t: 'area' }, { k: 'place', l: 'مكان المبنى – العدد' },
        { k: 'area', l: 'المساحة', ph: 'مثال: 12,900 م²' }] },
      { t: '📁 المستندات المرفقة', f: [{ k: 'issue', l: 'إصدار المستندات', t: 'sel', o: ['For Construction', 'For Tender'] },
        { k: 'mat_appr', l: 'اعتماد الخامات – رقم الاعتماد' },
        { k: 'docs', l: 'المستندات', t: 'check', o: ['الرسومات التصميمية المعتمدة', 'الرسومات التنفيذية المعتمدة', 'جداول الكميات', 'المواصفات الفنية المعتمدة', 'تقرير التربه'] }] },
      { t: '🏢 الشركات المرشحة من إدارة المشروع', f: [{ k: 'companies', t: 'companies' }] }] },
  addendum: { label: 'ملحق تعاقد', icon: '📎', hint: 'زيادة أو تعديل على عقد قائم', who: 'إسم المقاول',
    cost: 'قيمة ملحق التعاقد (إجمالي جدول الكميات)', sigs: SIGS6, secs: [
      { t: '📌 بيانات عامة', f: [{ k: 'owner', l: 'إسم الشركة المالكة', s: 1, w: 1 }] },
      { t: '📜 بيانات العقد الأصلي', f: [{ k: 'contract_name', l: 'إسم العقد', w: 1 }, { k: 'contract_date', l: 'تاريخ التعاقد', t: 'date' },
        { k: 'contract_value', l: 'إجمالي قيمة الأعمال', t: 'num' }, { k: 'contract_dur', l: 'مدة تنفيذ العقد', ph: 'مثال: 2 شهر' },
        { k: 'site_ready', l: 'تاريخ جاهزية الموقع', t: 'date' }] },
      { t: '📋 أسباب ملحق التعاقد', f: [{ k: 'reasons', l: 'علّم على السبب', t: 'check',
        o: ['كميات إضافية', 'أعمال إضافية', 'تعديل مواصفات', 'إلغاء أعمال', 'تعديل بند من بنود العقد', 'تعديل أسعار', 'أسباب أخرى'] },
        { k: 'reason_desc', l: 'وصف البند التعاقدي مع بيان السبب', t: 'area' }] },
      { t: '📝 بيانات ملحق التعاقد', f: [{ k: 'add_no', l: 'رقم ملحق التعاقد' }, { k: 'duration', l: 'مدة التنفيذ المطلوبة' },
        { k: 'add_desc', l: 'وصف ملحق العقد', t: 'area' }] },
      { t: '📁 المستندات المرفقة', f: [{ k: 'docs', l: 'المستندات', t: 'check',
        o: ['العقد الأصلي', 'آخر عقد أو ملحق', 'الأمر التغييري (V.O) معتمد من مدير المشروع', 'جداول الكميات', 'الرسومات التنفيذية المعتمدة', 'اعتماد الخامات'] }] }] },
  withdraw: { label: 'طلب سحب أعمال', icon: '↩️', hint: 'سحب أعمال من مقاول وإسنادها لمقاول تاني', who: 'المقاول المسند إليه الأعمال',
    cost: 'قيمة الأعمال المسحوبة (إجمالي جدول الكميات)', sigs: SIGS6, secs: [
      { t: '↩️ بيانات سحب الأعمال', f: [{ k: 'from', l: 'المقاول المسحوب منه الأعمال', w: 1, list: 1 },
        { k: 'from_contract', l: 'عقد / ملحق المقاول المسحوب منه' }, { k: 'from_date', l: 'تاريخ التعاقد', t: 'date' },
        { k: 'reason', l: 'سبب السحب', t: 'area' }, { k: 'scope', l: 'الأعمال المسحوبة (نطاق العمل)', t: 'area' },
        { k: 'start', l: 'تاريخ بدء التنفيذ', t: 'date' }, { k: 'duration', l: 'مدة التنفيذ المطلوبة' }] },
      { t: '📁 المستندات المرفقة', f: [{ k: 'docs', l: 'المستندات', t: 'check',
        o: ['عقد المقاول المسحوب منه الأعمال', 'إنذار / مخاطبة المقاول', 'حصر الأعمال المنفذة حتى تاريخه', 'جدول كميات الأعمال المسحوبة', 'موافقة مدير المشروع'] }] }] },
  escalation: { label: 'طلب علاوة أسعار', icon: '💰', hint: 'زيادة أسعار على الأعمال المتبقية', who: 'المقاول طالب العلاوة',
    cost: 'قيمة الأعمال المتبقية (إجمالي جدول الكميات)', sigs: ['مدير المكتب الفني', 'مدير قسم الحصر والمستخلصات', 'مدير المشروع', 'مدير التنفيذ'], secs: [
      { t: '📌 بيانات المشروع والتعاقد', f: [{ k: 'field', l: 'مجال الاعمال' }, { k: 'scope', l: 'نطاق الاعمال' },
        { k: 'contract_date', l: 'تاريخ التعاقد الاصلي', t: 'date' }, { k: 'contract_dur', l: 'مده تنفيذ العقد الاصلي' },
        { k: 'last_add_date', l: 'تاريخ اخر ملحق تعاقد', t: 'date' }, { k: 'last_add_no', l: 'رقم اخر ملحق تعاقد' },
        { k: 'adds_dur', l: 'مجموع مدد تنفيذ ملاحق العقود' }, { k: 'apply_date', l: 'تاريخ تطبيق العلاوة المقترحة', t: 'date' }] },
      { t: '💰 أسباب العلاوة', f: [{ k: 'reason', l: 'سبب مطالبة المقاول بعلاوة الاسعار', t: 'area' },
        { k: 'percent', l: 'نسبة العلاوة المقترحة %', t: 'num' }, { k: 'ir_works', l: 'تاريخ اخر IR يخص الاعمال محل التعاقد', t: 'date' },
        { k: 'ir_prev', l: 'تاريخ اخر IR يخص الاعمال التي تسبق البنود', t: 'date' }, { k: 'delay', l: 'اسباب التاخر (إن وجد)', t: 'area' }] },
      { t: '📎 المرفقات', f: [{ k: 'docs', l: 'المرفقات', t: 'check',
        o: ['العقود والملاحق السابقة الخاصة بالاعمال محل طلب العلاوة', 'جدول كميات الاعمال المنفذة حتى تاريخ المطالبة بالعلاوة',
          'جدول كميات الاعمال المتبقية التي سيتم تطبيق العلاوة عليها', 'اعتماد الاستشاري للوحات الورشة', 'اعتماد الاستشاري للخامات',
          'مطالبة كتابية من المقاول بعلاوة السعر'] }] }] },
  // purchases tab: material requisition (format of Bilal's "طلب إحتياج" sheet). No prices.
  need: { label: 'طلب إحتياج', icon: '🛒', hint: 'خامات من المخزن / المشتريات', who: 'المورد (اختياري)', need: 1,
    sigs: ['امين المخزن', 'المهندس المسؤول', 'مدير المكتب الفنى', 'مدير الحصر و المستخلصات', 'مدير المشروع', 'مدير التكاليف'], secs: [
      { t: '📌 بيانات الطلب', f: [{ k: 'supply_to', l: 'التوريد الى', s: 1, w: 1 }, { k: 'req_no', l: 'رقم الطلب' },
        { k: 'dept', l: 'الجهة الطالبة', s: 1 }, { k: 'use', l: 'لزوم استخدام', w: 1 }] }] }
};
const NEED_HEAD = ['م', 'كود الصنف', 'اسم ووصف الصنف', 'الوحدة', 'الكمية المطلوبه', 'رصيد المخزن', 'الكمية المعتمده من إدارة التكاليف', 'كود مركز التكلفة', 'الملاحظات'];
const NEED_W = [4, 11, 30, 6, 8, 7, 9, 13, 12];          // % of the page width
const KIND = k => KINDS[k] || KINDS.contract;
const STICKY = [...new Set(Object.values(KINDS).flatMap(K => K.secs.flatMap(s => s.f.filter(f => f.s).map(f => f.k))))];
const company = () => localStorage.getItem('pm_company') || 'شركة الخليل للتجارة والمقاولات';

const uid = () => (crypto.randomUUID ? crypto.randomUUID() : Date.now().toString(36) + Math.random().toString(36).slice(2));
const num = v => { const n = parseFloat(String(v ?? '').replace(/,/g, '')); return isFinite(n) ? n : 0; };
const money = n => num(n).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
const lineTotal = it => num(it.qty) * num(it.price);
const reqTotal = r => (r.items || []).reduce((s, it) => s + lineTotal(it), 0);
const actOf = code => String(code || '').split('-').slice(2).join('-');
const bldOf = code => String(code || '').split('-')[1] || '';
const isBld = b => /^\d{2}$/.test(b) && b !== '00';
const gkey = it => norm(it.description).replace(/\s+/g, ' ').trim() + '|' + norm(it.unit);
const fmtD = s => s && /^\d{4}-\d\d-\d\d$/.test(s) ? `${s.slice(8, 10)}/${s.slice(5, 7)}/${s.slice(0, 4)}` : (s || '');

let reqs = [], cur = null, projects = null, blds = [], sel = new Set(), qmap = {};
let saveTimer, chain = Promise.resolve(), wired = false;
let projFilter = localStorage.getItem('pm_ct_proj') || '', kindFilter = '';
// MODE: 'ct' = contracts tab (4 contract kinds), 'need' = purchases tab (طلب إحتياج only)
let MODE = 'ct';
const NEED = () => MODE === 'need';
const inMode = r => ((r.kind || 'contract') === 'need') === NEED();
const modeKinds = () => Object.entries(KINDS).filter(([k]) => (k === 'need') === NEED());
const fmtQ = n => num(n).toLocaleString('en-US', { maximumFractionDigits: 3 });
const qtySum = its => its.reduce((s, i) => s + num(i.qty), 0);
const lineShow = it => NEED() ? '' : money(lineTotal(it));
const sumShow = its => NEED() ? fmtQ(qtySum(its)) : money(its.reduce((s, i) => s + lineTotal(i), 0));

// ================= projects =================
async function ensureProjects() {
  if (!projects || !projects.length) {
    try { projects = (await S().ccProjects()) || []; }
    catch (e) { projects = []; toast('مش قادر أجيب المشاريع من الدليل: ' + e.message); }
  }
  // projects typed by hand in older requests
  for (const r of reqs) if (r.project_code && !projects.some(p => p.code === r.project_code))
    projects.push({ code: r.project_code, name_ar: r.project_name || r.project_code });
  return projects;
}
const projName = c => (projects || []).find(p => p.code === c)?.name_ar || c;
const projOpts = (selected, blankLabel) => `<option value="">${blankLabel}</option>` +
  (projects || []).map(p => `<option value="${esc(p.code)}"${p.code === selected ? ' selected' : ''}>${esc(p.code)} — ${esc(p.name_ar)}</option>`).join('') +
  `<option value="__manual">✎ كود مشروع يدوي…</option>`;

function manualProject() {
  const code = (prompt('كود المشروع (مثلاً 112)') || '').trim();
  if (!code) return null;
  const name = (prompt('اسم المشروع') || '').trim() || code;
  if (!projects.some(p => p.code === code)) projects.push({ code, name_ar: name });
  return code;
}

// ================= list =================
async function show(mode) {
  if (!wired) wire();
  mode = mode === 'need' ? 'need' : 'ct';
  if (mode !== MODE) { if (cur) { await flush(); cur = null; } MODE = mode; kindFilter = ''; }
  document.body.classList.toggle('mode-need', NEED());
  if (cur) return;                      // editor open: stay there
  try { reqs = await S().reqList(); } catch (e) { toast('خطأ: ' + e.message); reqs = []; }
  await ensureProjects();
  renderList();
}

function renderList() {
  $('#ct-listview').hidden = false; $('#ct-editor').hidden = true;
  $('#ct-proj-filter').innerHTML = projOpts(projFilter, 'كل المشاريع').replace(/<option value="__manual">.*?<\/option>/, '');
  $('#ct-kind-filter').innerHTML = [['', 'الكل'], ...modeKinds().map(([k, K]) => [k, `${K.icon} ${K.label}`])]
    .map(([k, l]) => `<button type="button" class="chip${kindFilter === k ? ' on' : ''}" data-kf="${k}">${l}</button>`).join('');
  $('#ct-new').setAttribute('aria-label', NEED() ? 'طلب إحتياج جديد' : 'طلب تعاقد جديد');
  const q = norm($('#ct-q').value.trim());
  $('#ct-stage-filter').innerHTML = `<option value="">كل الحالات</option><option value="open"${stageFilter === 'open' ? ' selected' : ''}>⏳ لسه ماخلصش</option>` +
    stageOpts(stageFilter, NEED() ? 'need' : 'contract');
  const rows = reqs.filter(r => inMode(r) && (!projFilter || r.project_code === projFilter) && (!kindFilter || (r.kind || 'contract') === kindFilter) &&
    (!stageFilter || (stageFilter === 'open' ? stageOf(r) !== 'done' : stageOf(r) === stageFilter)) &&
    (!q || norm([r.title, r.contractor, r.project_name, JSON.stringify(r.meta || {}), ...(r.items || []).map(i => i.description)].join(' ')).includes(q)));
  $('#dl-contractors').innerHTML = [...new Set(reqs.flatMap(r => [r.contractor, r.meta?.from]).filter(Boolean))].map(c => `<option value="${esc(c)}">`).join('');
  $('#ct-list').innerHTML = rows.length ? rows.map(r => {
    const K = KIND(r.kind), st = stageOf(r), since = stageSince(r);
    return `<div class="card ct-card k-${esc(r.kind || 'contract')}" data-id="${esc(r.id)}">
      <div class="t-body" data-act="open">
        <div class="ct-kind-line">${K.icon} ${K.label}${(r.kind === 'addendum' && r.meta?.add_no) || (r.kind === 'need' && r.meta?.req_no) ? ' رقم ' + esc(r.meta.add_no || r.meta.req_no) : ''}</div>
        <div class="t-title">${esc(r.title || 'طلب بدون اسم')}</div>
        <div class="meta">${r.contractor ? `<span>👷 ${esc(r.contractor)}</span>` : ''}${!projFilter && r.project_code ? `<span>🏗 ${esc(r.project_name || r.project_code)}</span>` : ''}
          <span>${(r.items || []).length} سطر</span>${r.kind === 'need' ? '' : `<b>${money(reqTotal(r))}</b>`}
          ${r.req_date ? `<span>${esc(PM.fmtDate(r.req_date))}</span>` : ''}</div>
        <div class="ct-stage-row"><select class="ct-stage st-${st}" data-act="stage" aria-label="حالة الطلب">${stageOpts(st, r.kind)}</select>
          ${since && st !== 'draft' ? `<small class="muted">${since}</small>` : ''}</div>
      </div>
      <div class="ct-card-act">
        <button class="btn small ghost" data-act="dup" title="نسخ">⧉</button>
        <button class="btn small ghost" data-act="xlsx" title="Excel">⬇</button>
        ${r.kind === 'need' ? '' : '<button class="btn small ghost" data-act="zip" title="ZIP">📦</button>'}
      </div></div>`;
  }).join('') : `<div class="empty"><b>📄</b>${reqs.length ? 'مفيش طلبات هنا' : 'مفيش طلبات لسه — دوس + وابدأ'}</div>`;
}

function openPick() {
  $('#ct-pick').hidden = false; $('#ct-pick-err').textContent = '';
  $('#ct-pick-proj').innerHTML = projOpts(projFilter, '— اختار المشروع —');
  $('#ct-kinds').innerHTML = modeKinds().map(([k, K]) =>
    `<button type="button" class="ct-kind-btn" data-k="${k}"><i>${K.icon}</i><b>${K.label}</b><small>${K.hint}</small></button>`).join('');
  if (!projects.length) $('#ct-pick-err').textContent = 'دليل مراكز التكلفة مش مرفوع — ارفعه من الإعدادات علشان المشاريع والعمارات تظهر، أو اختار "كود مشروع يدوي".';
  window.scrollTo(0, 0);
}

function blank(kind, pc) {
  const meta = {};
  const last = reqs.find(r => r.project_code === pc && r.meta && ((r.kind === 'need') === (kind === 'need')));   // reqs is newest-first
  if (last) for (const k of STICKY) if (last.meta[k]) meta[k] = last.meta[k];
  if (kind === 'need') { meta.supply_to ||= 'موقع ' + String(projName(pc)).replace(/^مشروع\s+/, ''); meta.dept ||= 'إدارة الانشاءات'; }
  return { kind, title: '', contractor: '', project_code: pc, project_name: projName(pc), status: 'draft', note: '',
    req_date: today(), items: [], meta };
}

// ================= editor =================
async function openEditor(r) {
  cur = JSON.parse(JSON.stringify(r));
  cur.kind = cur.kind || 'contract'; cur.meta = cur.meta || {};
  cur.items = (cur.items || []).map(it => ({ ...it, id: it.id || uid() }));
  $('#ct-pick').hidden = true;
  $('#ct-listview').hidden = true; $('#ct-editor').hidden = false; $('#ct-menu').hidden = true;
  $('#ct-title').value = cur.title || ''; $('#ct-contractor').value = cur.contractor || '';
  cur.status = stageOf(cur);
  $('#ct-status').innerHTML = stageOpts(cur.status, cur.kind); $('#ct-date').value = cur.req_date || '';
  $('#ct-note').value = cur.note || ''; $('#ct-saved').textContent = cur.id ? '' : 'جديد';
  $('#ct-kind').innerHTML = modeKinds().map(([k, K]) => `<option value="${k}">${K.icon} ${K.label}</option>`).join('');
  $('#ct-kind').value = cur.kind;
  clearAdd(true); sel = new Set(); qmap = {};
  window.scrollTo(0, 0);
  await ensureProjects();
  renderHead(); renderMeta(); renderFiles(); renderLines();
  if (cur.kind === 'need') loadCatalog();
  await loadBuildings();
}

function renderHead() {
  const K = KIND(cur.kind);
  $('#ct-kind-pill').textContent = `${K.icon} ${K.label}`;
  $('#ct-proj-name').textContent = cur.project_code ? `${cur.project_code} — ${cur.project_name || projName(cur.project_code)}` : 'اختار المشروع';
  $('#ct-who').textContent = K.who;
  $('#ct-project').innerHTML = projOpts(cur.project_code, '— اختار —');
}

function autoTitle() {
  const K = KIND(cur.kind), m = cur.meta;
  if (cur.kind === 'need') return [K.label + (m.req_no ? ` رقم ${m.req_no}` : ''), m.use, cur.project_name].filter(Boolean).join(' – ');
  const extra = cur.kind === 'addendum' && m.add_no ? ` رقم ${m.add_no}` : cur.kind === 'withdraw' && m.from ? ` من ${m.from}` : '';
  return [K.label + extra, cur.contractor, cur.project_name].filter(Boolean).join(' – ');
}

// ---- per-kind form ----
function fieldHtml(f) {
  const v = cur.meta[f.k];
  if (f.t === 'area') return `<label class="w">${esc(f.l)}<textarea data-m="${f.k}" rows="2">${esc(v || '')}</textarea></label>`;
  if (f.t === 'sel') return `<label>${esc(f.l)}<select data-m="${f.k}"><option value=""></option>${f.o.map(o => `<option${v === o ? ' selected' : ''}>${esc(o)}</option>`).join('')}</select></label>`;
  if (f.t === 'check') return `<div class="w ct-checks"><span>${esc(f.l)}</span>${f.o.map(o => `<label class="ck"><input type="checkbox" data-mc="${f.k}" value="${esc(o)}"${(v || []).includes(o) ? ' checked' : ''}><span>${esc(o)}</span></label>`).join('')}</div>`;
  if (f.t === 'companies') return `<div class="w">${(v || []).map((c, i) => `<div class="ct-co" data-i="${i}">
      <input data-cf="name" placeholder="اسم الشركة" value="${esc(c.name || '')}"><input data-cf="person" placeholder="اسم الشخص" value="${esc(c.person || '')}">
      <input data-cf="mobile" inputmode="tel" dir="ltr" placeholder="موبايل" value="${esc(c.mobile || '')}"><input data-cf="email" type="email" dir="ltr" placeholder="إيميل" value="${esc(c.email || '')}">
      <button type="button" class="x" data-co-del="${i}" aria-label="حذف">✕</button></div>`).join('')}
      <button type="button" class="btn small" data-co-add>+ إضافة شركة</button></div>`;
  const type = f.t === 'date' ? 'date' : f.t === 'num' ? 'number' : 'text';
  return `<label class="${f.w ? 'w' : ''}">${esc(f.l)}<input data-m="${f.k}" type="${type}"${f.t === 'num' ? ' inputmode="decimal" step="any"' : ''}${f.list ? ' list="dl-contractors"' : ''} placeholder="${esc(f.ph || '')}" value="${esc(v ?? '')}"></label>`;
}
const filled = f => { const v = cur.meta[f.k]; return Array.isArray(v) ? v.length > 0 : v !== undefined && v !== ''; };

function renderMeta() {
  const K = KIND(cur.kind), isNew = !cur.id;
  $('#ct-meta').innerHTML = K.secs.map((s, i) => `<details class="card pad ct-sec"${isNew && i === 0 ? ' open' : ''}>
    <summary><b>${s.t}</b><span class="muted" data-cnt="${i}">${s.f.filter(filled).length}/${s.f.length}</span></summary>
    <div class="ct-fields">${s.f.map(fieldHtml).join('')}</div></details>`).join('');
}
function updateCounts() {
  KIND(cur.kind).secs.forEach((s, i) => { const e = $(`#ct-meta [data-cnt="${i}"]`); if (e) e.textContent = `${s.f.filter(filled).length}/${s.f.length}`; });
}

function setNote(nv) {
  const old = cur.note || '';
  for (const it of cur.items) if ((it.note || '') === old) it.note = nv;   // carry to lines that had the old default
  cur.note = nv; $('#ct-note').value = nv; renderLines(); queueSave();
}

// ---- buildings of the project ----
async function loadBuildings() {
  blds = [];
  if (cur.project_code) { try { blds = await S().ccBuildings(cur.project_code); } catch { blds = []; } }
  blds = blds.map(b => ({ b: bldOf(b.code), label: (String(b.name_ar).split(' - ').pop() || bldOf(b.code)).trim() }))
    .sort((x, y) => (isBld(y.b) - isBld(x.b)) || x.b.localeCompare(y.b, 'en', { numeric: true }));
  renderBlds();
}

function renderBlds() {
  $('#ct-blds').innerHTML = blds.length
    ? blds.map(x => `<button type="button" class="chip${sel.has(x.b) ? ' on' : ''}${isBld(x.b) ? '' : ' minor'}" data-b="${esc(x.b)}">${esc(x.label)}</button>`).join('')
    : `<span class="muted">${cur.project_code ? 'مفيش عمارات للمشروع ده في الدليل — اكتب الأرقام تحت' : 'اختار المشروع الأول'}</span>`;
  renderQgrid();
}

function chosenBlds() {
  const manual = $('#ct-bld-manual').value.split(/[\s,،]+/).map(s => s.trim()).filter(Boolean);
  return [...new Set([...blds.map(x => x.b).filter(b => sel.has(b)), ...manual])];
}

function renderQgrid() {
  const list = chosenBlds();
  const lab = b => (blds.find(x => x.b === b) || {}).label || b;
  $('#ct-qgrid').innerHTML = list.map(b => `<label><span>${esc(lab(b))}</span>
    <input type="number" inputmode="decimal" step="any" data-q="${esc(b)}" value="${esc(qmap[b] ?? '')}" placeholder="${esc($('#ct-qall').value)}"></label>`).join('');
  $('#ct-add-btn').textContent = list.length ? `إضافة ${list.length} سطر` : 'إضافة السطور';
}

function clearAdd(all) {
  for (const id of ['#ct-desc', '#ct-price', '#ct-type', '#ct-icode', '#ct-stock', '#ct-act', '#ct-act-q', '#ct-qall', '#ct-lib-q']) $(id).value = '';
  $('#ct-lib').innerHTML = ''; $('#ct-act-res').innerHTML = ''; $('#ct-add-err').textContent = '';
  if (all) { $('#ct-unit').value = 'م3'; $('#ct-bld-manual').value = ''; }
  qmap = {}; renderUnits();
}

function renderUnits() {
  const u = $('#ct-unit').value;
  $('#ct-units').innerHTML = UNITS.map(x => `<button type="button" class="chip${x === u ? ' on' : ''}" data-u="${esc(x)}">${esc(x)}</button>`).join('');
}

// ---- library of previous items: same project only ----
function library() {
  const m = new Map();
  for (const r of [cur, ...reqs.filter(x => x.id !== cur.id && x.project_code === cur.project_code && inMode(x))]) for (const it of r.items || []) {
    const k = gkey(it); if (!it.description || m.has(k)) continue;
    m.set(k, { description: it.description, unit: it.unit, price: it.price, act: actOf(it.cc_code), type: it.type || '', icode: it.item_code || '',
      src: NEED() ? (r.meta?.use || r.title) : (r.contractor || r.title) });
  }
  return [...m.values()];
}

function libSearch(q) {
  const ws = norm(q).split(/\s+/).filter(Boolean);
  if (!ws.length) { $('#ct-lib').innerHTML = ''; return; }
  const hits = library().filter(x => { const d = norm(x.description); return ws.every(w => d.includes(w)); }).slice(0, 15);
  $('#ct-lib').innerHTML = hits.length ? hits.map((x, i) => `<button type="button" data-i="${i}">${esc(x.description)}
    <code>${esc(x.unit)} · ${NEED() ? esc(x.icode || '—') : money(x.price)} · ${esc(x.act)}${x.src ? ' · ' + esc(x.src) : ''}</code></button>`).join('')
    : `<div class="none">مفيش بند زي كده في طلبات ${esc(cur.project_name || 'المشروع ده')}</div>`;
  $('#ct-lib').onclick = e => {
    const b = e.target.closest('button[data-i]'); if (!b) return;
    fillAdd(hits[+b.dataset.i]); $('#ct-lib').innerHTML = ''; $('#ct-lib-q').value = '';
  };
}

function fillAdd(x) {
  $('#ct-desc').value = x.description || ''; $('#ct-unit').value = x.unit || '';
  $('#ct-price').value = x.price ?? ''; $('#ct-act').value = x.act || ''; $('#ct-type').value = x.type || '';
  $('#ct-icode').value = x.icode || x.item_code || '';
  renderUnits();
}

// ================= store items catalog (ERP report "أرصدة الأصناف") — requisitions only =================
let catalog = null;
async function loadCatalog(force) {
  if (catalog && !force) return catalog;
  try { catalog = (await S().itemsList()) || []; } catch (e) { catalog = []; toast('مش قادر أجيب أصناف المخزن: ' + e.message); }
  catInfo(); return catalog;
}
function catInfo() {
  const el = $('#ct-cat-info'); if (!el) return;
  if (!catalog || !catalog.length) { el.textContent = 'مفيش أصناف لسه — استورد تقرير "أرصدة الأصناف" من السيستم'; return; }
  const by = new Map();
  for (const x of catalog) { const s = by.get(x.store) || { n: 0, d: x.as_of }; s.n++; by.set(x.store, s); }
  el.textContent = [...by].map(([s, v]) => `${s || 'مخزن'}: ${v.n} صنف${v.d ? ' (' + fmtD(v.d) + ')' : ''}`).join(' · ');
}
// the store that belongs to the request's project (مخزن اتيكا <-> مشروع اتيكا)
function projStore() {
  const w = norm(String(cur?.project_name || '').replace(/^مشروع\s+/, '')).trim().split(/\s+/)[0];
  return w ? [...new Set((catalog || []).map(x => x.store))].find(s => norm(s).includes(w)) || '' : '';
}
let catHits = [];
function catSearch(q) {
  const box = $('#ct-cat-res'); q = q.trim();
  if (q.length < 2) { box.innerHTML = ''; catHits = []; return; }
  const ws = norm(q).split(/\s+/).filter(Boolean), mine = projStore();
  catHits = (catalog || []).filter(x => x.code.includes(q) || ws.every(w => norm(x.name).includes(w)))
    .sort((a, b) => (b.store === mine) - (a.store === mine)).slice(0, 20);
  box.innerHTML = catHits.length ? catHits.map((x, i) => `<button type="button" data-ci="${i}">${esc(x.name)}
    <code>${esc(x.code)} · ${esc(x.unit || '')} · رصيد ${fmtQ(x.balance)}${x.store ? ' · ' + esc(x.store) : ''}</code></button>`).join('')
    : `<div class="none">${(catalog || []).length ? 'مفيش صنف بالاسم أو الكود ده' : 'استورد أرصدة الأصناف الأول'}</div>`;
}
function catPick(x) {
  $('#ct-desc').value = x.name; $('#ct-unit').value = x.unit || ''; $('#ct-icode').value = x.code;
  $('#ct-stock').value = x.balance ?? ''; renderUnits();
  $('#ct-cat-res').innerHTML = ''; $('#ct-cat-q').value = ''; catHits = [];
}
const cellN = v => norm(v).replace(/[ـ\s]+/g, '');
function toIso(v) {
  if (v instanceof Date) return v.toISOString().slice(0, 10);
  const m = String(v || '').match(/(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{4})/);
  return m ? `${m[3]}-${m[2].padStart(2, '0')}-${m[1].padStart(2, '0')}` : null;
}
async function importItems(file) {
  try {
    toast('بقرا الأصناف…');
    await loadXLSX();
    const wb = XLSX.read(await file.arrayBuffer(), { type: 'array', cellDates: true });
    const out = new Map();
    for (const sn of wb.SheetNames) {
      const rows = XLSX.utils.sheet_to_json(wb.Sheets[sn], { header: 1, defval: '' });
      let col = null, asOf = null, store0 = '';
      for (const r of rows) {
        const hd = r.map(cellN);
        if (!col) {                                   // above the table: report date + store name
          for (const v of r) { if (!asOf) asOf = toIso(v); if (!store0 && /^مخزن/.test(String(v).trim())) store0 = String(v).trim(); }
          const ix = f => hd.findIndex(f);
          const code = ix(v => v === 'الكود' || v === 'كودالصنف'), name = ix(v => v === 'الصنف' || v === 'اسمالصنف');
          if (code >= 0 && name >= 0) col = { code, name, unit: ix(v => v === 'الوحده'), price: ix(v => v.includes('سعرالوحده')),
            store: ix(v => v === 'المخزن'), bal: ix(v => v.includes('المتاحه')) };
          continue;
        }
        const code = String(r[col.code] ?? '').trim(), name = String(r[col.name] ?? '').trim();
        if (!code || !name || cellN(code) === 'الكود') continue;      // repeated page headers / blanks
        const store = (col.store >= 0 && String(r[col.store]).trim()) || store0;
        const g = k => col[k] >= 0 ? r[col[k]] : '';
        out.set(store + '|' + code, { store, code, name, unit: String(g('unit') || '').trim() || null,
          price: g('price') === '' ? null : num(g('price')), balance: g('bal') === '' ? null : num(g('bal')), as_of: asOf });
      }
    }
    const rows = [...out.values()];
    if (!rows.length) return toast('مش لاقي عمودين "الكود" و"الصنف" في الملف');
    const stores = [...new Set(rows.map(r => r.store))];
    for (const s of stores) { toast(`بحفظ ${s || 'الأصناف'}…`); await S().itemsReplace(s, rows.filter(r => r.store === s)); }
    await loadCatalog(true);
    toast(`اتحفظ ${rows.length} صنف${stores[0] ? ' — ' + stores.join('، ') : ''}`);
  } catch (e) { console.error(e); toast('خطأ في ملف الأصناف: ' + e.message); }
}

// ---- activity search: only the project's cost centers ----
let actTimer;
async function actSearch(q) {
  if (q.trim().length < 2) { $('#ct-act-res').innerHTML = ''; return; }
  if (!cur.project_code) { $('#ct-act-res').innerHTML = '<div class="none">اختار المشروع الأول</div>'; return; }
  let rows = [];
  try { rows = await S().ccSearch(q.trim(), cur.project_code, 400); } catch (e) { $('#ct-act-res').innerHTML = `<div class="none">${esc(e.message)}</div>`; return; }
  // one row per activity suffix, with the name minus the building part
  const m = new Map();
  for (const r of rows) {
    const a = actOf(r.code); if (!a) continue;
    if (!m.has(a)) m.set(a, { a, name: String(r.name_ar).replace(/^.*?B\d+\s*[-.]\s*/i, '').trim() || r.name_ar, n: 0 });
    m.get(a).n++;
  }
  const out = [...m.values()].slice(0, 25);
  $('#ct-act-res').innerHTML = out.length ? out.map(x => `<button type="button" data-a="${esc(x.a)}">${esc(x.name)}<code>${esc(x.a)} · ${x.n} عمارة</code></button>`).join('')
    : `<div class="none">مفيش نتايج في دليل ${esc(cur.project_name || cur.project_code)}</div>`;
}

async function addLines() {
  const err = $('#ct-add-err'); err.textContent = '';
  const desc = $('#ct-desc').value.trim(), unit = $('#ct-unit').value.trim();
  const price = $('#ct-price').value, act = $('#ct-act').value.trim().replace(/^-+|-+$/g, ''), type = $('#ct-type').value.trim();
  const list = chosenBlds();
  if (!cur.project_code) return err.textContent = 'اختار المشروع';
  if (!desc) return err.textContent = 'اكتب البيان';
  if (!list.length) return err.textContent = 'اختار عمارة واحدة على الأقل';
  const qall = $('#ct-qall').value;
  const lines = list.map(b => ({ id: uid(), type, cc_code: act ? `${cur.project_code}-${b}-${act}` : `${cur.project_code}-${b}`,
    cc_name: '', description: desc, unit, qty: num(qmap[b] !== undefined && qmap[b] !== '' ? qmap[b] : qall), price: num(price), note: cur.note || '',
    ...(NEED() ? { item_code: $('#ct-icode').value.trim(), stock: $('#ct-stock').value.trim() } : {}) }));
  let missing = 0;
  try {
    const found = new Map((await S().ccLookup(lines.map(l => l.cc_code))).map(r => [r.code, r.name_ar]));
    for (const l of lines) { l.cc_name = found.get(l.cc_code) || ''; if (!l.cc_name) missing++; }
  } catch { missing = lines.length; }
  cur.items.push(...lines);
  clearAdd(false); renderQgrid(); renderLines(); queueSave();
  if (matchMedia('(pointer: fine)').matches) $(NEED() ? '#ct-cat-q' : '#ct-lib-q').focus();
  toast(`اتضاف ${lines.length} سطر` + (missing ? ` — ${missing} كود مش لاقي اسمه في الدليل` : ''));
}

// ---- lines grouped by description+unit ----
function groups() {
  const m = new Map();
  for (const it of cur.items) { const k = gkey(it); if (!m.has(k)) m.set(k, []); m.get(k).push(it); }
  return [...m.values()];
}

function renderLines() {
  $('#ct-lines').innerHTML = groups().map((its, gi) => {
    const p0 = its[0].price, same = its.every(i => num(i.price) === num(p0));
    const n0 = its[0].note || '', sameN = its.every(i => (i.note || '') === n0);
    return `<div class="card pad ct-group" data-g="${gi}">
      <textarea class="ct-gdesc" rows="2" data-f="description" aria-label="البيان">${esc(its[0].description)}</textarea>
      <div class="grid3">
        <label>الوحدة<input data-f="unit" value="${esc(its[0].unit)}"></label>
        ${NEED() ? `<label>كود الصنف<input data-f="item_code" dir="ltr" value="${esc(its[0].item_code || '')}"></label>
        <label>رصيد المخزن<input data-f="stock" type="number" inputmode="decimal" step="any" value="${esc(its[0].stock ?? '')}"></label>`
    : `<label>السعر<input data-f="price" type="number" inputmode="decimal" step="any" value="${same ? esc(p0) : ''}" placeholder="${same ? '' : 'أسعار مختلفة'}"></label>
        <label>TYPE<input data-f="type" value="${esc(its[0].type || '')}"></label>`}
      </div>
      <label>ملاحظات<input data-f="note" value="${sameN ? esc(n0) : ''}" placeholder="${sameN ? '' : 'ملاحظات مختلفة'}"></label>
      <div class="ct-rows">${its.map(it => `<div class="ct-row" data-id="${esc(it.id)}">
        <div class="ct-cc"><b>${esc(bldOf(it.cc_code) || '—')}</b><code>${esc(it.cc_code)}</code>
          <small class="${it.cc_name ? '' : 'warn'}">${esc(it.cc_name || 'الكود مش في الدليل')}</small></div>
        <input class="ct-qty" type="number" inputmode="decimal" step="any" value="${esc(it.qty)}" aria-label="الكمية">
        <span class="ct-lt"><span>${lineShow(it)}</span>${same || NEED() ? '' : `<small>@${money(it.price)}</small>`}</span>
        <button class="x" data-del="${esc(it.id)}" aria-label="حذف السطر">✕</button></div>`).join('')}</div>
      <div class="ct-gfoot"><span>${its.length} سطر · <b class="ct-gt">${sumShow(its)}</b>${NEED() ? ' ' + esc(its[0].unit) : ''}</span>
        <span><button class="btn small" data-gact="more">＋ عمارات تانية</button>
        <button class="btn small ghost danger" data-gact="del">حذف البند</button></span></div>
    </div>`;
  }).join('') || '<div class="empty"><b>🧱</b>لسه مفيش بنود — ضيف من فوق</div>';
  totals();
}

function totals() {
  $('#ct-count').textContent = `${cur.items.length} سطر · ${groups().length} بند`;
  if (NEED()) {
    const units = [...new Set(cur.items.map(i => i.unit))];
    $('#ct-total').textContent = units.length === 1 ? `${fmtQ(qtySum(cur.items))} ${units[0]}` : '';
  } else $('#ct-total').textContent = money(reqTotal(cur));
}

// ================= save =================
function queueSave() {
  $('#ct-saved').textContent = '…';
  clearTimeout(saveTimer); saveTimer = setTimeout(flush, 700);
}
function flush() {
  clearTimeout(saveTimer);
  if (!cur) return chain;
  const snap = cur;
  chain = chain.then(async () => {
    const row0 = { ...snap, title: snap.title?.trim() || autoTitle() || 'طلب بدون اسم' };
    try {
      const row = await S().reqSave(row0);
      if (!snap.id && row?.id) snap.id = row.id;
      const copy = JSON.parse(JSON.stringify({ ...row0, id: snap.id, updated_at: row?.updated_at || new Date().toISOString() }));
      const i = reqs.findIndex(x => x.id === snap.id);
      if (i >= 0) reqs[i] = copy; else reqs.unshift(copy);
      if (cur === snap) $('#ct-saved').textContent = '✓ اتحفظ';
    } catch (e) { $('#ct-saved').textContent = '⚠ ما اتحفظش'; toast('خطأ في الحفظ: ' + e.message); }
  });
  return chain;
}

async function back() {
  await flush();
  cur = null;
  reqs.sort((a, b) => String(b.updated_at).localeCompare(String(a.updated_at)));
  renderList(); window.scrollTo(0, 0);
}

async function duplicate(r) {
  if (cur) await flush();
  const c = JSON.parse(JSON.stringify(r));
  delete c.id; delete c.created_at; delete c.updated_at; delete c.user_id;
  c.title = r.title ? r.title + ' (نسخة)' : ''; c.status = 'draft'; c.req_date = today();
  c.items = (c.items || []).map(it => ({ ...it, id: uid() }));
  if (c.meta) { c.meta.files = []; c.meta.stages = []; }
  cur = null;
  await openEditor(c); await flush();
  toast('اتنسخ — غيّر اللي محتاجه');
}

// ================= Excel =================
async function buildXlsx(r) {
  if (!window.ExcelJS) await loadScript(EXCELJS);
  const K = KIND(r.kind);
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('BOQ', {
    views: [{ rightToLeft: true, state: 'frozen', ySplit: 2 }],
    pageSetup: { orientation: 'landscape', paperSize: 9, fitToPage: true, fitToWidth: 1, fitToHeight: 0,
      margins: { left: .25, right: .25, top: .4, bottom: .4, header: .2, footer: .2 } }
  });
  ws.pageSetup.printTitlesRow = '2:2';
  ws.columns = WIDTHS.map(w => ({ width: w }));
  const F = (size, bold) => ({ name: 'Dubai', size, bold: !!bold });
  const thin = { style: 'thin', color: { argb: 'FF000000' } };
  const border = { top: thin, left: thin, bottom: thin, right: thin };
  const green = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE2EFDA' } };
  const grey = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFD9D9D9' } };

  ws.mergeCells('B1:I1');
  const t = ws.getCell('B1');
  const title = r.title || '';
  t.value = [title.startsWith(K.label) ? '' : K.label, title, title.includes(r.project_name || '\u0000') ? '' : r.project_name].filter(Boolean).join(' — ');
  t.font = F(18, true); t.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
  ws.getRow(1).height = 36;

  const h = ws.getRow(2); h.values = HEAD; h.height = 30;
  h.eachCell(c => { c.font = F(12, true); c.border = border; c.fill = grey; c.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true }; });

  let row = 3;
  for (const it of r.items) {
    const x = ws.getRow(row);
    x.values = [it.type || '', it.cc_code || '', it.cc_name || '', it.description || '', it.unit || '', num(it.qty), num(it.price),
      { formula: `F${row}*G${row}`, result: lineTotal(it) }, it.note || ''];
    for (let col = 1; col <= 9; col++) {
      const c = x.getCell(col);
      c.font = F(11); c.border = border;
      c.alignment = { vertical: 'middle', wrapText: true, horizontal: col === 4 ? 'right' : 'center', readingOrder: 'rtl' };
      if (col === 2 || col === 3) c.fill = green;
      if (col >= 6 && col <= 8) c.numFmt = '#,##0.00';
    }
    row++;
  }
  const last = row - 1;
  ws.mergeCells(`A${row}:G${row}`);
  const tl = ws.getCell(`A${row}`); tl.value = 'الإجمالى'; tl.font = F(12, true); tl.alignment = { horizontal: 'center', vertical: 'middle' };
  const tv = ws.getCell(`H${row}`); tv.value = { formula: `SUM(H3:H${last})`, result: reqTotal(r) }; tv.numFmt = '#,##0.00'; tv.font = F(12, true);
  for (let c = 1; c <= 9; c++) { const cell = ws.getRow(row).getCell(c); cell.border = border; cell.fill = grey; }
  ws.pageSetup.printArea = `A1:I${row}`;

  return wb.xlsx.writeBuffer();
}

// ---- "طلب إحتياج" sheet: same layout as Bilal's sheet (title, 5 header rows, B..J table, total, 6 signatures) ----
async function buildNeedXlsx(r) {
  if (!window.ExcelJS) await loadScript(EXCELJS);
  const m = r.meta || {}, items = r.items || [];
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('طلب إحتياج', {
    views: [{ rightToLeft: true }],
    pageSetup: { orientation: 'landscape', paperSize: 9, fitToPage: true, fitToWidth: 1, fitToHeight: 0,
      margins: { left: .25, right: .25, top: .4, bottom: .4, header: .2, footer: .2 } }
  });
  ws.columns = [2, 5, 16, 45, 8, 11, 10, 14, 20, 30].map(w => ({ width: w }));
  const F = (size, bold) => ({ name: 'Dubai', size, bold: !!bold });
  const thin = { style: 'thin', color: { argb: 'FF000000' } };
  const border = { top: thin, left: thin, bottom: thin, right: thin };
  const grey = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFD9D9D9' } };
  const mid = { horizontal: 'center', vertical: 'middle', wrapText: true, readingOrder: 'rtl' };

  ws.mergeCells('B1:D1'); ws.getCell('B1').value = company(); ws.getCell('B1').font = F(11, true);
  ws.mergeCells('B3:J3');
  const t = ws.getCell('B3'); t.value = 'طلـــــب إحتيــــــاج'; t.font = F(20, true); t.alignment = mid;
  ws.getRow(3).height = 34;
  const hdr = [['التوريد الى', m.supply_to || ''], ['تاريخ الطلب', fmtD(r.req_date)], ['رقم الطلب', m.req_no || ''],
    ['الجهة الطالبة', m.dept || ''], ['لزوم استخدام', m.use || '']];
  hdr.forEach(([l, v], i) => {
    const row = 5 + i;
    ws.mergeCells(`D${row}:G${row}`);
    const a = ws.getCell(`C${row}`), b = ws.getCell(`D${row}`);
    a.value = l; a.font = F(12, true); a.fill = grey; a.border = border; a.alignment = mid;
    b.value = v; b.font = F(12); b.border = border; b.alignment = { ...mid, horizontal: 'right' };
    for (const c of ['E', 'F', 'G']) ws.getCell(`${c}${row}`).border = border;
  });

  const H = 11, h = ws.getRow(H); h.height = 45;
  NEED_HEAD.forEach((x, i) => { const c = h.getCell(i + 2); c.value = x; c.font = F(11, true); c.fill = grey; c.border = border; c.alignment = mid; });
  let row = H + 1;
  items.forEach((it, i) => {
    const x = ws.getRow(row);
    const vals = [i + 1, it.item_code || '', it.description || '', it.unit || '', num(it.qty), it.stock === '' || it.stock == null ? '' : num(it.stock), '', it.cc_code || '', it.note || ''];
    vals.forEach((v, j) => {
      const c = x.getCell(j + 2); c.value = v; c.font = F(11); c.border = border;
      c.alignment = { ...mid, horizontal: j === 2 || j === 8 ? 'right' : 'center' };
    });
    row++;
  });
  const units = [...new Set(items.map(i => i.unit))];
  const tr = ws.getRow(row);
  tr.getCell(4).value = 'المجموع'; tr.getCell(5).value = units.length === 1 ? units[0] : '';
  tr.getCell(6).value = items.length ? { formula: `SUM(F${H + 1}:F${row - 1})`, result: qtySum(items) } : 0;
  for (let c = 2; c <= 10; c++) { const cell = tr.getCell(c); cell.border = border; cell.fill = grey; cell.font = F(12, true); cell.alignment = mid; }
  row += 2;
  // signatures: B:C | D | E:F | G:H | I | J  (as in the original sheet)
  const sig = [['B', 'C', 'امين المخزن'], ['D', 'D', 'المهندس المسؤول'], ['E', 'F', 'مدير المكتب الفنى'],
    ['G', 'H', 'مدير الحصر و المستخلصات'], ['I', 'I', 'مدير المشروع'], ['J', 'J', 'مدير التكاليف']];
  for (const [a, b, l] of sig) {
    if (a !== b) { ws.mergeCells(`${a}${row}:${b}${row}`); ws.mergeCells(`${a}${row + 1}:${b}${row + 1}`); }
    const c = ws.getCell(`${a}${row}`); c.value = 'توقيع ' + l; c.font = F(11, true); c.alignment = mid; c.border = border; c.fill = grey;
    ws.getCell(`${a}${row + 1}`).border = border;
  }
  ws.getRow(row).height = 30; ws.getRow(row + 1).height = 45;
  ws.pageSetup.printArea = `A1:J${row + 1}`;
  return wb.xlsx.writeBuffer();
}

const reqName = r => safeName(r.title || '') || KIND(r.kind).label;
async function exportExcel(r) {
  if (!(r.items || []).length) return toast('مفيش بنود');
  toast('بجهز ملف الـ Excel…');
  deliver(new Blob([await (r.kind === 'need' ? buildNeedXlsx(r) : buildXlsx(r))],{ type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), reqName(r) + '.xlsx');
}

// ---- hand a file to the user: share sheet on the phone (needs a fresh tap), download on desktop ----
let readyFile = null;
function deliver(blob, name) {
  const file = new File([blob], name, { type: blob.type || 'application/octet-stream' });
  const mobile = /iPhone|iPad|Android/i.test(navigator.userAgent) || (navigator.maxTouchPoints > 1 && /Mac/.test(navigator.platform));
  if (mobile && navigator.canShare && navigator.canShare({ files: [file] })) {
    readyFile = file; $('#ct-ready-name').textContent = '✅ ' + name + ' (' + fmtSize(file.size) + ')'; $('#ct-ready').hidden = false; return;
  }
  const a = document.createElement('a'); a.href = URL.createObjectURL(file); a.download = name;
  document.body.appendChild(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(a.href), 15000);
  toast('اتنزل: ' + name);
}

// ================= print / PDF: kind form + BOQ =================
function formHtml(r) {
  const K = KIND(r.kind), m = r.meta || {}, total = reqTotal(r);
  const cell = (l, v) => `<th>${esc(l)}</th><td>${esc(v)}</td>`;
  const kv = pairs => {           // pairs: [label, value, wide?]
    let h = '', buf = [];
    const flush = () => { if (buf.length) h += `<tr>${buf.map(([l, v]) => cell(l, v)).join('')}${buf.length === 1 ? '<th></th><td></td>' : ''}</tr>`; buf = []; };
    for (const p of pairs) { if (p[2]) { flush(); h += `<tr><th>${esc(p[0])}</th><td colspan="3">${esc(p[1]).replace(/\n/g, '<br>')}</td></tr>`; } else { buf.push(p); if (buf.length === 2) flush(); } }
    flush(); return `<table class="pf-kv">${h}</table>`;
  };
  const val = f => f.t === 'date' ? fmtD(m[f.k]) : f.t === 'num' && m[f.k] !== undefined && m[f.k] !== '' ? money(m[f.k]) : (m[f.k] ?? '');
  let h = `<div class="pf"><div class="pf-head"><b>${esc(company())}</b><h1>${esc(K.label)}</h1><span>${esc(r.project_name || r.project_code || '')}</span></div>`;
  h += kv([['التاريخ', fmtD(r.req_date)], ['المشروع', r.project_name || r.project_code], [K.who, r.contractor || ''], ['اسم الطلب', r.title || '']]);
  for (const s of K.secs) {
    h += `<h2>${esc(s.t.replace(/^\S+\s/, ''))}</h2>`;
    const simple = s.f.filter(f => !['check', 'companies'].includes(f.t));
    if (simple.length) h += kv(simple.map(f => [f.l, val(f), f.t === 'area' || f.w]));
    for (const f of s.f.filter(f => f.t === 'check')) {
      const on = m[f.k] || [];
      h += `<table class="pf-tb"><tr><th>${esc(f.l)}</th><th class="n">مرفق</th><th class="n">غير مرفق</th></tr>${f.o.map(o =>
        `<tr><td>${esc(o)}</td><td class="n">${on.includes(o) ? '■' : '□'}</td><td class="n">${on.includes(o) ? '□' : '■'}</td></tr>`).join('')}</table>`;
    }
    for (const f of s.f.filter(f => f.t === 'companies')) {
      const cs = (m[f.k] || []).filter(c => c.name || c.person);
      const rows = cs.length ? cs : [{}, {}, {}];
      h += `<table class="pf-tb"><tr><th class="n">م</th><th>إسم الشركة</th><th>إسم الشخص</th><th>موبايل</th><th>إيميل</th></tr>${rows.map((c, i) =>
        `<tr><td class="n">${i + 1}</td><td>${esc(c.name || '')}</td><td>${esc(c.person || '')}</td><td class="ltr">${esc(c.mobile || '')}</td><td class="ltr">${esc(c.email || '')}</td></tr>`).join('')}</table>`;
    }
  }
  const cost = [[K.cost, money(total) + ' جنيه', 1]];
  if (r.kind === 'escalation' && num(m.percent)) cost.push([`قيمة العلاوة المقترحة (${num(m.percent)}%)`, money(total * num(m.percent) / 100) + ' جنيه', 1]);
  h += `<h2>التكلفة</h2>` + kv(cost);
  h += `<h2>الإعتمادات</h2><div class="pf-sigs">${K.sigs.map(s => `<div><b>${esc(s)}</b><span></span></div>`).join('')}</div></div>`;
  return h;
}

function boqHtml(r) {
  const K = KIND(r.kind);
  return `<div class="pb"><h1>جدول الكميات – BOQ — ${esc(K.label)} — ${esc(r.project_name || '')}</h1>
    <table><thead><tr>${HEAD.map(x => `<th>${esc(x)}</th>`).join('')}</tr></thead><tbody>
    ${(r.items || []).map(it => `<tr><td>${esc(it.type)}</td><td class="ltr">${esc(it.cc_code)}</td><td class="g">${esc(it.cc_name)}</td>
      <td class="d">${esc(it.description)}</td><td>${esc(it.unit)}</td><td>${money(it.qty)}</td><td>${money(it.price)}</td>
      <td>${money(lineTotal(it))}</td><td>${esc(it.note)}</td></tr>`).join('')}
    <tr class="tot"><td colspan="7">الإجمالى</td><td>${money(reqTotal(r))}</td><td></td></tr></tbody></table></div>`;
}

const PDF_CSS = `
.pdfpage{background:#fff;color:#000;direction:rtl;box-sizing:border-box;font-family:-apple-system,"SF Arabic","Segoe UI",Tahoma,Arial,sans-serif;line-height:1.35}
.pdfpage.portrait{width:794px;padding:30px 34px;font-size:12px}
.pdfpage.landscape{width:1123px;padding:22px 20px;font-size:10px}
.pdfpage table{width:100%;border-collapse:collapse}
.pdfpage th,.pdfpage td{border:1px solid #000;padding:4px 6px;vertical-align:middle}
.pdfpage .pf-head{display:flex;justify-content:space-between;align-items:center;margin-bottom:10px}
.pdfpage .pf-head b{border:2px solid #000;padding:5px 9px;font-size:11px}
.pdfpage .pf-head h1{margin:0;font-size:24px;text-decoration:underline}
.pdfpage .pf-head span{font-size:12px;font-weight:700}
.pdfpage h2{margin:8px 0 0;background:#d9d9d9;border:1px solid #000;border-bottom:0;text-align:center;font-size:13px;padding:4px}
.pdfpage .pf-kv th{width:22%;background:#eee;text-align:right}
.pdfpage .pf-kv td{text-align:right}
.pdfpage .pf-tb th{background:#eee;text-align:center}
.pdfpage .n{text-align:center;width:14%}
.pdfpage .ltr{direction:ltr;text-align:center}
.pdfpage .pf-sigs{display:grid;grid-template-columns:repeat(3,1fr)}
.pdfpage .pf-sigs div{border:1px solid #000;min-height:72px;padding:4px;text-align:center;display:flex;flex-direction:column;justify-content:space-between}
.pdfpage .pf-sigs span::before{content:"التوقيع";font-size:9px;color:#666}
.pdfpage .boq-title{font-size:14px;text-align:center;margin:0 0 6px}
.pdfpage table.boq th{background:#d9d9d9;font-weight:700;text-align:center}
.pdfpage table.boq td{text-align:center}
.pdfpage table.boq td.d{text-align:right}
.pdfpage table.boq td.g,.pdfpage table.boq td.c{background:#e2efda}
.pdfpage table.boq td.c{direction:ltr;white-space:nowrap}
.pdfpage tr.tot td{font-weight:700;background:#d9d9d9}
.pdfpage table.need{margin-top:10px;font-size:10.5px}
.pdfpage table.need th{font-size:10px}
.pdfpage table.need td.c{background:none;direction:ltr;white-space:nowrap}
.pdfpage .need-sigs{margin-top:14px;grid-template-columns:repeat(6,1fr)}
.pdfpage .need-sigs div{min-height:80px;font-size:10px}`;
const boqRow = it => `<tr><td>${esc(it.type)}</td><td class="c">${esc(it.cc_code)}</td><td class="g">${esc(it.cc_name)}</td>
  <td class="d">${esc(it.description)}</td><td>${esc(it.unit)}</td><td>${num(it.qty)}</td><td>${num(it.price)}</td>
  <td>${money(lineTotal(it))}</td><td>${esc(it.note)}</td></tr>`;

async function pdfLibs() {
  if (!window.jspdf) await loadScript(LIBS.jspdf);
}
function pageDiv(cls) { const d = document.createElement('div'); d.className = 'pdfpage ' + cls; $('#pdf-host').appendChild(d); return d; }

// Page -> canvas. First choice: let the browser itself draw the page (SVG foreignObject), so Arabic
// letters stay joined and right-aligned exactly like on screen. html2canvas is only a fallback:
// on iPhone (WebKit) it draws Arabic letter by letter (disconnected, misaligned).
const SCALE = 2;
let nativeOK = null;
function inkCount(ctx, w, h) {            // dark pixels on a sparse grid (0 => blank page)
  const d = ctx.getImageData(0, 0, w, h).data; let n = 0;
  for (let i = 0; i < d.length; i += 4 * 61) if (d[i] < 140) n++;
  return n;
}
async function snapNative(el) {
  const w = el.offsetWidth, h = el.offsetHeight;
  const body = new XMLSerializer().serializeToString(el);
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${w * SCALE}" height="${h * SCALE}" viewBox="0 0 ${w} ${h}">` +
    `<foreignObject x="0" y="0" width="${w}" height="${h}"><div xmlns="http://www.w3.org/1999/xhtml" style="width:${w}px;background:#fff">` +
    `<style>${PDF_CSS}</style>${body}</div></foreignObject></svg>`;
  const img = new Image();
  await new Promise((res, rej) => { img.onload = res; img.onerror = () => rej(new Error('svg render')); img.src = 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(svg); });
  const c = document.createElement('canvas'); c.width = w * SCALE; c.height = h * SCALE;
  const ctx = c.getContext('2d');
  const draw = () => { ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, c.width, c.height); ctx.drawImage(img, 0, 0, c.width, c.height); };
  draw();
  if (inkCount(ctx, c.width, c.height) < 30) { await new Promise(r => setTimeout(r, 150)); draw(); }   // Safari: 2nd paint
  if (inkCount(ctx, c.width, c.height) < 30) throw new Error('blank render');                          // also throws if tainted
  return c;
}
async function snap(el) {
  if (nativeOK !== false) {
    try { const c = await snapNative(el); nativeOK = true; return c; }
    catch (e) { nativeOK = false; console.warn('native page render failed, using html2canvas', e); }
  }
  if (!window.html2canvas) await loadScript(LIBS.h2c);
  return html2canvas(el, { scale: SCALE, backgroundColor: '#ffffff', logging: false });
}

// BOQ table split into A4-landscape pages (794px tall at 96dpi), header repeated on each page
function boqPages(r) {
  const K = KIND(r.kind), pages = [], LIM = 794;
  const cols = `<colgroup>${WIDTHS.map(w => `<col style="width:${(w / 2.633).toFixed(2)}%">`).join('')}</colgroup>`;
  let d, tb;
  const start = first => {
    d = pageDiv('landscape');
    d.innerHTML = `${first ? `<div class="boq-title">جدول الكميات – BOQ — ${esc(K.label)} — ${esc(r.project_name || '')}</div>` : ''}
      <table class="boq">${cols}<thead><tr>${HEAD.map(x => `<th>${esc(x)}</th>`).join('')}</tr></thead><tbody></tbody></table>`;
    tb = d.querySelector('tbody'); pages.push(d);
  };
  const add = html => {
    tb.insertAdjacentHTML('beforeend', html);
    if (d.offsetHeight > LIM && tb.rows.length > 1) { tb.lastElementChild.remove(); start(false); tb.insertAdjacentHTML('beforeend', html); }
  };
  start(true);
  for (const it of r.items || []) add(boqRow(it));
  add(`<tr class="tot"><td colspan="7">الإجمالى</td><td>${money(reqTotal(r))}</td><td></td></tr>`);
  return pages;
}

// "طلب إحتياج" on A4 landscape pages (794px tall at 1123px wide): header block, table (head repeated), total, signatures
function needPages(r) {
  const m = r.meta || {}, items = r.items || [], pages = [], LIM = 794;
  const cols = `<colgroup>${NEED_W.map(w => `<col style="width:${w}%">`).join('')}</colgroup>`;
  const head = `<div class="pf-head"><b>${esc(company())}</b><h1>طلب إحتياج</h1><span>${esc(r.project_name || r.project_code || '')}</span></div>
    <table class="pf-kv"><tr><th>التوريد الى</th><td>${esc(m.supply_to || '')}</td><th>تاريخ الطلب</th><td>${esc(fmtD(r.req_date))}</td></tr>
    <tr><th>رقم الطلب</th><td>${esc(m.req_no || '')}</td><th>الجهة الطالبة</th><td>${esc(m.dept || '')}</td></tr>
    <tr><th>لزوم استخدام</th><td colspan="3">${esc(m.use || '')}</td></tr></table>`;
  let d, tb;
  const start = first => {
    d = pageDiv('landscape');
    d.innerHTML = `${first ? head : ''}<table class="boq need">${cols}<thead><tr>${NEED_HEAD.map(x => `<th>${esc(x)}</th>`).join('')}</tr></thead><tbody></tbody></table>`;
    tb = d.querySelector('table.need tbody'); pages.push(d);
  };
  const add = html => {
    tb.insertAdjacentHTML('beforeend', html);
    if (d.offsetHeight > LIM && tb.rows.length > 1) { tb.lastElementChild.remove(); start(false); tb.insertAdjacentHTML('beforeend', html); }
  };
  start(true);
  items.forEach((it, i) => add(`<tr><td>${i + 1}</td><td class="c">${esc(it.item_code || '')}</td><td class="d">${esc(it.description)}</td>
    <td>${esc(it.unit)}</td><td>${fmtQ(it.qty)}</td><td>${it.stock === '' || it.stock == null ? '' : fmtQ(it.stock)}</td><td></td>
    <td class="c">${esc(it.cc_code)}</td><td class="d">${esc(it.note || '')}</td></tr>`));
  const units = [...new Set(items.map(i => i.unit))];
  add(`<tr class="tot"><td colspan="3">المجموع</td><td>${units.length === 1 ? esc(units[0]) : ''}</td><td>${fmtQ(qtySum(items))}</td><td colspan="4"></td></tr>`);
  const sigs = `<div class="pf-sigs need-sigs">${KINDS.need.sigs.map(s => `<div><b>توقيع ${esc(s)}</b><span></span></div>`).join('')}</div>`;
  d.insertAdjacentHTML('beforeend', sigs);
  if (d.offsetHeight > LIM) { d.lastElementChild.remove(); d = pageDiv('landscape'); d.innerHTML = sigs; pages.push(d); }
  return pages;
}

async function buildPdf(r, withForm) {
  await pdfLibs();
  const host = $('#pdf-host'); host.innerHTML = `<style>${PDF_CSS}</style>`;
  const pages = [];
  try {
    if (r.kind === 'need') { for (const d of needPages(r)) pages.push({ c: await snap(d), land: true }); }
    else if (withForm) {
      const d = pageDiv('portrait'); d.innerHTML = formHtml(r);
      const c = await snap(d), ph = Math.round(c.width * 297 / 210);
      if (c.height <= ph * 1.3) pages.push({ c, land: false });            // fits (shrunk a little if needed)
      else for (let y = 0; y < c.height; y += ph) {                      // long form: cut into pages
        const h = Math.min(ph, c.height - y), part = document.createElement('canvas');
        part.width = c.width; part.height = h; part.getContext('2d').drawImage(c, 0, y, c.width, h, 0, 0, c.width, h);
        pages.push({ c: part, land: false });
      }
    }
    if (r.kind !== 'need' && (r.items || []).length) for (const d of boqPages(r)) pages.push({ c: await snap(d), land: true });
  } finally { host.innerHTML = ''; }
  const { jsPDF } = window.jspdf;
  const pdf = new jsPDF({ unit: 'pt', format: 'a4', orientation: pages[0]?.land ? 'landscape' : 'portrait', compress: true });
  pages.forEach((p, i) => {
    if (i) pdf.addPage('a4', p.land ? 'landscape' : 'portrait');
    const W = pdf.internal.pageSize.getWidth(), H = pdf.internal.pageSize.getHeight();
    const k = Math.min(W / p.c.width, H / p.c.height), w = p.c.width * k, h = p.c.height * k;
    pdf.addImage(p.c.toDataURL('image/jpeg', 0.88), 'JPEG', (W - w) / 2, 0, w, h, undefined, 'FAST');
  });
  return pdf.output('blob');
}

let busy = false;
const job = fn => async (...a) => {
  if (busy) return toast('استنى… لسه بجهز الملف');
  busy = true;
  try { await fn(...a); } catch (e) { console.error(e); toast('خطأ: ' + e.message); } finally { busy = false; }
};

const exportPdf = job(async r => {
  toast('بجهز الـ PDF…');
  deliver(await buildPdf(r, true), reqName(r) + '.pdf');
});

// ZIP = folder named after the request: <name>.pdf (form + BOQ), BOQ .pdf, BOQ .xlsx, Descoped Contracts/, DWG/, MTR/
const exportZip = job(async r => {
  toast('بجهز الأرشيف…');
  if (!window.JSZip) await loadScript(LIBS.zip);
  const root = reqName(r), zip = new JSZip(), z = zip.folder(root);
  z.file(root + '.pdf', await buildPdf(r, true));
  if ((r.items || []).length) {
    toast('بجهز BOQ…');
    z.file('BOQ .pdf', await buildPdf(r, false));
    z.file('BOQ .xlsx', await buildXlsx(r));
  }
  for (const [f] of FOLDERS.slice(0, 3)) z.folder(f);
  const files = (r.meta && r.meta.files) || [];
  let i = 0;
  for (const f of files) {
    toast(`بجيب المرفقات ${++i}/${files.length}…`);
    const dir = z.folder(f.folder);
    let n = safeName(f.name) || 'file';
    while (dir.file(n)) n = n.replace(/(\.[^.]*)?$/, ' (2)$1');
    dir.file(n, await S().fileGet(f.key));
  }
  deliver(await zip.generateAsync({ type: 'blob', mimeType: 'application/zip' }), root + '.zip');
});

// ---- attachments (they become the ZIP folders) ----
function renderFiles() {
  const fs = cur.meta.files || [];
  $('#ct-files-cnt').textContent = fs.length ? `${fs.length} ملف` : '';
  $('#ct-files').innerHTML = FOLDERS.map(([f, l]) => {
    const mine = fs.filter(x => x.folder === f);
    return `<div class="ct-fold"><div class="ct-fold-h"><span><b>📁 ${esc(f)}</b><small>${esc(l)}</small></span>
      <button type="button" class="btn small" data-up="${esc(f)}">+ ملفات</button></div>
      ${mine.map(x => `<div class="ct-file"><span>${esc(x.name)}</span><small>${fmtSize(x.size || 0)}</small><button type="button" class="x" data-fdel="${esc(x.key)}" aria-label="حذف">✕</button></div>`).join('')}</div>`;
  }).join('') + '<p class="hint">الملفات بتترفع على حسابك وبتتحط في فولدرها جوه الـ ZIP. أقصى حجم للملف 50MB.</p>';
}

async function uploadFiles(folder, list) {
  if (!list.length) return;
  await flush();                                  // request needs an id first
  if (!cur.id) return toast('احفظ الطلب الأول');
  cur.meta.files ||= [];
  let i = 0;
  for (const file of list) {
    toast(`برفع ${++i}/${list.length}: ${file.name}`);
    const ext = (file.name.match(/\.[A-Za-z0-9]{1,6}$/) || [''])[0];
    try {
      const key = await S().filePut(`${cur.id}/${folder.replace(/\s+/g, '_')}/${Date.now()}-${Math.random().toString(36).slice(2, 8)}${ext}`, file);
      cur.meta.files.push({ folder, name: file.name, key, size: file.size });
      renderFiles(); queueSave();
    } catch (e) { toast(`ما اترفعش ${file.name}: ${e.message}`); return; }
  }
  toast(`اترفع ${list.length} ملف`);
}

// ================= import an existing BOQ sheet =================
async function importBOQ(file) {
  try {
    await loadXLSX();
    const wb = XLSX.read(await file.arrayBuffer(), { type: 'array' });
    const names = [...wb.SheetNames].sort((a, b) => (norm(b).trim() === 'boq') - (norm(a).trim() === 'boq'));
    let got = null;
    for (const sn of names) {
      const rows = XLSX.utils.sheet_to_json(wb.Sheets[sn], { header: 1, defval: '' });
      for (let h = 0; h < Math.min(rows.length, 15); h++) {
        const hd = rows[h].map(v => norm(v).replace(/[ـ\s]+/g, ''));
        const ix = k => hd.findIndex(v => v.includes(k));
        const col = { desc: ix('البيان'), qty: ix('الكميه'), price: ix('السعر'), code: ix('costcentercode'), name: ix('costcentername'),
          unit: ix('الوحده'), type: ix('type'), note: ix('ملاحظ') };
        if (col.desc < 0) col.desc = ix('وصفالصنف');                          // "طلب إحتياج" sheet
        col.icode = ix('كودالصنف'); col.stock = ix('رصيد');
        if (col.code < 0) col.code = ix('كودمركزالتكلف');
        if (col.desc < 0 || col.qty < 0) continue;
        if (col.code < 0) col.code = ix('code');
        got = { rows: rows.slice(h + 1), col }; break;
      }
      if (got) break;
    }
    if (!got) return toast('مش لاقي شيت فيه عمود "البيان" و"الكمية"');
    const { rows, col } = got, g = (r, k) => col[k] >= 0 ? String(r[col[k]] ?? '').trim() : '';
    const items = [];
    for (const r of rows) {
      const d = g(r, 'desc'); if (!d || ['مما جميعه', 'الاجمالي', 'المجموع', 'توقيع'].some(w => norm(d).includes(norm(w)))) continue;
      const q = num(g(r, 'qty')), p = num(g(r, 'price'));
      if (!q && !p && !g(r, 'code')) continue;
      items.push({ id: uid(), type: g(r, 'type'), cc_code: g(r, 'code'), cc_name: g(r, 'name'), description: d,
        unit: g(r, 'unit'), qty: q, price: p, note: g(r, 'note'),
        ...(NEED() ? { item_code: g(r, 'icode'), stock: g(r, 'stock') } : {}) });
    }
    if (!items.length) return toast('مفيش سطور اتقرت');
    const pc = (items.find(i => /^\d{3}-/.test(i.cc_code)) || {}).cc_code?.slice(0, 3);
    if (pc && cur.project_code && pc !== cur.project_code && !confirm(`الملف ده أكواده على مشروع ${projName(pc)} مش ${cur.project_name}. أكمل؟`)) return;
    cur.items.push(...items);
    if (!cur.project_code && pc) { cur.project_code = pc; cur.project_name = projName(pc); renderHead(); await loadBuildings(); }
    renderLines(); queueSave(); toast(`اتقرى ${items.length} سطر`);
  } catch (e) { toast('خطأ في الملف: ' + e.message); }
}

// ================= wiring =================
// ================= mail through Outlook (compose only — Bilal attaches the PDF/ZIP and presses Send) =================
const MAIL_TO = ['Hasan.Ramadan@ELkhalil-eg.com', 'Bishoy.Fawzy@ELkhalil-eg.com', 'Dc.Newcapital@elkhalil-eg.com'];
function mailOutlook(r) {
  const subject = r.title || KIND(r.kind).label;
  const body = 'Dear All,\r\n\r\nGreetings,\r\n\r\nKindly find attached ' + subject + '.\r\n\r\nBest Regards,';
  const to = r.kind === 'need' ? '' : MAIL_TO.join(','), q ='subject=' + encodeURIComponent(subject) + '&body=' + encodeURIComponent(body);
  const mailto = 'mailto:' + to + '?' + q;
  const ios = /iPhone|iPad/i.test(navigator.userAgent) || (navigator.maxTouchPoints > 1 && /Mac/.test(navigator.platform));
  if (!ios) { location.href = mailto; return; }            // desktop / Android: default mail app (Outlook if it's the default)
  let left = false; const gone = () => { left = true; };
  document.addEventListener('visibilitychange', gone, { once: true });
  location.href = 'ms-outlook://compose?to=' + encodeURIComponent(to) + '&' + q;   // Outlook app on iPhone
  setTimeout(() => { document.removeEventListener('visibilitychange', gone); if (!left && !document.hidden) location.href = mailto; }, 1500);
}

function wire() {
  wired = true;
  // list
  $('#ct-q').oninput = renderList;
  $('#ct-proj-filter').onchange = e => { projFilter = e.target.value; localStorage.setItem('pm_ct_proj', projFilter); renderList(); };
  $('#ct-kind-filter').onclick = e => { const b = e.target.closest('[data-kf]'); if (b) { kindFilter = b.dataset.kf; renderList(); } };
  $('#ct-new').onclick = openPick;
  $('#ct-stage-filter').onchange = e => { stageFilter = e.target.value; renderList(); };
  // status dropdown on a card: save right away, without opening the request
  $('#ct-list').onchange = async e => {
    const s = e.target.closest('select.ct-stage'); if (!s) return;
    const card = s.closest('.ct-card'), i = reqs.findIndex(x => String(x.id) === card.dataset.id); if (i < 0) return;
    const r = JSON.parse(JSON.stringify(reqs[i]));
    setStage(r, s.value); s.disabled = true;
    try {
      const row = await S().reqSave(r);
      reqs[i] = { ...r, updated_at: row?.updated_at || new Date().toISOString() };
      toast('الحالة: ' + stageLabel(s.value, r.kind));
    } catch (err) { toast('ما اتحفظتش الحالة: ' + err.message); }
    renderList();
  };
  $('#ct-pick-x').onclick = () => { $('#ct-pick').hidden = true; };
  $('#ct-pick-proj').onchange = e => {
    if (e.target.value !== '__manual') return;
    const c = manualProject(); $('#ct-pick-proj').innerHTML = projOpts(c || '', '— اختار المشروع —');
  };
  $('#ct-kinds').onclick = e => {
    const b = e.target.closest('[data-k]'); if (!b) return;
    const pc = $('#ct-pick-proj').value;
    if (!pc || pc === '__manual') { $('#ct-pick-err').textContent = 'اختار المشروع الأول'; $('#ct-pick-proj').focus(); return; }
    projFilter = pc; localStorage.setItem('pm_ct_proj', pc);
    openEditor(blank(b.dataset.k, pc));
  };
  $('#ct-list').onclick = e => {
    const card = e.target.closest('.ct-card'); if (!card) return;
    const r = reqs.find(x => String(x.id) === card.dataset.id); if (!r) return;
    const act = e.target.closest('[data-act]')?.dataset.act;
    if (act === 'stage') return;                     // the status dropdown: handled on change
    if (act === 'dup') duplicate(r);
    else if (act === 'xlsx') exportExcel(r);
    else if (act === 'zip') exportZip(r);
    else openEditor(r);
  };

  // editor top
  $('#ct-back').onclick = back;
  $('#ct-xlsx').onclick = () => exportExcel({ ...cur, title: cur.title || autoTitle() });
  $('#ct-print').onclick = async () => { await flush(); exportPdf({ ...cur, title: cur.title || autoTitle() }); };
  $('#ct-zip').onclick = async () => { await flush(); exportZip({ ...cur, title: cur.title || autoTitle() }); };
  $('#ct-mail').onclick = async () => { await flush(); mailOutlook({ ...cur, title: cur.title || autoTitle() }); };
  $('#ct-ready-btn').onclick = async () => {
    if (!readyFile) return;
    try { await navigator.share({ files: [readyFile], title: readyFile.name }); $('#ct-ready').hidden = true; }
    catch (e) { if (e.name !== 'AbortError') toast('المشاركة ما نفعتش: ' + e.message); }
  };
  $('#ct-ready-x').onclick = () => { $('#ct-ready').hidden = true; readyFile = null; };
  let upFolder = '';
  $('#ct-files').onclick = async e => {
    const up = e.target.closest('[data-up]');
    if (up) { upFolder = up.dataset.up; $('#ct-file-in').click(); return; }
    const del = e.target.closest('[data-fdel]'); if (!del) return;
    const f = (cur.meta.files || []).find(x => x.key === del.dataset.fdel); if (!f || !confirm(`تمسح ${f.name}؟`)) return;
    try { await S().fileDel(f.key); } catch { /* already gone */ }
    cur.meta.files = cur.meta.files.filter(x => x !== f); renderFiles(); queueSave();
  };
  $('#ct-file-in').onchange = e => { const l = [...e.target.files]; e.target.value = ''; uploadFiles(upFolder, l); };
  $('#ct-more').onclick = () => { $('#ct-menu').hidden = !$('#ct-menu').hidden; };
  $('#ct-import').onclick = () => $('#ct-import-file').click();
  $('#ct-import-file').onchange = e => { const f = e.target.files[0]; e.target.value = ''; $('#ct-menu').hidden = true; if (f) importBOQ(f); };
  $('#ct-dup').onclick = () => { $('#ct-menu').hidden = true; duplicate(cur); };
  $('#ct-company').onclick = () => {
    const v = prompt('اسم الشركة اللي يظهر فوق في الطباعة', company());
    if (v !== null) { localStorage.setItem('pm_company', v.trim()); toast('اتحفظ'); }
    $('#ct-menu').hidden = true;
  };
  $('#ct-del').onclick = async () => {
    if (!confirm('تمسح الطلب ده نهائي؟')) return;
    clearTimeout(saveTimer); await chain;
    for (const f of cur.meta.files || []) { try { await S().fileDel(f.key); } catch { /* ignore */ } }
    try { if (cur.id) await S().reqDelete(cur.id); reqs = reqs.filter(x => x.id !== cur.id); cur = null; renderList(); toast('اتمسح'); }
    catch (e) { toast('خطأ: ' + e.message); }
  };

  // header
  const bind = (id, f) => { $(id).oninput = () => { cur[f] = $(id).value; queueSave(); }; };
  bind('#ct-title', 'title'); bind('#ct-contractor', 'contractor'); bind('#ct-date', 'req_date');
  $('#ct-status').onchange = () => { setStage(cur, $('#ct-status').value); queueSave(); };
  $('#ct-note').onchange = () => setNote($('#ct-note').value.trim());
  $('#ct-kind').onchange = () => { cur.kind = $('#ct-kind').value; renderHead(); renderMeta(); queueSave(); };
  $('#ct-project').onchange = async () => {
    let v = $('#ct-project').value;
    if (v === '__manual') v = manualProject();
    if (!v || v === cur.project_code) { renderHead(); return; }
    if (cur.items.length && !confirm('البنود الحالية أكوادها على المشروع القديم. تغيّر المشروع برضه؟')) { renderHead(); return; }
    cur.project_code = v; cur.project_name = projName(v); sel = new Set(); qmap = {};
    renderHead(); await loadBuildings(); queueSave();
  };

  // per-kind form
  const M = $('#ct-meta');
  M.oninput = e => {
    const t = e.target;
    if (t.dataset.m) { cur.meta[t.dataset.m] = t.value; updateCounts(); queueSave(); }
    else if (t.dataset.cf) { const i = +t.closest('.ct-co').dataset.i; cur.meta.companies[i][t.dataset.cf] = t.value; queueSave(); }
  };
  M.onchange = e => {
    const t = e.target;
    if (t.dataset.mc) { cur.meta[t.dataset.mc] = $$(`#ct-meta [data-mc="${t.dataset.mc}"]:checked`).map(x => x.value); updateCounts(); queueSave(); }
    if (t.dataset.m === 'from' && cur.kind === 'withdraw' && t.value.trim() && (!cur.note || cur.note.startsWith(WD_NOTE))) setNote(WD_NOTE + t.value.trim());
  };
  M.onclick = e => {
    if (e.target.closest('[data-co-add]')) { (cur.meta.companies ||= []).push({}); renderMetaKeepOpen(); queueSave(); }
    const d = e.target.closest('[data-co-del]');
    if (d) { cur.meta.companies.splice(+d.dataset.coDel, 1); renderMetaKeepOpen(); queueSave(); }
  };
  function renderMetaKeepOpen() {
    const open = $$('#ct-meta details').map(x => x.open);
    renderMeta(); $$('#ct-meta details').forEach((x, i) => { x.open = !!open[i]; });
  }

  // add panel
  $('#ct-units').onclick = e => { const b = e.target.closest('[data-u]'); if (b) { $('#ct-unit').value = b.dataset.u; renderUnits(); } };
  $('#ct-unit').oninput = renderUnits;
  let libT; $('#ct-lib-q').oninput = e => { clearTimeout(libT); libT = setTimeout(() => libSearch(e.target.value), 150); };
  $('#ct-act-q').oninput = e => { clearTimeout(actTimer); actTimer = setTimeout(() => actSearch(e.target.value), 250); };
  $('#ct-act-res').onclick = e => {
    const b = e.target.closest('[data-a]'); if (!b) return;
    $('#ct-act').value = b.dataset.a; $('#ct-act-res').innerHTML = ''; $('#ct-act-q').value = '';
  };
  $('#ct-blds').onclick = e => {
    const b = e.target.closest('[data-b]'); if (!b) return;
    sel.has(b.dataset.b) ? sel.delete(b.dataset.b) : sel.add(b.dataset.b); b.classList.toggle('on'); renderQgrid();
  };
  $('#ct-bld-all').onclick = () => { sel = new Set(blds.map(x => x.b).filter(isBld)); renderBlds(); };
  $('#ct-bld-none').onclick = () => { sel = new Set(); $('#ct-bld-manual').value = ''; renderBlds(); };
  $('#ct-bld-manual').oninput = renderQgrid;
  $('#ct-qall').oninput = () => $$('#ct-qgrid input').forEach(i => { i.placeholder = $('#ct-qall').value; });
  $('#ct-qgrid').oninput = e => { const i = e.target.closest('[data-q]'); if (i) qmap[i.dataset.q] = i.value; };
  $('#ct-add-btn').onclick = addLines;
  // store items (requisitions)
  let catT; $('#ct-cat-q').oninput = e => { clearTimeout(catT); catT = setTimeout(() => catSearch(e.target.value), 120); };
  $('#ct-cat-res').onclick = e => { const b = e.target.closest('[data-ci]'); if (b) { catPick(catHits[+b.dataset.ci]); $('#ct-act').focus(); } };
  $('#ct-cat-imp').onclick = () => $('#ct-cat-file').click();
  $('#ct-cat-file').onchange = e => { const f = e.target.files[0]; e.target.value = ''; if (f) importItems(f); };

  // keyboard (desktop): Enter = next field / pick first result, Ctrl+Enter = add lines
  $('#ct-add').addEventListener('keydown', e => {
    if (e.key !== 'Enter' || e.isComposing) return;
    const t = e.target;
    const ORDER = NEED() ? ['#ct-lib-q', '#ct-desc', '#ct-unit', '#ct-icode', '#ct-stock', '#ct-act', '#ct-qall']
      : ['#ct-lib-q', '#ct-desc', '#ct-unit', '#ct-price', '#ct-type', '#ct-act', '#ct-qall'];
    if (e.ctrlKey || e.metaKey) { e.preventDefault(); addLines(); return; }
    if (t.id === 'ct-desc') return;                                   // plain Enter = new line in the description
    if (t.id === 'ct-cat-q') {
      e.preventDefault();
      if (catHits[0]) { catPick(catHits[0]); $('#ct-act').focus(); } else $('#ct-lib-q').focus();
      return;
    }
    if (t.id === 'ct-lib-q' || t.id === 'ct-act-q') {
      e.preventDefault();
      const first = $(t.id === 'ct-lib-q' ? '#ct-lib button' : '#ct-act-res button');
      if (first) first.click();
      $(t.id === 'ct-lib-q' ? (first ? (NEED() ? '#ct-stock' : '#ct-price') : '#ct-desc') : '#ct-qall').focus();
      return;
    }
    if (t.matches('#ct-qgrid input')) {
      e.preventDefault();
      const all = $$('#ct-qgrid input'), i = all.indexOf(t);
      if (i < all.length - 1) all[i + 1].focus(); else addLines();
      return;
    }
    const i = ORDER.indexOf('#' + t.id); if (i < 0) return;
    e.preventDefault();
    if (t.id === 'ct-qall') { const q = $('#ct-qgrid input'); if (q && !t.value) q.focus(); else addLines(); return; }
    $(ORDER[i + 1]).focus();
  });

  // lines
  const L = $('#ct-lines');
  L.oninput = e => {
    const q = e.target.closest('.ct-qty'); if (!q) return;
    const it = cur.items.find(x => x.id === q.closest('.ct-row').dataset.id); if (!it) return;
    it.qty = num(q.value);
    q.closest('.ct-row').querySelector('.ct-lt > span').textContent = lineShow(it);
    const its = groups()[+q.closest('.ct-group').dataset.g] || [];
    q.closest('.ct-group').querySelector('.ct-gt').textContent = sumShow(its);
    totals(); queueSave();
  };
  L.onchange = e => {
    const f = e.target.dataset.f; if (!f) return;
    const its = groups()[+e.target.closest('.ct-group').dataset.g]; if (!its) return;
    let v = e.target.value; if (f === 'price') { if (v === '') return; v = num(v); } else v = v.trim();
    if (f === 'description' && !v) return renderLines();
    its.forEach(it => { it[f] = v; });
    renderLines(); queueSave();
  };
  L.onclick = e => {
    const del = e.target.closest('[data-del]');
    if (del) { cur.items = cur.items.filter(x => x.id !== del.dataset.del); renderLines(); queueSave(); return; }
    const ga = e.target.closest('[data-gact]'); if (!ga) return;
    const its = groups()[+ga.closest('.ct-group').dataset.g]; if (!its) return;
    if (ga.dataset.gact === 'del') {
      if (!confirm(`تمسح البند ده (${its.length} سطر)؟`)) return;
      const ids = new Set(its.map(i => i.id)); cur.items = cur.items.filter(x => !ids.has(x.id)); renderLines(); queueSave();
    } else {
      fillAdd({ ...its[0], act: actOf(its[0].cc_code) });
      const have = new Set(its.map(i => bldOf(i.cc_code)));       // pre-select buildings that don't have it yet
      sel = new Set(blds.map(x => x.b).filter(b => isBld(b) && !have.has(b))); renderBlds();
      $('#ct-add').open = true; $('#ct-add').scrollIntoView({ behavior: 'smooth' });
      toast('اختار العمارات وحط الكميات ودوس إضافة');
    }
  };
  window.addEventListener('pagehide', () => { if (cur) flush(); });
  document.addEventListener('visibilitychange', () => { if (document.hidden && cur) flush(); });
}

window.PMContracts = { show };
})();
