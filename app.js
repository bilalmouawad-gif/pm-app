/* PM-App — site follow-up module + cost centers + Siri settings.
   Data: Supabase (cloud) or localStorage (demo). No build step. */
(() => {
'use strict';

// ---------- helpers ----------
const $ = (s, r = document) => r.querySelector(s);
const $$ = (s, r = document) => [...r.querySelectorAll(s)];
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const z = n => String(n).padStart(2, '0');
const iso = d => `${d.getFullYear()}-${z(d.getMonth() + 1)}-${z(d.getDate())}`;
const today = () => iso(new Date());
const addDays = n => { const d = new Date(); d.setDate(d.getDate() + n); return iso(d); };
const daysBetween = (a, b) => Math.round((new Date(b + 'T00:00') - new Date(a + 'T00:00')) / 86400000);
const fmtDate = s => s ? `${s.slice(8, 10)}/${s.slice(5, 7)}` : '';
const STATUS = { open: 'مفتوحة', in_progress: 'شغالة', done: 'خلصت' };
const PRIO = { 1: 'عالي', 2: 'عادي', 3: 'منخفض' };
// Arabic-insensitive matching (أ/ا, ة/ه, ى/ي)
const norm = s => String(s ?? '').toLowerCase().replace(/[أإآ]/g, 'ا').replace(/ة/g, 'ه').replace(/ى/g, 'ي').replace(/[ً-ْ]/g, '');

let toastTimer;
function toast(msg) {
  const t = $('#toast'); t.textContent = msg; t.classList.add('show');
  clearTimeout(toastTimer); toastTimer = setTimeout(() => t.classList.remove('show'), 2600);
}

function loadScript(src) {
  return new Promise((res, rej) => {
    if ($(`script[src="${src}"]`)) return res();
    const s = document.createElement('script'); s.src = src; s.onload = res; s.onerror = () => rej(new Error('تعذر تحميل ' + src));
    document.head.appendChild(s);
  });
}
const loadXLSX = () => window.XLSX ? Promise.resolve() : loadScript('https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js');

// ---------- config ----------
function getCfg() {
  const c = window.PM_CONFIG || {};
  if (c.SUPABASE_URL && c.SUPABASE_KEY) return { url: c.SUPABASE_URL.replace(/\/+$/, ''), key: c.SUPABASE_KEY, fixed: true };
  try { return JSON.parse(localStorage.getItem('pm_cfg') || 'null'); } catch { return null; }
}

// ---------- stores ----------
function cloudStore(sb, cfg) {
  const uid = async () => (await sb.auth.getUser()).data.user?.id;
  const chk = ({ data, error }) => { if (error) throw new Error(error.message); return data; };
  return {
    kind: 'cloud', cfg,
    list: async () => chk(await sb.from('site_tasks').select('*').order('due_date', { ascending: true, nullsFirst: false })),
    add: async t => chk(await sb.from('site_tasks').insert(t).select().single()),
    update: async (id, p) => chk(await sb.from('site_tasks').update(p).eq('id', id).select().single()),
    remove: async id => chk(await sb.from('site_tasks').delete().eq('id', id)),
    getToken: async () => chk(await sb.from('siri_tokens').select('token').maybeSingle())?.token || null,
    saveToken: async token => chk(await sb.from('siri_tokens').upsert({ user_id: await uid(), token }, { onConflict: 'user_id' })),
    testLate: async token => chk(await sb.rpc('siri_late_tasks', { p_token: token })),
    ccCount: async () => {
      const { count, error } = await sb.from('cost_centers').select('id', { count: 'exact', head: true });
      if (error) throw new Error(error.message); return count || 0;
    },
    ccSearch: async (q, prefix, limit = 30) => {
      let req = sb.from('cost_centers').select('code,name_ar,name_en').eq('is_item', true);
      if (prefix) req = req.like('code', prefix + '-%');
      for (const w of q.split(/\s+/).filter(Boolean).slice(0, 4)) {
        // strip PostgREST syntax chars; '_' = any single char, so أ/ا, ة/ه, ى/ي all match
        const p = w.replace(/[,()%*\\:"]/g, '').replace(/[اأإآةهىي]/g, '_');
        if (p) req = req.or(`code.ilike.%${p}%,name_ar.ilike.%${p}%,name_en.ilike.%${p}%`);
      }
      return chk(await req.order('code').limit(limit));
    },
    ccReplace: async (rows, progress) => {
      const me = await uid();
      chk(await sb.from('cost_centers').delete().gte('id', 0));
      for (let i = 0; i < rows.length; i += 1000) {
        chk(await sb.from('cost_centers').insert(rows.slice(i, i + 1000).map(r => ({ ...r, user_id: me }))));
        progress(Math.min(i + 1000, rows.length));
      }
    },
    // ---- contracts ----
    reqList: async () => chk(await sb.from('contract_requests').select('*').order('updated_at', { ascending: false })),
    reqSave: async r => {
      const row = { title: r.title, contractor: r.contractor, project_code: r.project_code, project_name: r.project_name,
        status: r.status, note: r.note, req_date: r.req_date || null, items: r.items,
        kind: r.kind || 'contract', meta: r.meta || {} };
      return r.id ? chk(await sb.from('contract_requests').update(row).eq('id', r.id).select().single())
                  : chk(await sb.from('contract_requests').insert(row).select().single());
    },
    reqDelete: async id => chk(await sb.from('contract_requests').delete().eq('id', id)),
    // ---- store items catalog (patch 10): one store's report replaces that store's rows ----
    itemsList: async () => {
      const out = [];
      for (let i = 0; ; i += 1000) {
        const r = chk(await sb.from('item_catalog').select('store,code,name,unit,price,balance,as_of').order('store').order('code').range(i, i + 999));
        out.push(...r); if (r.length < 1000) break;
      }
      return out;
    },
    itemsReplace: async (store, rows) => {
      chk(await sb.from('item_catalog').delete().eq('store', store));
      for (let i = 0; i < rows.length; i += 500) chk(await sb.from('item_catalog').insert(rows.slice(i, i + 500)));
    },
    // projects = first 3 digits of the codes, named from the row whose code is that prefix (patch 07)
    ccProjects: async () => chk(await sb.rpc('cc_projects')),
    ccBuildings: async p => chk(await sb.rpc('cc_buildings', { p_project: p })),
    ccLookup: async codes => {
      const out = [];
      for (let i = 0; i < codes.length; i += 150) out.push(...chk(await sb.from('cost_centers').select('code,name_ar').eq('is_item', true).in('code', codes.slice(i, i + 150))));
      return out;
    },
    account: async () => (await sb.auth.getUser()).data.user?.email || '',
    // ---- contract attachments (Supabase Storage, private bucket, patch 08) ----
    filePut: async (path, file) => {
      const key = `${await uid()}/${path}`;
      const { error } = await sb.storage.from('contract-files').upload(key, file, { upsert: true, contentType: file.type || 'application/octet-stream' });
      if (error) throw new Error(error.message); return key;
    },
    fileGet: async key => { const { data, error } = await sb.storage.from('contract-files').download(key); if (error) throw new Error(error.message); return data; },
    fileDel: async key => { const { error } = await sb.storage.from('contract-files').remove([key]); if (error) throw new Error(error.message); },
    logout: () => sb.auth.signOut()
  };
}

// demo attachments: IndexedDB key/value
function idb(op, key, val) {
  return new Promise((res, rej) => {
    const o = indexedDB.open('pm_files', 1);
    o.onupgradeneeded = () => o.result.createObjectStore('f');
    o.onerror = () => rej(o.error);
    o.onsuccess = () => {
      const tx = o.result.transaction('f', op === 'get' ? 'readonly' : 'readwrite');
      const st = tx.objectStore('f'), r = op === 'put' ? st.put(val, key) : st[op](key);
      r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error);
    };
  });
}

function demoStore() {
  const K = 'pm_demo_tasks', KC = 'pm_demo_cc';
  const read = () => JSON.parse(localStorage.getItem(K) || '[]');
  const write = a => localStorage.setItem(K, JSON.stringify(a));
  if (!localStorage.getItem(K)) {
    const now = new Date().toISOString();
    write([
      { id: 1, site: 'اتيكا', title: 'استلام حديد سقف الدور الثالث', assignee: 'م. أحمد', due_date: addDays(-3), priority: 1, status: 'open', notes: '', source: 'app', created_at: now },
      { id: 2, site: 'اتيكا', title: 'تسليم مستخلص مقاول الخرسانة', assignee: 'شعبان', due_date: addDays(-1), priority: 2, status: 'in_progress', notes: '', source: 'siri', created_at: now },
      { id: 3, site: 'العاصمة', title: 'معاينة المناهيل والأيسهات', assignee: 'سعد الصاوي', due_date: today(), priority: 2, status: 'open', notes: '', source: 'app', created_at: now },
      { id: 4, site: 'العاصمة', title: 'طلب توريد أسمنت', assignee: '', due_date: addDays(4), priority: 3, status: 'open', notes: '', source: 'app', created_at: now },
      { id: 5, site: 'اتيكا', title: 'صب قواعد البلوك B01', assignee: 'شعبان', due_date: addDays(-5), priority: 2, status: 'done', notes: '', source: 'app', created_at: now, done_at: now }
    ]);
  }
  let ccCache = null;
  const ccAll = () => ccCache || (ccCache = JSON.parse(localStorage.getItem(KC) || '[]'));
  // group codes by a key (project prefix / building), name = the row whose code is the key
  const ccGroup = keyOf => {
    const m = new Map(), names = new Map(ccAll().map(r => [r.code, r.name_ar]));
    for (const r of ccAll()) {
      const k = keyOf(r); if (!k) continue;
      if (!m.has(k)) m.set(k, { code: k, name_ar: '', items: 0, guess: '' });
      const g = m.get(k); if (r.is_item) { g.items++; g.guess ||= String(r.name_ar).split('.')[0].split(' - ')[0]; }
    }
    return [...m.values()].filter(g => g.items).map(g => ({ code: g.code, name_ar: names.get(g.code) || g.guess || g.code, items: g.items }))
      .sort((a, b) => a.code.localeCompare(b.code, 'en', { numeric: true }));
  };
  return {
    kind: 'demo',
    list: async () => read(),
    add: async t => { const a = read(); const r = { ...t, id: Math.max(0, ...a.map(x => x.id)) + 1, created_at: new Date().toISOString() }; a.push(r); write(a); return r; },
    update: async (id, p) => {
      const a = read(); const i = a.findIndex(x => x.id === id);
      const done_at = p.status === 'done' ? (a[i].done_at || new Date().toISOString()) : (p.status ? null : a[i].done_at);
      a[i] = { ...a[i], ...p, done_at }; write(a); return a[i];
    },
    remove: async id => write(read().filter(x => x.id !== id)),
    getToken: async () => localStorage.getItem('pm_demo_token'),
    saveToken: async t => localStorage.setItem('pm_demo_token', t),
    testLate: async () => {
      const late = read().filter(t => t.status !== 'done' && t.due_date && t.due_date < today()).sort((a, b) => a.due_date.localeCompare(b.due_date));
      return late.length ? `عندك ${late.length} مهام متأخرة. ` + late.map(t => `${t.title}${t.site ? ' في ' + t.site : ''}، متأخرة ${daysBetween(t.due_date, today())} يوم`).join('. ') + '.' : 'مفيش مهام متأخرة. عاش!';
    },
    ccCount: async () => ccAll().length,
    ccSearch: async (q, prefix, limit = 30) => {
      const ws = norm(q).split(/\s+/).filter(Boolean);
      const out = [];
      for (const r of ccAll()) {
        if (!r.is_item || (prefix && !r.code.startsWith(prefix + '-'))) continue;
        const h = norm(r.code + ' ' + r.name_ar + ' ' + r.name_en);
        if (ws.every(w => h.includes(w))) { out.push(r); if (out.length >= limit) break; }
      }
      return out;
    },
    ccReplace: async (rows, progress) => {
      ccCache = rows;
      try { localStorage.setItem(KC, JSON.stringify(rows)); } catch { /* demo: keep in memory if too big */ }
      progress(rows.length);
    },
    // ---- contracts ----
    reqList: async () => JSON.parse(localStorage.getItem('pm_demo_reqs') || '[]').sort((a, b) => String(b.updated_at).localeCompare(String(a.updated_at))),
    reqSave: async r => {
      const a = JSON.parse(localStorage.getItem('pm_demo_reqs') || '[]');
      const row = { ...r, updated_at: new Date().toISOString() };
      if (!row.id) { row.id = Math.max(0, ...a.map(x => x.id)) + 1; row.created_at = row.updated_at; a.push(row); }
      else a[a.findIndex(x => x.id === row.id)] = row;
      localStorage.setItem('pm_demo_reqs', JSON.stringify(a)); return row;
    },
    reqDelete: async id => localStorage.setItem('pm_demo_reqs', JSON.stringify(JSON.parse(localStorage.getItem('pm_demo_reqs') || '[]').filter(x => x.id !== id))),
    itemsList: async () => JSON.parse(localStorage.getItem('pm_demo_items') || '[]'),
    itemsReplace: async (store, rows) => {
      const a = JSON.parse(localStorage.getItem('pm_demo_items') || '[]').filter(x => x.store !== store);
      localStorage.setItem('pm_demo_items', JSON.stringify([...a, ...rows]));
    },
    ccProjects: async () => ccGroup(r => /^[0-9]{3}(-|$)/.test(r.code) ? r.code.slice(0, 3) : null),
    ccBuildings: async p => ccGroup(r => r.code.startsWith(p + '-') ? p + '-' + r.code.split('-')[1] : null),
    ccLookup: async codes => { const s = new Set(codes); return ccAll().filter(r => r.is_item && s.has(r.code)).map(r => ({ code: r.code, name_ar: r.name_ar })); },
    account: async () => 'Demo — البيانات محفوظة على الجهاز ده بس',
    filePut: async (path, file) => { await idb('put', path, file); return path; },
    fileGet: async key => { const f = await idb('get', key); if (!f) throw new Error('الملف مش موجود'); return f; },
    fileDel: async key => idb('delete', key),
    logout: async () => {}
  };
}

// ---------- state ----------
let store = null;
const S = { tasks: [], filter: 'late', site: '', q: '', editing: null };

// ---------- boot ----------
async function boot() {
  const cfg = getCfg();
  if (!cfg) return show('setup');
  if (cfg.demo) { store = demoStore(); return enterApp(); }
  if (!window.supabase) { toast('مفيش إنترنت — مش قادر أوصل لـ Supabase'); }
  const sb = window.supabase.createClient(cfg.url, cfg.key, { auth: { persistSession: true, autoRefreshToken: true } });
  store = cloudStore(sb, cfg);
  const { data } = await sb.auth.getSession();
  if (!data.session) return show('login');
  enterApp();
}

function show(which) {
  $('#view-setup').hidden = which !== 'setup';
  $('#view-login').hidden = which !== 'login';
  $('#app').hidden = which !== 'app';
}

async function enterApp() {
  show('app');
  $('#mode-pill').textContent = store.kind === 'demo' ? 'Demo' : 'Cloud';
  const p = new URLSearchParams(location.search);
  if (p.get('filter')) S.filter = p.get('filter');
  if (p.get('tab')) switchTab(p.get('tab'));
  await refresh();
  if (p.get('add')) openSheet();
}

async function refresh() {
  try { S.tasks = await store.list(); }
  catch (e) { toast('خطأ في التحميل: ' + e.message); S.tasks = []; }
  render();
}

// ---------- filtering ----------
const isLate = t => t.status !== 'done' && t.due_date && t.due_date < today();
const isToday = t => t.status !== 'done' && t.due_date === today();
const FILTERS = {
  late: { title: 'المهام المتأخرة', fn: isLate },
  today: { title: 'مهام النهارده', fn: isToday },
  open: { title: 'كل المهام المفتوحة', fn: t => t.status !== 'done' },
  done: { title: 'مهام خلصت', fn: t => t.status === 'done' }
};

function render() {
  const base = S.tasks.filter(t => !S.site || (t.site || '') === S.site);
  $('#k-late').textContent = base.filter(isLate).length;
  $('#k-today').textContent = base.filter(isToday).length;
  $('#k-open').textContent = base.filter(FILTERS.open.fn).length;
  $('#k-done').textContent = base.filter(FILTERS.done.fn).length;
  $$('.kpi').forEach(b => b.classList.toggle('active', b.dataset.filter === S.filter));

  const f = FILTERS[S.filter] || FILTERS.open;
  $('#list-title').textContent = f.title;
  const q = norm(S.q.trim());
  let rows = base.filter(f.fn).filter(t => !q || norm([t.title, t.site, t.assignee, t.notes, t.cost_center, t.cost_center_name].join(' ')).includes(q));
  if (S.filter === 'done') rows.sort((a, b) => String(b.done_at || '').localeCompare(String(a.done_at || '')));
  else rows.sort((a, b) => (a.due_date || '9999').localeCompare(b.due_date || '9999') || a.priority - b.priority);

  $('#task-list').innerHTML = rows.length ? rows.map(card).join('') :
    `<div class="empty"><b>${S.filter === 'late' ? '👌' : '📭'}</b>${S.filter === 'late' ? 'مفيش مهام متأخرة' : 'مفيش مهام هنا'}</div>`;

  // site filter + datalists
  const sites = [...new Set(S.tasks.map(t => t.site).filter(Boolean))].sort();
  const people = [...new Set(S.tasks.map(t => t.assignee).filter(Boolean))].sort();
  const sf = $('#site-filter');
  sf.innerHTML = '<option value="">كل المواقع</option>' + sites.map(s => `<option ${s === S.site ? 'selected' : ''}>${esc(s)}</option>`).join('');
  $('#dl-sites').innerHTML = sites.map(s => `<option value="${esc(s)}">`).join('');
  $('#dl-people').innerHTML = people.map(s => `<option value="${esc(s)}">`).join('');
}

function card(t) {
  const late = isLate(t), tod = isToday(t), done = t.status === 'done';
  const badges = [];
  if (late) badges.push(`<span class="badge late">متأخرة ${daysBetween(t.due_date, today())} يوم</span>`);
  else if (tod) badges.push('<span class="badge today">النهارده</span>');
  if (t.status === 'in_progress') badges.push('<span class="badge prog">شغالة</span>');
  if (+t.priority === 1 && !done) badges.push('<span class="badge hi">عالي</span>');
  if (t.source === 'siri') badges.push('<span class="badge siri">Siri</span>');
  const meta = [
    t.site && `📍 ${esc(t.site)}`,
    t.assignee && `👷 ${esc(t.assignee)}`,
    t.due_date && `📅 ${fmtDate(t.due_date)}`,
    t.cost_center && `🏷️ <bdi>${esc(t.cost_center)}</bdi>`
  ].filter(Boolean).map(x => `<span>${x}</span>`).join('');
  return `<div class="card task ${late ? 'late' : tod ? 'today' : ''} ${done ? 'done' : ''}" data-id="${t.id}">
    <button class="check" data-act="toggle" aria-label="${done ? 'رجّعها مفتوحة' : 'خلصت'}"></button>
    <div class="t-body" data-act="edit">
      <div class="t-title">${esc(t.title)}</div>
      <div class="meta">${badges.join('')}${meta}</div>
    </div></div>`;
}

// ---------- sheet ----------
const form = () => $('#task-form');
function openSheet(task = null, copy = false) {
  const f = form(); f.reset();
  S.editing = copy ? null : task;
  $('#sheet-title').textContent = S.editing ? 'تعديل مهمة' : copy ? 'نسخة من مهمة' : 'مهمة جديدة';
  const t = task || { due_date: today(), priority: 2, status: 'open', site: S.site };
  f.title.value = copy ? t.title : (t.title || '');
  f.site.value = t.site || '';
  f.assignee.value = t.assignee || '';
  f.due_date.value = copy ? today() : (t.due_date || '');
  f.status.value = copy ? 'open' : (t.status || 'open');
  $$('input[name=priority]', f).forEach(r => r.checked = +r.value === +(t.priority || 2));
  f.notes.value = t.notes || '';
  setCC(t.cost_center || '', t.cost_center_name || '');
  $('#btn-dup').hidden = $('#btn-del').hidden = !S.editing;
  $('#sheet').showModal();
  if (!task) setTimeout(() => f.title.focus(), 50);
}

function setCC(code, name) {
  const f = form();
  f.cost_center.value = code; f.cost_center_name.value = name;
  const box = $('#cc-chosen');
  box.hidden = !code;
  $('code', box).textContent = code; $('span', box).textContent = name;
  $('#cc-search').value = ''; $('#cc-results').innerHTML = '';
}

let ccTimer;
async function ccSearch(q) {
  const out = $('#cc-results');
  if (q.trim().length < 2) { out.innerHTML = ''; return; }
  try {
    const rows = await store.ccSearch(q.trim());
    out.innerHTML = rows.length ? rows.map(r => `<button type="button" data-code="${esc(r.code)}" data-name="${esc(r.name_ar || r.name_en)}"><code>${esc(r.code)}</code>${esc(r.name_ar || r.name_en)}</button>`).join('')
      : `<div class="none">مفيش نتايج${(await store.ccCount()) ? '' : ' — الدليل لسه مترفعش (الإعدادات ← استيراد الدليل)'}</div>`;
  } catch (e) { out.innerHTML = `<div class="none">خطأ: ${esc(e.message)}</div>`; }
}

async function saveSheet(ev) {
  ev.preventDefault();
  const f = form();
  const t = {
    title: f.title.value.trim(), site: f.site.value.trim() || null, assignee: f.assignee.value.trim() || null,
    due_date: f.due_date.value || null, status: f.status.value, notes: f.notes.value.trim() || null,
    priority: +($('input[name=priority]:checked', f)?.value || 2),
    cost_center: f.cost_center.value || null, cost_center_name: f.cost_center_name.value || null
  };
  if (!t.title) return;
  const btn = $('#btn-save'); btn.disabled = true;
  try {
    if (S.editing) await store.update(S.editing.id, t); else await store.add(t);
    $('#sheet').close(); toast('اتحفظت ✔'); await refresh();
  } catch (e) { toast('خطأ: ' + e.message); }
  finally { btn.disabled = false; }
}

// ---------- Excel ----------
const XL_COLS = ['المهمة', 'الموقع', 'المسؤول', 'ميعاد التسليم', 'الأولوية', 'الحالة', 'كود مركز التكلفة', 'اسم مركز التكلفة', 'ملاحظات'];

async function exportExcel() {
  try {
    await loadXLSX();
    const f = FILTERS[S.filter] || FILTERS.open;
    const rows = S.tasks.filter(t => (!S.site || t.site === S.site) && f.fn(t)).map(t => ({
      'المهمة': t.title, 'الموقع': t.site || '', 'المسؤول': t.assignee || '', 'ميعاد التسليم': t.due_date || '',
      'الأولوية': PRIO[t.priority] || '', 'الحالة': STATUS[t.status] || '',
      'كود مركز التكلفة': t.cost_center || '', 'اسم مركز التكلفة': t.cost_center_name || '', 'ملاحظات': t.notes || '',
      'متأخرة (يوم)': isLate(t) ? daysBetween(t.due_date, today()) : ''
    }));
    const ws = XLSX.utils.json_to_sheet(rows.length ? rows : [Object.fromEntries(XL_COLS.map(c => [c, '']))]);
    ws['!cols'] = [{ wch: 40 }, { wch: 14 }, { wch: 14 }, { wch: 13 }, { wch: 8 }, { wch: 8 }, { wch: 20 }, { wch: 30 }, { wch: 30 }, { wch: 10 }];
    const wb = XLSX.utils.book_new(); wb.Workbook = { Views: [{ RTL: true }] };
    XLSX.utils.book_append_sheet(wb, ws, 'مهام الموقع');
    XLSX.writeFile(wb, `مهام-الموقع-${today()}.xlsx`);
  } catch (e) { toast('خطأ: ' + e.message); }
}

async function importTasks(file) {
  try {
    await loadXLSX();
    const wb = XLSX.read(await file.arrayBuffer(), { cellDates: true });
    const rows = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { defval: '' });
    const rs = Object.fromEntries(Object.entries(STATUS).map(([k, v]) => [v, k]));
    const rp = Object.fromEntries(Object.entries(PRIO).map(([k, v]) => [v, +k]));
    let n = 0;
    for (const r of rows) {
      const title = String(r['المهمة'] || '').trim(); if (!title) continue;
      let due = r['ميعاد التسليم'];
      due = due instanceof Date ? iso(due) : (String(due).trim().match(/^\d{4}-\d{2}-\d{2}$/) ? String(due).trim() : null);
      await store.add({
        title, site: String(r['الموقع'] || '').trim() || null, assignee: String(r['المسؤول'] || '').trim() || null,
        due_date: due, priority: rp[String(r['الأولوية']).trim()] || 2, status: rs[String(r['الحالة']).trim()] || 'open',
        cost_center: String(r['كود مركز التكلفة'] || '').trim() || null, cost_center_name: String(r['اسم مركز التكلفة'] || '').trim() || null,
        notes: String(r['ملاحظات'] || '').trim() || null
      });
      n++;
    }
    toast(`اتضاف ${n} مهمة من Excel`); await refresh();
  } catch (e) { toast('خطأ في الاستيراد: ' + e.message); }
}

async function importCostCenters(file) {
  const out = $('#cc-out'); out.textContent = 'بقرا الملف…';
  try {
    await loadXLSX();
    const wb = XLSX.read(await file.arrayBuffer());
    const aoa = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1, defval: null });
    const hi = aoa.findIndex(r => r && r.some(c => String(c ?? '').trim() === 'كود'));
    if (hi < 0) throw new Error('مش لاقي عمود "كود" في أول شيت');
    const H = aoa[hi].map(c => norm(String(c ?? '').trim()));
    const col = (...names) => H.findIndex(h => names.some(n => h === norm(n)));
    const cType = col('مجموعة/مركز تكلفة'), cItem = col('is_item'), cCode = col('كود'),
      cAr = col('الإسم العربى', 'الاسم العربي'), cEn = col('الإسم الإنجليزى', 'الاسم الانجليزي'), cPar = col('كود الأب');
    const seen = new Set(), rows = [];
    for (const r of aoa.slice(hi + 1)) {
      const code = String(r[cCode] ?? '').trim();
      if (!code || code === '#N/A') continue;
      const iv = cItem >= 0 ? r[cItem] : null;
      const is_item = (iv === 1 || iv === '1') ? true : (iv === 0 || iv === '0') ? false : String(r[cType] ?? '').includes('مركز');
      const k = code + '|' + is_item; if (seen.has(k)) continue; seen.add(k);
      rows.push({
        code, is_item,
        name_ar: String(r[cAr] ?? '').trim() || null, name_en: cEn >= 0 ? (String(r[cEn] ?? '').trim() || null) : null,
        parent_code: cPar >= 0 ? (String(r[cPar] ?? '').trim() || null) : null
      });
    }
    if (!rows.length) throw new Error('الملف مفيهوش أكواد');
    out.textContent = `لقيت ${rows.length} كود. برفع…`;
    await store.ccReplace(rows, n => out.textContent = `اترفع ${n} من ${rows.length}…`);
    out.textContent = `تمام ✔ اترفع ${rows.length} كود (${rows.filter(r => r.is_item).length} مركز تكلفة).`;
    loadSettings();
  } catch (e) { out.textContent = 'خطأ: ' + e.message; }
}

// ---------- settings / Siri ----------
async function loadSettings() {
  $('#acct-info').textContent = await store.account();
  try { const n = await store.ccCount(); $('#cc-count').textContent = n ? `الدليل الحالي: ${n} كود` : 'الدليل لسه مترفعش.'; }
  catch (e) { $('#cc-count').textContent = 'خطأ: ' + e.message + ' (اتأكد إنك شغّلت ملف SQL)'; }
  const token = await store.getToken().catch(() => null);
  $('#siri-token').textContent = token || '— دوس "عمل كود جديد"';
  if (store.kind === 'cloud') {
    const u = store.cfg.url + '/rest/v1/rpc/';
    $('#siri-url-add').textContent = u + 'siri_add_task';
    $('#siri-url-late').textContent = u + 'siri_late_tasks';
    $('#siri-url-today').textContent = u + 'siri_today';
    $('#siri-apikey').textContent = store.cfg.key;
  } else {
    ['#siri-url-add', '#siri-url-late', '#siri-url-today', '#siri-apikey'].forEach(s => $(s).textContent = 'Siri بيشتغل بعد الربط بـ Supabase');
  }
}

function newToken() {
  const b = new Uint8Array(24); crypto.getRandomValues(b);
  return [...b].map(x => x.toString(16).padStart(2, '0')).join('');
}

// ---------- tabs ----------
const TITLES = { site: 'متابعة الموقع', contracts: 'التعاقدات', purchases: 'طلبات الإحتياج', settings: 'الإعدادات' };
function switchTab(tab) {
  if (!TITLES[tab]) return;
  $$('.tabbar button').forEach(b => b.classList.toggle('active', b.dataset.tab === tab));
  // purchases = the contracts module in "need" mode (طلب إحتياج), same screen
  const mod = tab === 'purchases' ? 'contracts' : tab;
  $$('.module').forEach(m => m.hidden = m.id !== 'mod-' + mod);
  $('#top-title').textContent = TITLES[tab];
  if (tab === 'settings') loadSettings();
  if (mod === 'contracts' && window.PMContracts) window.PMContracts.show(tab === 'purchases' ? 'need' : 'ct');
  window.scrollTo(0, 0);
}

// ---------- events ----------
function wire() {
  $('#setup-save').onclick = () => {
    const url = $('#setup-url').value.trim().replace(/\/+$/, ''), key = $('#setup-key').value.trim();
    if (!/^https:\/\/.+/.test(url) || key.length < 20) return toast('اكتب الـ URL والـ key صح');
    if (/service_role|sb_secret_/.test(key)) return toast('ده المفتاح السري! حط الـ anon / publishable');
    localStorage.setItem('pm_cfg', JSON.stringify({ url, key })); boot();
  };
  $('#setup-demo').onclick = () => { localStorage.setItem('pm_cfg', JSON.stringify({ demo: true })); boot(); };
  const resetCfg = () => { if (getCfg()?.fixed) return toast('الربط متثبت في config.js'); localStorage.removeItem('pm_cfg'); location.reload(); };
  $('#login-reset').onclick = resetCfg;
  $('#btn-reset-cfg').onclick = resetCfg;

  $('#login-form').onsubmit = async e => {
    e.preventDefault(); $('#login-err').textContent = '';
    const sb = window.supabase.createClient(getCfg().url, getCfg().key);
    const { error } = await sb.auth.signInWithPassword({ email: $('#login-email').value.trim(), password: $('#login-pass').value });
    if (error) $('#login-err').textContent = 'الإيميل أو كلمة السر غلط';
    else boot();
  };
  $('#btn-logout').onclick = async () => { await store.logout(); location.reload(); };

  $$('.tabbar button').forEach(b => b.onclick = () => switchTab(b.dataset.tab));
  $$('.kpi').forEach(b => b.onclick = () => { S.filter = b.dataset.filter; render(); });
  $('#q').oninput = e => { S.q = e.target.value; render(); };
  $('#site-filter').onchange = e => { S.site = e.target.value; render(); };

  $('#task-list').onclick = async e => {
    const el = e.target.closest('[data-act]'); if (!el) return;
    const id = +el.closest('.task').dataset.id, t = S.tasks.find(x => +x.id === id);
    if (el.dataset.act === 'edit') return openSheet(t);
    try {
      await store.update(t.id, { status: t.status === 'done' ? 'open' : 'done' });
      toast(t.status === 'done' ? 'رجعت مفتوحة' : 'خلصت ✔'); await refresh();
    } catch (err) { toast('خطأ: ' + err.message); }
  };

  $('#fab-add').onclick = () => openSheet();
  $('#sheet-close').onclick = () => $('#sheet').close();
  $('#task-form').onsubmit = saveSheet;
  $('#btn-dup').onclick = () => openSheet(S.editing, true);
  $('#btn-del').onclick = async () => {
    if (!confirm('تحذف المهمة دي؟')) return;
    try { await store.remove(S.editing.id); $('#sheet').close(); toast('اتحذفت'); await refresh(); } catch (e) { toast('خطأ: ' + e.message); }
  };
  $$('.quick-dates button').forEach(b => b.onclick = () => form().due_date.value = addDays(+b.dataset.days));
  $('#cc-search').oninput = e => { clearTimeout(ccTimer); ccTimer = setTimeout(() => ccSearch(e.target.value), 250); };
  $('#cc-results').onclick = e => { const b = e.target.closest('button[data-code]'); if (b) setCC(b.dataset.code, b.dataset.name); };
  $('#cc-clear').onclick = () => setCC('', '');

  $('#btn-export').onclick = exportExcel;
  $('#btn-import').onclick = () => $('#import-file').click();
  $('#import-file').onchange = e => { if (e.target.files[0]) importTasks(e.target.files[0]); e.target.value = ''; };
  $('#btn-cc-import').onclick = () => $('#cc-file').click();
  $('#cc-file').onchange = e => { if (e.target.files[0]) importCostCenters(e.target.files[0]); e.target.value = ''; };

  $('#btn-token').onclick = async () => {
    if ($('#siri-token').textContent.length > 30 && !confirm('الكود القديم هيبطّل، ولازم تحدّث الاختصارات. أكمّل؟')) return;
    try { await store.saveToken(newToken()); toast('اتعمل كود جديد'); loadSettings(); } catch (e) { toast('خطأ: ' + e.message); }
  };
  $('#btn-test-siri').onclick = async () => {
    const tok = $('#siri-token').textContent;
    if (tok.length < 30) return toast('اعمل كود الأول');
    try { $('#siri-out').textContent = '🔊 ' + await store.testLate(tok); } catch (e) { $('#siri-out').textContent = 'خطأ: ' + e.message; }
  };
  $$('[data-copy]').forEach(b => b.onclick = async () => {
    try { await navigator.clipboard.writeText($('#' + b.dataset.copy).textContent); toast('اتنسخ'); } catch { toast('انسخ يدوي'); }
  });

  document.addEventListener('visibilitychange', () => { if (!document.hidden && store && !$('#app').hidden) refresh(); });
}

// shared helpers for other modules (contracts.js)
window.PM = { get store() { return store; }, toast, esc, norm, today, iso, loadScript, loadXLSX, fmtDate };

wire();
boot();
if ('serviceWorker' in navigator && location.protocol === 'https:') navigator.serviceWorker.register('sw.js');
})();
