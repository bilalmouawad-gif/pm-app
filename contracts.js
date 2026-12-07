/* PM-App — contracts module (طلبات التعاقد / BOQ).
   One request = header + items[] ; an item = one cost-center line:
   {id, type, cc_code, cc_name, description, unit, qty, price, note}
   Fast entry: one description/price × many buildings -> many lines.
   Export: Excel in the exact "BOQ" sheet format, or print/PDF. */
(() => {
'use strict';
const PM = window.PM;
const { toast, esc, norm, today, loadScript, loadXLSX } = PM;
const S = () => PM.store;
const $ = (s, r = document) => r.querySelector(s);
const $$ = (s, r = document) => [...r.querySelectorAll(s)];

const UNITS = ['م3', 'م2', 'م.ط', 'عدد', 'طن', 'كجم', 'مقطوعية'];
const STAT = { draft: ['مسودة', ''], sent: ['اتبعت', 'prog'], approved: ['اتعمد', 'today'], signed: ['اتمضى', 'ok'] };
const HEAD = ['TYPE', 'Cost Center Code', 'Cost Center Name', 'البيان', 'الوحدة', 'الكمية', 'السعر الجديد', 'الإجمالى', 'ملاحـظـــــــــــــات'];
const WIDTHS = [30, 27.9, 46.9, 81.8, 7.1, 11.8, 11.2, 18.7, 27.9];
const EXCELJS = 'https://cdn.jsdelivr.net/npm/exceljs@4.4.0/dist/exceljs.min.js';

const uid = () => (crypto.randomUUID ? crypto.randomUUID() : Date.now().toString(36) + Math.random().toString(36).slice(2));
const num = v => { const n = parseFloat(String(v ?? '').replace(/,/g, '')); return isFinite(n) ? n : 0; };
const money = n => num(n).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
const lineTotal = it => num(it.qty) * num(it.price);
const reqTotal = r => (r.items || []).reduce((s, it) => s + lineTotal(it), 0);
const actOf = code => String(code || '').split('-').slice(2).join('-');
const bldOf = code => String(code || '').split('-')[1] || '';
const isBld = b => /^\d{2}$/.test(b) && b !== '00';
const gkey = it => norm(it.description).replace(/\s+/g, ' ').trim() + '|' + norm(it.unit);

let reqs = [], cur = null, projects = null, blds = [], sel = new Set(), qmap = {};
let saveTimer, chain = Promise.resolve(), wired = false;

// ================= list =================
async function show() {
  if (!wired) wire();
  if (cur) return;                      // editor open: stay there
  try { reqs = await S().reqList(); } catch (e) { toast('خطأ: ' + e.message); reqs = []; }
  renderList();
}

function renderList() {
  $('#ct-listview').hidden = false; $('#ct-editor').hidden = true;
  const q = norm($('#ct-q').value.trim());
  const rows = reqs.filter(r => !q || norm([r.title, r.contractor, r.project_name, r.project_code,
    ...(r.items || []).map(i => i.description)].join(' ')).includes(q));
  $('#dl-contractors').innerHTML = [...new Set(reqs.map(r => r.contractor).filter(Boolean))].map(c => `<option value="${esc(c)}">`).join('');
  $('#ct-list').innerHTML = rows.length ? rows.map(r => {
    const [lbl, cls] = STAT[r.status] || STAT.draft;
    return `<div class="card ct-card" data-id="${esc(r.id)}">
      <div class="t-body" data-act="open">
        <div class="t-title">${esc(r.title || 'طلب بدون اسم')}</div>
        <div class="meta">${r.contractor ? `<span>👷 ${esc(r.contractor)}</span>` : ''}${r.project_name || r.project_code ? `<span>🏗 ${esc(r.project_name || r.project_code)}</span>` : ''}
          <span>${(r.items || []).length} سطر</span><b>${money(reqTotal(r))}</b>
          <span class="badge ${cls}">${lbl}</span>${r.req_date ? `<span>${esc(PM.fmtDate(r.req_date))}</span>` : ''}</div>
      </div>
      <div class="ct-card-act">
        <button class="btn small ghost" data-act="dup" title="نسخ">⧉</button>
        <button class="btn small ghost" data-act="xlsx" title="Excel">⬇</button>
      </div></div>`;
  }).join('') : `<div class="empty"><b>📄</b>${reqs.length ? 'مفيش نتايج' : 'مفيش طلبات تعاقد لسه — دوس + وابدأ'}</div>`;
}

// ================= editor =================
function blank() {
  return { title: '', contractor: '', project_code: '', project_name: '', status: 'draft', note: '', req_date: today(), items: [] };
}

async function openEditor(r) {
  cur = JSON.parse(JSON.stringify(r));
  cur.items = (cur.items || []).map(it => ({ ...it, id: it.id || uid() }));
  $('#ct-listview').hidden = true; $('#ct-editor').hidden = false; $('#ct-menu').hidden = true;
  $('#ct-title').value = cur.title || ''; $('#ct-contractor').value = cur.contractor || '';
  $('#ct-status').value = cur.status || 'draft'; $('#ct-date').value = cur.req_date || '';
  $('#ct-note').value = cur.note || ''; $('#ct-saved').textContent = cur.id ? '' : 'جديد';
  clearAdd(true); sel = new Set(); qmap = {};
  window.scrollTo(0, 0);
  renderLines();
  await loadProjects();
  await loadBuildings();
}

async function loadProjects() {
  if (!projects) { try { projects = await S().ccProjects(); } catch { projects = []; } }
  const opts = projects.map(p => `<option value="${esc(p.code)}">${esc(p.code)} — ${esc(p.name_ar)}</option>`);
  if (cur.project_code && !projects.some(p => p.code === cur.project_code))
    opts.unshift(`<option value="${esc(cur.project_code)}">${esc(cur.project_code)} — ${esc(cur.project_name)}</option>`);
  $('#ct-project').innerHTML = `<option value="">— اختار —</option>${opts.join('')}<option value="__manual">✎ كود مشروع يدوي…</option>`;
  $('#ct-project').value = cur.project_code || '';
}

async function loadBuildings() {
  blds = [];
  if (cur.project_code) { try { blds = await S().ccBuildings(cur.project_code); } catch { blds = []; } }
  blds = blds.map(b => ({ b: bldOf(b.code), label: (String(b.name_ar).split(' - ').pop() || bldOf(b.code)).trim() }))
    .sort((x, y) => (isBld(y.b) - isBld(x.b)) || x.b.localeCompare(y.b, 'en', { numeric: true }));
  renderBlds();
}

function renderBlds() {
  $('#ct-blds').innerHTML = blds.length
    ? blds.map(x => `<button type="button" class="chip${sel.has(x.b) ? ' on' : ''}" data-b="${esc(x.b)}">${esc(x.label)}</button>`).join('')
    : `<span class="muted">${cur.project_code ? 'مفيش عمارات للمشروع ده في الدليل — اكتب الأرقام تحت' : 'اختار المشروع الأول'}</span>`;
  renderQgrid();
}

function chosenBlds() {
  const manual = $('#ct-bld-manual').value.split(/[\s,،]+/).map(s => s.trim()).filter(Boolean);
  const order = blds.map(x => x.b);
  return [...new Set([...order.filter(b => sel.has(b)), ...manual])];
}

function renderQgrid() {
  const list = chosenBlds();
  const lab = b => (blds.find(x => x.b === b) || {}).label || b;
  $('#ct-qgrid').innerHTML = list.map(b => `<label><span>${esc(lab(b))}</span>
    <input type="number" inputmode="decimal" step="any" data-q="${esc(b)}" value="${esc(qmap[b] ?? '')}" placeholder="${esc($('#ct-qall').value)}"></label>`).join('');
  $('#ct-add-btn').textContent = list.length ? `إضافة ${list.length} سطر` : 'إضافة السطور';
}

function clearAdd(all) {
  for (const id of ['#ct-desc', '#ct-price', '#ct-type', '#ct-act', '#ct-act-q', '#ct-qall', '#ct-lib-q']) $(id).value = '';
  $('#ct-lib').innerHTML = ''; $('#ct-act-res').innerHTML = ''; $('#ct-add-err').textContent = '';
  if (all) { $('#ct-unit').value = 'م3'; $('#ct-bld-manual').value = ''; }
  qmap = {}; renderUnits();
}

function renderUnits() {
  const u = $('#ct-unit').value;
  $('#ct-units').innerHTML = UNITS.map(x => `<button type="button" class="chip${x === u ? ' on' : ''}" data-u="${esc(x)}">${esc(x)}</button>`).join('');
}

// ---- library of previous items (from all requests) ----
function library() {
  const m = new Map();
  for (const r of [cur, ...reqs.filter(x => x.id !== cur.id)]) for (const it of r.items || []) {
    const k = gkey(it); if (!it.description || m.has(k)) continue;
    m.set(k, { description: it.description, unit: it.unit, price: it.price, act: actOf(it.cc_code), type: it.type || '', src: r.contractor || r.title });
  }
  return [...m.values()];
}

function libSearch(q) {
  const ws = norm(q).split(/\s+/).filter(Boolean);
  if (!ws.length) { $('#ct-lib').innerHTML = ''; return; }
  const hits = library().filter(x => { const d = norm(x.description); return ws.every(w => d.includes(w)); }).slice(0, 15);
  $('#ct-lib').innerHTML = hits.length ? hits.map((x, i) => `<button type="button" data-i="${i}">${esc(x.description)}
    <code>${esc(x.unit)} · ${money(x.price)} · ${esc(x.act)}${x.src ? ' · ' + esc(x.src) : ''}</code></button>`).join('')
    : '<div class="none">مفيش بند زي كده في طلباتك القديمة</div>';
  $('#ct-lib').onclick = e => {
    const b = e.target.closest('button[data-i]'); if (!b) return;
    fillAdd(hits[+b.dataset.i]); $('#ct-lib').innerHTML = ''; $('#ct-lib-q').value = '';
  };
}

function fillAdd(x) {
  $('#ct-desc').value = x.description || ''; $('#ct-unit').value = x.unit || '';
  $('#ct-price').value = x.price ?? ''; $('#ct-act').value = x.act || ''; $('#ct-type').value = x.type || '';
  renderUnits();
}

let actTimer;
async function actSearch(q) {
  if (q.trim().length < 2) { $('#ct-act-res').innerHTML = ''; return; }
  let rows = [];
  try { rows = await S().ccSearch(q.trim()); } catch (e) { $('#ct-act-res').innerHTML = `<div class="none">${esc(e.message)}</div>`; return; }
  // prefer codes of the chosen project, one row per activity suffix
  const seen = new Set(), out = [];
  const pc = cur.project_code;
  rows.sort((a, b) => (b.code.startsWith(pc + '-') ? 1 : 0) - (a.code.startsWith(pc + '-') ? 1 : 0));
  for (const r of rows) { const a = actOf(r.code); if (!a || seen.has(a)) continue; seen.add(a); out.push(r); }
  $('#ct-act-res').innerHTML = out.length ? out.map(r => `<button type="button" data-a="${esc(actOf(r.code))}">${esc(r.name_ar)}<code>${esc(r.code)}</code></button>`).join('')
    : '<div class="none">مفيش نتايج — اتأكد إن دليل مراكز التكلفة مرفوع (الإعدادات)</div>';
}

async function addLines() {
  const err = $('#ct-add-err'); err.textContent = '';
  const desc = $('#ct-desc').value.trim(), unit = $('#ct-unit').value.trim();
  const price = $('#ct-price').value, act = $('#ct-act').value.trim().replace(/^-+|-+$/g, ''), type = $('#ct-type').value.trim();
  const list = chosenBlds();
  if (!desc) return err.textContent = 'اكتب البيان';
  if (!cur.project_code) return err.textContent = 'اختار المشروع';
  if (!list.length) return err.textContent = 'اختار عمارة واحدة على الأقل';
  const qall = $('#ct-qall').value;
  const lines = list.map(b => ({ id: uid(), type, cc_code: act ? `${cur.project_code}-${b}-${act}` : `${cur.project_code}-${b}`,
    cc_name: '', description: desc, unit, qty: num(qmap[b] !== undefined && qmap[b] !== '' ? qmap[b] : qall), price: num(price), note: cur.note || '' }));
  let missing = 0;
  try {
    const found = new Map((await S().ccLookup(lines.map(l => l.cc_code))).map(r => [r.code, r.name_ar]));
    for (const l of lines) { l.cc_name = found.get(l.cc_code) || ''; if (!l.cc_name) missing++; }
  } catch { missing = lines.length; }
  cur.items.push(...lines);
  clearAdd(false); renderQgrid(); renderLines(); queueSave();
  toast(`اتضاف ${lines.length} سطر` + (missing ? ` — ${missing} كود مش لاقي اسمه في الدليل` : ''));
}

// ---- lines grouped by description+unit ----
function groups() {
  const m = new Map();
  for (const it of cur.items) { const k = gkey(it); if (!m.has(k)) m.set(k, []); m.get(k).push(it); }
  return [...m.values()];
}

function renderLines() {
  const gs = groups();
  $('#ct-lines').innerHTML = gs.map((its, gi) => {
    const p0 = its[0].price, same = its.every(i => num(i.price) === num(p0));
    const n0 = its[0].note || '', sameN = its.every(i => (i.note || '') === n0);
    return `<div class="card pad ct-group" data-g="${gi}">
      <textarea class="ct-gdesc" rows="2" data-f="description" aria-label="البيان">${esc(its[0].description)}</textarea>
      <div class="grid3">
        <label>الوحدة<input data-f="unit" value="${esc(its[0].unit)}"></label>
        <label>السعر<input data-f="price" type="number" inputmode="decimal" step="any" value="${same ? esc(p0) : ''}" placeholder="${same ? '' : 'أسعار مختلفة'}"></label>
        <label>TYPE<input data-f="type" value="${esc(its[0].type || '')}"></label>
      </div>
      <label>ملاحظات<input data-f="note" value="${sameN ? esc(n0) : ''}" placeholder="${sameN ? '' : 'ملاحظات مختلفة'}"></label>
      <div class="ct-rows">${its.map(it => `<div class="ct-row" data-id="${esc(it.id)}">
        <div class="ct-cc"><b>${esc(bldOf(it.cc_code) || '—')}</b><code>${esc(it.cc_code)}</code>
          <small class="${it.cc_name ? '' : 'warn'}">${esc(it.cc_name || 'الكود مش في الدليل')}</small></div>
        <input class="ct-qty" type="number" inputmode="decimal" step="any" value="${esc(it.qty)}" aria-label="الكمية">
        <span class="ct-lt"><span>${money(lineTotal(it))}</span>${same ? '' : `<small>@${money(it.price)}</small>`}</span>
        <button class="x" data-del="${esc(it.id)}" aria-label="حذف السطر">✕</button></div>`).join('')}</div>
      <div class="ct-gfoot"><span>${its.length} سطر · <b class="ct-gt">${money(its.reduce((s, i) => s + lineTotal(i), 0))}</b></span>
        <span><button class="btn small" data-gact="more">＋ عمارات تانية</button>
        <button class="btn small ghost danger" data-gact="del">حذف البند</button></span></div>
    </div>`;
  }).join('') || '<div class="empty"><b>🧱</b>لسه مفيش بنود — ضيف من فوق</div>';
  totals();
}

function totals() {
  $('#ct-count').textContent = `${cur.items.length} سطر · ${groups().length} بند`;
  $('#ct-total').textContent = money(reqTotal(cur));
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
    if (!snap.title?.trim()) snap.title = 'طلب بدون اسم';
    try {
      const row = await S().reqSave(snap);
      if (!snap.id && row?.id) snap.id = row.id;
      const i = reqs.findIndex(x => x.id === snap.id);
      const copy = JSON.parse(JSON.stringify({ ...snap, updated_at: row?.updated_at || new Date().toISOString() }));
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
  c.title = (c.title || '') + ' (نسخة)'; c.status = 'draft'; c.req_date = today();
  c.items = (c.items || []).map(it => ({ ...it, id: uid() }));
  cur = null;
  await openEditor(c); await flush();
  toast('اتنسخ — غيّر اللي محتاجه');
}

// ================= Excel / print =================
async function exportExcel(r) {
  if (!(r.items || []).length) return toast('مفيش بنود');
  toast('بجهز ملف الـ Excel…');
  try { if (!window.ExcelJS) await loadScript(EXCELJS); } catch (e) { return toast(e.message); }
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
  t.value = [r.title, r.contractor && !String(r.title).includes(r.contractor) ? r.contractor : '', r.project_name].filter(Boolean).join(' — ');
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

  const buf = await wb.xlsx.writeBuffer();
  const name = (String(r.title || 'BOQ').replace(/[\\/:*?"<>|]+/g, ' ').trim() || 'BOQ') + '.xlsx';
  const file = new File([buf], name, { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  if (navigator.canShare && navigator.canShare({ files: [file] }) && /iPhone|iPad|Android/i.test(navigator.userAgent)) {
    try { await navigator.share({ files: [file], title: name }); return; } catch (e) { if (e.name === 'AbortError') return; }
  }
  const a = document.createElement('a'); a.href = URL.createObjectURL(file); a.download = name;
  document.body.appendChild(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(a.href), 5000);
}

function printReq(r) {
  if (!(r.items || []).length) return toast('مفيش بنود');
  const title = [r.title, r.project_name].filter(Boolean).join(' — ');
  $('#print-area').innerHTML = `<h1>${esc(title)}</h1>
    <table><thead><tr>${HEAD.map(x => `<th>${esc(x)}</th>`).join('')}</tr></thead><tbody>
    ${r.items.map(it => `<tr><td>${esc(it.type)}</td><td class="ltr">${esc(it.cc_code)}</td><td class="g">${esc(it.cc_name)}</td>
      <td class="d">${esc(it.description)}</td><td>${esc(it.unit)}</td><td>${money(it.qty)}</td><td>${money(it.price)}</td>
      <td>${money(lineTotal(it))}</td><td>${esc(it.note)}</td></tr>`).join('')}
    <tr class="tot"><td colspan="7">الإجمالى</td><td>${money(reqTotal(r))}</td><td></td></tr></tbody></table>`;
  document.body.classList.add('printing');
  const done = () => { document.body.classList.remove('printing'); window.removeEventListener('afterprint', done); };
  window.addEventListener('afterprint', done);
  setTimeout(() => window.print(), 50);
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
      const d = g(r, 'desc'); if (!d || norm(d).includes('مما جميعه') || norm(d).includes('الاجمالي')) continue;
      const q = num(g(r, 'qty')), p = num(g(r, 'price'));
      if (!q && !p && !g(r, 'code')) continue;
      items.push({ id: uid(), type: g(r, 'type'), cc_code: g(r, 'code'), cc_name: g(r, 'name'), description: d,
        unit: g(r, 'unit'), qty: q, price: p, note: g(r, 'note') });
    }
    if (!items.length) return toast('مفيش سطور اتقرت');
    cur.items.push(...items);
    if (!cur.project_code) {
      const pc = (items.find(i => /^\d{3}-/.test(i.cc_code)) || {}).cc_code?.slice(0, 3);
      if (pc) { cur.project_code = pc; cur.project_name = (projects || []).find(p => p.code === pc)?.name_ar || ''; await loadProjects(); await loadBuildings(); }
    }
    renderLines(); queueSave(); toast(`اتقرى ${items.length} سطر`);
  } catch (e) { toast('خطأ في الملف: ' + e.message); }
}

// ================= wiring =================
function wire() {
  wired = true;
  $('#ct-q').oninput = renderList;
  $('#ct-new').onclick = () => openEditor(blank());
  $('#ct-list').onclick = e => {
    const card = e.target.closest('.ct-card'); if (!card) return;
    const r = reqs.find(x => String(x.id) === card.dataset.id); if (!r) return;
    const act = e.target.closest('[data-act]')?.dataset.act;
    if (act === 'dup') duplicate(r);
    else if (act === 'xlsx') exportExcel(r);
    else openEditor(r);
  };

  $('#ct-back').onclick = back;
  $('#ct-xlsx').onclick = () => exportExcel(cur);
  $('#ct-print').onclick = () => printReq(cur);
  $('#ct-more').onclick = () => { $('#ct-menu').hidden = !$('#ct-menu').hidden; };
  $('#ct-import').onclick = () => $('#ct-import-file').click();
  $('#ct-import-file').onchange = e => { const f = e.target.files[0]; e.target.value = ''; $('#ct-menu').hidden = true; if (f) importBOQ(f); };
  $('#ct-dup').onclick = () => { $('#ct-menu').hidden = true; duplicate(cur); };
  $('#ct-del').onclick = async () => {
    if (!confirm('تمسح الطلب ده نهائي؟')) return;
    clearTimeout(saveTimer); await chain;
    try { if (cur.id) await S().reqDelete(cur.id); reqs = reqs.filter(x => x.id !== cur.id); cur = null; renderList(); toast('اتمسح'); }
    catch (e) { toast('خطأ: ' + e.message); }
  };

  const bind = (id, f) => { $(id).oninput = () => { cur[f] = $(id).value; queueSave(); }; };
  bind('#ct-title', 'title'); bind('#ct-contractor', 'contractor'); bind('#ct-date', 'req_date');
  $('#ct-status').onchange = () => { cur.status = $('#ct-status').value; queueSave(); };
  $('#ct-note').onchange = () => {
    const old = cur.note || '', nv = $('#ct-note').value.trim();
    // carry the new default note to lines that still had the old one
    for (const it of cur.items) if ((it.note || '') === old) it.note = nv;
    cur.note = nv; renderLines(); queueSave();
  };
  $('#ct-project').onchange = async () => {
    let v = $('#ct-project').value, name = '';
    if (v === '__manual') {
      v = (prompt('كود المشروع (3 أرقام، مثلاً 112)') || '').trim();
      if (!v) { $('#ct-project').value = cur.project_code || ''; return; }
      name = (prompt('اسم المشروع') || '').trim();
    } else name = (projects.find(p => p.code === v) || {}).name_ar || '';
    cur.project_code = v; cur.project_name = name; sel = new Set(); qmap = {};
    await loadProjects(); await loadBuildings(); queueSave();
  };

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

  // lines
  const L = $('#ct-lines');
  L.oninput = e => {
    const q = e.target.closest('.ct-qty'); if (!q) return;
    const it = cur.items.find(x => x.id === q.closest('.ct-row').dataset.id); if (!it) return;
    it.qty = num(q.value);
    q.closest('.ct-row').querySelector('.ct-lt > span').textContent = money(lineTotal(it));
    const its = groups()[+q.closest('.ct-group').dataset.g] || [];
    q.closest('.ct-group').querySelector('.ct-gt').textContent = money(its.reduce((s, i) => s + lineTotal(i), 0));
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
      // pre-select buildings that don't have this item yet
      const have = new Set(its.map(i => bldOf(i.cc_code)));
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
