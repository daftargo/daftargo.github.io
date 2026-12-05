import { FIELDS, readFile, parseCSV, pdfRowsFromItems, detectHeaderRow, autoMap, convert, toShopifyCSV, toWooCSV, toReviewCSV, DEFAULT_OPTIONS,
  detectStoreColumns, storeIndex, planUpdate, toUpdateCSV, toUpdateReport } from './engine.js';
import { T } from './i18n.js';

const $ = (s, r = document) => r.querySelector(s);
const $$ = (s, r = document) => [...r.querySelectorAll(s)];
const lsGet = (k) => { try { return localStorage.getItem(k); } catch { return null; } };
const lsSet = (k, v) => { try { localStorage.setItem(k, v); } catch { /* storage blocked */ } };
const lsDel = (k) => { try { localStorage.removeItem(k); } catch { /* storage blocked */ } };

let lang = lsGet('dg_lang') || 'ar';
let st = { mode: 'new', file: null, name: '', sheetName: '', headerRow: 0, map: {}, result: null, tab: 'prod',
  store: null, storeName: '', plan: null, tplApplied: false };
const t = (k) => (T[lang] && T[lang][k] != null ? T[lang][k] : k);
const esc = (s) => String(s ?? '').replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));

function applyLang() {
  document.documentElement.lang = lang; document.documentElement.dir = lang === 'ar' ? 'rtl' : 'ltr';
  $$('[data-i]').forEach((el) => { el.textContent = t(el.dataset.i); });
  $('#langBtn').textContent = t('lang');
  $('#helpList').innerHTML = T[lang].help.map((x) => `<li>${esc(x)}</li>`).join('');
  $('#importList').innerHTML = T[lang].imp.map((x) => `<li>${esc(x)}</li>`).join('');
  $('#faqList').innerHTML = T[lang].faq.map(([q, a]) => `<details><summary>${esc(q)}</summary><p>${esc(a)}</p></details>`).join('');
  document.title = lang === 'ar' ? 'DaftarGo — ملف أسعار المورد إلى ملف استيراد شوبيفاي' : 'DaftarGo — Supplier price list to Shopify CSV';
  renderTabs();
  if (st.file) { renderMap(); renderPreview(); recompute(); }
  if (st.store) renderStoreInfo();
}
$('#langBtn').onclick = () => { lang = lang === 'ar' ? 'en' : 'ar'; lsSet('dg_lang', lang); applyLang(); };

function showErr(msg) { const e = $('#err'); e.textContent = msg; e.classList.toggle('hidden', !msg); }

// ---------- mode: new products or update existing ones ----------
function setMode(m) {
  st.mode = m; st.tab = 'prod';
  $$('#modes .mode').forEach((b) => b.classList.toggle('on', b.dataset.mode === m));
  $('#modeHint').textContent = t(m === 'new' ? 'mode_new_h' : 'mode_update_h');
  $('#s2b').classList.toggle('hidden', m !== 'update');
  $('#updOpts').classList.toggle('hidden', m !== 'update');
  renderTabs(); recompute();
}
$$('#modes .mode').forEach((b) => { b.onclick = () => setMode(b.dataset.mode); });

function renderTabs() {
  const upd = st.mode === 'update';
  const tabs = $$('.tabs button');
  tabs[0].textContent = t(upd ? 'tab_changes' : 'tab_prod');
  tabs[1].textContent = t('tab_held');
  tabs[2].textContent = t(upd ? 'tab_same' : 'tab_check');
  $('#dlShop').textContent = t(upd ? 'dl_shop_upd' : 'dl_shop');
  $('#dlWoo').textContent = t(upd ? 'dl_woo_upd' : 'dl_woo');
  $('#dlRev').textContent = t(upd ? 'dl_rev_upd' : 'dl_rev');
  $('#dlNote').textContent = t(upd ? 'dl_note_upd' : 'dl_note');
}

// ---------- supplier file ----------
// pdf.js is loaded on demand, only when a PDF is dropped
const PDF_BASE = 'https://cdn.jsdelivr.net/npm/pdfjs-dist@4.10.38/build/';
function pdfLib() {
  if (!window.__dgPdf) {
    window.__dgPdf = import(PDF_BASE + 'pdf.min.mjs').then((lib) => {
      lib.GlobalWorkerOptions.workerSrc = PDF_BASE + 'pdf.worker.min.mjs';
      return lib;
    });
  }
  return window.__dgPdf;
}
async function pdfItems(bytes) {
  const lib = await pdfLib();
  const doc = await lib.getDocument({ data: new Uint8Array(bytes) }).promise;
  const items = [];
  const pages = Math.min(doc.numPages, 40);
  for (let p = 1; p <= pages; p++) {
    const page = await doc.getPage(p);
    const tc = await page.getTextContent();
    for (const it of tc.items) items.push({ s: it.str, x: it.transform[4], y: it.transform[5], w: it.width });
    if (items.length > 60000) break;
  }
  return items;
}
const isPdfFile = (bytes, name) => /\.pdf$/i.test(name) ||
  (bytes.byteLength > 4 && bytes[0] === 0x25 && bytes[1] === 0x50 && bytes[2] === 0x44 && bytes[3] === 0x46);

async function loadPdf(bytes, name) {
  let items;
  try { items = await pdfItems(bytes); } catch (e) { return showErr(t('e_pdf_lib')); }
  const built = pdfRowsFromItems(items);
  if (built.error === 'no_text') return showErr(t('e_pdf_notext'));
  if (built.error === 'no_header') return showErr(t('e_pdf_nohead'));
  st.file = { sheets: [{ name: 'PDF', rows: built.rows }], encoding: 'pdf' };
  st.name = name; st.isPdf = true;
  selectSheet('PDF');
  $('#work').classList.remove('hidden');
  $('#srcNote').textContent = t('pdf_warn');
  $('#s2').scrollIntoView({ behavior: 'smooth', block: 'start' });
}

async function loadBytes(bytes, name) {
  showErr('');
  $('#srcNote').textContent = '';
  st.isPdf = false;
  if (isPdfFile(bytes, name)) return loadPdf(bytes, name);
  if (!window.XLSX) return showErr(t('e_lib'));
  if (bytes.byteLength > 20 * 1024 * 1024) return showErr(t('e_big'));
  try {
    const f = readFile(window.XLSX, new Uint8Array(bytes), name);
    if (!f.sheets.length) return showErr(t('e_none'));
    st.file = f; st.name = name; st.isPdf = false;
    $('#srcNote').textContent = '';
    let best = null;
    for (const s of f.sheets) {
      const h = detectHeaderRow(s.rows); const m = autoMap(s.rows[h] || []);
      const score = Object.keys(m).length * 100 + s.rows.length;
      if (!best || score > best.score) best = { s, score };
    }
    selectSheet(best.s.name);
    $('#work').classList.remove('hidden');
    $('#s2').scrollIntoView({ behavior: 'smooth', block: 'start' });
  } catch (e) { showErr(t('e_read') + (e.message || e)); }
}

function sheet() { return st.file.sheets.find((s) => s.name === st.sheetName); }
function selectSheet(name) {
  st.sheetName = name;
  $('#sheetSel').innerHTML = st.file.sheets.map((s) => `<option ${s.name === name ? 'selected' : ''}>${esc(s.name)}</option>`).join('');
  st.headerRow = detectHeaderRow(sheet().rows);
  st.map = autoMap(sheet().rows[st.headerRow] || []);
  st.tplApplied = restoreTemplate();
  $('#hdrRow').value = st.headerRow + 1;
  renderMap(); renderPreview(); recompute();
}
$('#sheetSel').onchange = (e) => selectSheet(e.target.value);
$('#hdrRow').onchange = (e) => {
  st.headerRow = Math.max(0, Math.min(sheet().rows.length - 2, Number(e.target.value) - 1));
  st.map = autoMap(sheet().rows[st.headerRow] || []);
  st.tplApplied = restoreTemplate();
  renderMap(); renderPreview(); recompute();
};

// Saved supplier layouts: remembered in this browser only, keyed by the header row.
function sig() { return 'dg_tpl:' + (sheet().rows[st.headerRow] || []).map((h) => String(h).trim().toLowerCase()).join('|'); }
function restoreTemplate() {
  try {
    const raw = lsGet(sig()); if (!raw) return false;
    const t0 = JSON.parse(raw); if (t0.map) st.map = t0.map;
    const o = t0.opts || {};
    for (const [id, v] of Object.entries(o)) { const el = document.getElementById(id); if (el) el.value = v; }
    return true;
  } catch { return false; }
}
function saveTemplate() {
  try {
    const opts = {}; $$('#s3 select, #s3 input').forEach((el) => { opts[el.id] = el.value; });
    lsSet(sig(), JSON.stringify({ map: st.map, opts }));
    st.tplApplied = true;
  } catch { /* storage may be blocked */ }
}
function renderTplNote() {
  const el = $('#tplNote');
  el.innerHTML = st.tplApplied
    ? `<span class="tag ok">${esc(t('tpl_saved'))}</span> <button type="button" class="mini" id="tplClear">${esc(t('tpl_clear'))}</button>`
    : '';
  const b = $('#tplClear'); if (b) b.onclick = () => { lsDel(sig()); st.tplApplied = false; renderTplNote(); };
}

function renderMap() {
  const headers = sheet().rows[st.headerRow] || [];
  const opts = (sel) => `<option value="">${esc(t('none'))}</option>` + headers.map((h, i) => `<option value="${i}" ${sel === i ? 'selected' : ''}>${esc(h || '#' + (i + 1))}</option>`).join('');
  $('#mapgrid').innerHTML = FIELDS.map((f) => `<div><label>${esc(t('f_' + f))}${f === 'title' ? ' <span class="req">*</span>' : ''}</label><select data-f="${f}">${opts(st.map[f])}</select></div>`).join('');
  $$('#mapgrid select').forEach((s) => s.onchange = () => {
    if (s.value === '') delete st.map[s.dataset.f]; else st.map[s.dataset.f] = Number(s.value);
    recompute();
  });
  renderTplNote();
}
function renderPreview() {
  const rows = sheet().rows.slice(st.headerRow, st.headerRow + 7);
  $('#prev').innerHTML = rows.map((r, i) => `<tr>${r.map((c) => (i === 0 ? `<th>${esc(c)}</th>` : `<td>${esc(c)}</td>`)).join('')}</tr>`).join('');
}

// ---------- store export (update mode) ----------
async function loadStore(bytes, name) {
  showErr('');
  if (!window.XLSX) return showErr(t('e_lib'));
  try {
    const f = readFile(window.XLSX, new Uint8Array(bytes), name);
    if (!f.sheets.length) return showErr(t('e_none'));
    // the store file is a plain table: pick the sheet whose first row looks like a header
    const s = f.sheets.find((x) => Object.keys(detectStoreColumns(x.rows[0] || [])).length >= 2) || f.sheets[0];
    useStoreRows(s.rows, name);
  } catch (e) { showErr(t('e_store_read') + (e.message || e)); }
}
// the demo store file is built here so the site needs no extra download
function useStoreRows(rows, name) {
  const headerRow = detectHeaderRow(rows);
  const cols = detectStoreColumns(rows[headerRow] || []);
  st.store = storeIndex({ rows, headerRow }, cols);
  st.storeName = name;
  renderStoreInfo();
  recompute();
}
const DEMO_STORE = [
  'Handle,Title,Variant SKU,Variant Price,Variant Inventory Qty',
  'glass-cups-set,طقم أكواب زجاج,000123,150.00,15',
  'ceramic-bowl,وعاء سيراميك,H002,240.00,8',
  'bamboo-board,لوح تقطيع بامبو,H021,250.00,2',
  'cotton-towel,منشفة قطنية,H009,75.00,0',
  'store-only-mug,مج من عندك,STORE-1,90.00,4',
].join('\n');

function renderStoreInfo() {
  const el = $('#storeInfo'); if (!el) return;
  if (!st.store) { el.textContent = ''; return; }
  const c = st.store.cols;
  const missing = ['sku', 'price'].filter((f) => c[f] === undefined).map((f) => t('sc_' + f));
  el.innerHTML = `<b>${st.store.usable}</b> ${esc(t('u_found'))} · ${esc(t('u_cols'))}: ` +
    ['sku', 'handle', 'title', 'price', 'stock', 'barcode'].filter((f) => c[f] !== undefined).map((f) => esc(t('sc_' + f))).join('، ') +
    (missing.length ? ` <span class="tag hold">${esc(t('u_missing'))}: ${missing.join('، ')}</span>` : '');
}
$('#fileStore').onchange = async (e) => { const f = e.target.files[0]; if (f) loadStore(await f.arrayBuffer(), f.name); };
const dropStore = $('#dropStore');
['dragover', 'dragenter'].forEach((ev) => dropStore.addEventListener(ev, (e) => { e.preventDefault(); dropStore.classList.add('over'); }));
['dragleave', 'drop'].forEach((ev) => dropStore.addEventListener(ev, (e) => { e.preventDefault(); dropStore.classList.remove('over'); }));
dropStore.addEventListener('drop', async (e) => { const f = e.dataTransfer.files[0]; if (f) loadStore(await f.arrayBuffer(), f.name); });
$('#storeSample').onclick = () => useStoreRows(parseCSV(DEMO_STORE), 'demo-store.csv');

function options() {
  return {
    ...DEFAULT_OPTIONS,
    status: $('#o_status').value, pricingMode: $('#o_mode').value,
    markupPercent: Number($('#o_markup').value) || 0, markupFixed: Number($('#o_fixed').value) || 0,
    rounding: $('#o_round').value, fxRate: Number($('#o_fx').value) || 1,
    vendorOverride: $('#o_vendor').value.trim(), inStockQty: Math.max(0, Number($('#o_instock').value) || 0),
    weightUnit: $('#o_wunit').value, language: lang,
    maxChangePercent: Number($('#u_maxchange').value) || 0, updateStock: $('#u_updstock').value === '1',
  };
}
$$('#s3 select, #s3 input').forEach((el) => el.addEventListener('input', () => recompute()));
$$('.tabs button').forEach((b) => b.onclick = () => { st.tab = b.dataset.tab; $$('.tabs button').forEach((x) => x.classList.toggle('on', x === b)); renderOut(); });

const box = (cls, n, l) => `<div class="stat ${cls}"><b>${n}</b>${esc(t(l))}</div>`;

function need(sel) { $$('.dl button').forEach((b) => (b.disabled = sel)); }

function recompute() {
  if (!st.file) return;
  if (st.mode === 'update') return recomputeUpdate();
  if (st.map.title === undefined || (st.map.price === undefined && st.map.cost === undefined)) {
    st.result = null; $('#stats').innerHTML = `<div class="err" style="grid-column:1/-1">${esc(t('e_need'))}</div>`; $('#out').innerHTML = '';
    need(true); return;
  }
  need(false);
  st.result = convert({ rows: sheet().rows, headerRow: st.headerRow }, st.map, options());
  saveTemplate(); renderTplNote();
  const s = st.result.stats;
  const ready = s.sourceRows - s.held;
  $('#stats').innerHTML = box('', s.sourceRows, 'st_src') + box('', s.products, 'st_prod') + box('', s.variants, 'st_var') +
    box('ok', ready, 'st_ok') + box(s.held ? 'bad' : '', s.held, 'st_hold') + box(s.flagged ? 'warn' : '', s.flagged, 'st_check') +
    (s.skipped ? box('', s.skipped, 'st_skip') : '') + heldReasons(st.result.held);
  renderOut();
}

function recomputeUpdate() {
  if (!st.store) {
    st.plan = null;
    $('#stats').innerHTML = `<div class="err" style="grid-column:1/-1">${esc(t('u_need_store'))}</div>`;
    $('#out').innerHTML = ''; need(true); return;
  }
  if (st.map.sku === undefined && st.map.barcode === undefined) {
    st.plan = null;
    $('#stats').innerHTML = `<div class="err" style="grid-column:1/-1">${esc(t('u_need_sku'))}</div>`;
    $('#out').innerHTML = ''; need(true); return;
  }
  need(false);
  st.plan = planUpdate({ rows: sheet().rows, headerRow: st.headerRow }, st.map, st.store, options());
  saveTemplate(); renderTplNote();
  const s = st.plan.stats;
  $('#stats').innerHTML = box('', s.supplierRows, 'st_src') + box('ok', s.matched, 'st_matched') +
    box(s.changed ? 'warn' : '', s.changed, 'st_changed') + box('', s.unchanged, 'st_same') +
    box(s.held ? 'bad' : '', s.held, 'st_hold') + heldReasons(st.plan.held);
  renderOut();
}

// the same reasons repeat: show them grouped with counts so the merchant knows what to fix first
function heldReasons(list) {
  if (!list || !list.length) return '';
  const counts = new Map(); // normalised key -> { text: first reason seen, n: count }
  for (const i of list) for (const r of i.holds) {
    const text = String(r).trim();
    const key = text.replace(/[:：].*$/, '').replace(/\d+(\.\d+)?/g, 'N');
    const hit = counts.get(key);
    if (hit) hit.n++; else counts.set(key, { text, n: 1 });
  }
  const top = [...counts.values()].sort((a, b) => b.n - a.n).slice(0, 4);
  return `<div class="reasons"><b>${esc(t('why_held'))}</b> ` +
    top.map((r) => `<span class="tag hold">${esc(r.text)}${r.n > 1 ? ' × ' + r.n : ''}</span>`).join(' ') + '</div>';
}

function renderOut() {
  if (st.mode === 'update') return renderUpdate();
  const r = st.result; if (!r) return;
  let html = '';
  if (st.tab === 'prod') {
    html = `<tr><th>${t('c_title')}</th><th>${t('c_handle')}</th><th>${t('c_vars')}</th><th>${t('c_sku')}</th><th>${t('c_price')}</th><th>${t('c_stock')}</th></tr>` +
      r.products.slice(0, 300).map((p) => `<tr><td>${esc(p.title)}</td><td dir="ltr">${esc(p.handle)}</td><td>${p.variants.length}${p.optionNames.length ? ' (' + esc(p.optionNames.join('/')) + ')' : ''}</td><td dir="ltr">${esc(p.variants.map((v) => v.sku).filter(Boolean).slice(0, 3).join(', '))}</td><td dir="ltr">${esc([...new Set(p.variants.map((v) => v.price?.toFixed(2)))].join(' / '))}</td><td>${esc(p.variants.map((v) => v.stock ?? '-').join(' / '))}</td></tr>`).join('');
    if (!r.products.length) html = `<tr><td>${t('none_rows')}</td></tr>`;
  } else {
    const list = st.tab === 'held' ? r.held : r.flagged;
    const reasons = (i) => (st.tab === 'held' ? i.holds : i.issues).join(' | ');
    html = `<tr><th>${t('c_row')}</th><th>${t('c_title')}</th><th>${t('c_sku')}</th><th>${t('c_reason')}</th></tr>` +
      list.slice(0, 300).map((i) => `<tr><td>${i.srcRow}</td><td>${esc(i.title)}</td><td dir="ltr">${esc(i.sku)}</td><td><span class="tag ${st.tab === 'held' ? 'hold' : 'check'}">${esc(reasons(i))}</span></td></tr>`).join('');
    if (!list.length) html = `<tr><td>${t('none_rows')}</td></tr>`;
  }
  $('#out').innerHTML = html;
}

function renderUpdate() {
  const p = st.plan; if (!p) return;
  const money = (v) => (v === null || v === undefined ? '—' : Number(v).toFixed(2));
  let html = '';
  if (st.tab === 'prod') {
    html = `<tr><th>${t('c_sku')}</th><th>${t('c_title')}</th><th>${t('c_old')}</th><th>${t('c_new')}</th><th>${t('c_pct')}</th><th>${t('c_stock')}</th></tr>` +
      p.changes.slice(0, 300).map((r) => `<tr><td dir="ltr">${esc(r.sku)}</td><td>${esc(r.title)}</td><td dir="ltr">${money(r.oldPrice)}</td><td dir="ltr"><b>${money(r.newPrice)}</b></td><td dir="ltr">${r.changePct === null ? '—' : (r.changePct > 0 ? '+' : '') + r.changePct.toFixed(0) + '%'}</td><td>${esc(r.newStock ?? '—')}</td></tr>`).join('');
    if (!p.changes.length) html = `<tr><td>${t('u_no_changes')}</td></tr>`;
  } else if (st.tab === 'check') {
    html = `<tr><th>${t('c_sku')}</th><th>${t('c_title')}</th><th>${t('c_old')}</th><th>${t('c_new')}</th></tr>` +
      p.same.slice(0, 300).map((r) => `<tr><td dir="ltr">${esc(r.sku)}</td><td>${esc(r.title)}</td><td dir="ltr">${money(r.oldPrice)}</td><td dir="ltr">${money(r.newPrice)}</td></tr>`).join('');
    if (!p.same.length) html = `<tr><td>${t('none_rows')}</td></tr>`;
  } else {
    html = `<tr><th>${t('c_row')}</th><th>${t('c_title')}</th><th>${t('c_sku')}</th><th>${t('c_old')}</th><th>${t('c_new')}</th><th>${t('c_reason')}</th></tr>` +
      p.held.slice(0, 300).map((r) => `<tr><td>${r.srcRow}</td><td>${esc(r.title)}</td><td dir="ltr">${esc(r.sku)}</td><td dir="ltr">${money(r.oldPrice)}</td><td dir="ltr">${money(r.newPrice)}</td><td><span class="tag hold">${esc(r.holds.join(' | '))}</span></td></tr>`).join('');
    if (!p.held.length) html = `<tr><td>${t('none_rows')}</td></tr>`;
  }
  $('#out').innerHTML = html;
}

function download(name, text) {
  const blob = new Blob([text], { type: 'text/csv;charset=utf-8' });
  const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = name; document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(a.href), 2000);
}
const base = () => (st.name || 'supplier').replace(/\.[^.]+$/, '');
$('#dlShop').onclick = () => {
  if (st.mode === 'update') { if (st.plan) download(`${base()}-shopify-update.csv`, toUpdateCSV(st.plan, 'shopify')); return; }
  if (st.result) download(`${base()}-shopify.csv`, toShopifyCSV(st.result));
};
$('#dlWoo').onclick = () => {
  if (st.mode === 'update') { if (st.plan) download(`${base()}-woocommerce-update.csv`, toUpdateCSV(st.plan, 'woo')); return; }
  if (st.result) download(`${base()}-woocommerce.csv`, toWooCSV(st.result));
};
$('#dlRev').onclick = () => {
  if (st.mode === 'update') { if (st.plan) download(`${base()}-price-report.csv`, toUpdateReport(st.plan, lang)); return; }
  if (st.result) download(`${base()}-review.csv`, toReviewCSV(st.result, lang));
};

const drop = $('#drop');
$('#file').onchange = async (e) => { const f = e.target.files[0]; if (f) loadBytes(await f.arrayBuffer(), f.name); };
['dragover', 'dragenter'].forEach((ev) => drop.addEventListener(ev, (e) => { e.preventDefault(); drop.classList.add('over'); }));
['dragleave', 'drop'].forEach((ev) => drop.addEventListener(ev, (e) => { e.preventDefault(); drop.classList.remove('over'); }));
drop.addEventListener('drop', async (e) => { const f = e.dataTransfer.files[0]; if (f) loadBytes(await f.arrayBuffer(), f.name); });
$$('[data-sample]').forEach((b) => b.onclick = async () => {
  const n = b.dataset.sample === 'ar' ? 'sample-arabic.xlsx' : 'sample-english.xlsx';
  const buf = await (await fetch('./' + n)).arrayBuffer(); loadBytes(buf, n);
});
setMode('new');
applyLang();
