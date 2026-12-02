import { FIELDS, readFile, detectHeaderRow, autoMap, convert, toShopifyCSV, toWooCSV, toReviewCSV, DEFAULT_OPTIONS } from './engine.js';
import { T } from './i18n.js';

const $ = (s, r = document) => r.querySelector(s);
const $$ = (s, r = document) => [...r.querySelectorAll(s)];
let lang = localStorage.getItem('dg_lang') || ((navigator.language || '').startsWith('ar') ? 'ar' : 'ar');
let st = { file: null, name: '', sheetName: '', headerRow: 0, map: {}, result: null, tab: 'prod' };
const t = (k) => T[lang][k] ?? k;
const esc = (s) => String(s ?? '').replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));

function applyLang() {
  document.documentElement.lang = lang; document.documentElement.dir = lang === 'ar' ? 'rtl' : 'ltr';
  $$('[data-i]').forEach((el) => { el.textContent = t(el.dataset.i); });
  $('#langBtn').textContent = t('lang');
  $('#helpList').innerHTML = T[lang].help.map((x) => `<li>${esc(x)}</li>`).join('');
  $('#importList').innerHTML = T[lang].imp.map((x) => `<li>${esc(x)}</li>`).join('');
  $('#faqList').innerHTML = T[lang].faq.map(([q, a]) => `<details><summary>${esc(q)}</summary><p>${esc(a)}</p></details>`).join('');
  document.title = lang === 'ar' ? 'DaftarGo — ملف أسعار المورد إلى ملف استيراد شوبيفاي' : 'DaftarGo — Supplier price list to Shopify CSV';
  if (st.file) { renderMap(); renderPreview(); recompute(); }
}
$('#langBtn').onclick = () => { lang = lang === 'ar' ? 'en' : 'ar'; localStorage.setItem('dg_lang', lang); applyLang(); };

function showErr(msg) { const e = $('#err'); e.textContent = msg; e.classList.toggle('hidden', !msg); }

async function loadBytes(bytes, name) {
  showErr('');
  if (bytes.byteLength > 20 * 1024 * 1024) return showErr(t('e_big'));
  try {
    const f = readFile(window.XLSX, new Uint8Array(bytes), name);
    if (!f.sheets.length) return showErr(t('e_none'));
    st.file = f; st.name = name;
    // pick best sheet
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
  restoreTemplate();
  $('#hdrRow').value = st.headerRow + 1;
  renderMap(); renderPreview(); recompute();
}
$('#sheetSel').onchange = (e) => selectSheet(e.target.value);
$('#hdrRow').onchange = (e) => {
  st.headerRow = Math.max(0, Math.min(sheet().rows.length - 2, Number(e.target.value) - 1));
  st.map = autoMap(sheet().rows[st.headerRow] || []);
  renderMap(); renderPreview(); recompute();
};

// Saved supplier layouts: remembered in this browser only, keyed by the header row.
function sig() { return 'dg_tpl:' + (sheet().rows[st.headerRow] || []).map((h) => String(h).trim().toLowerCase()).join('|'); }
function restoreTemplate() {
  try {
    const raw = localStorage.getItem(sig()); if (!raw) return;
    const t0 = JSON.parse(raw); if (t0.map) st.map = t0.map;
    const o = t0.opts || {};
    for (const [id, v] of Object.entries(o)) { const el = document.getElementById(id); if (el) el.value = v; }
  } catch { /* ignore */ }
}
function saveTemplate() {
  try {
    const opts = {}; $$('#s3 select, #s3 input').forEach((el) => { opts[el.id] = el.value; });
    localStorage.setItem(sig(), JSON.stringify({ map: st.map, opts }));
  } catch { /* storage may be blocked */ }
}
function renderMap() {
  const headers = sheet().rows[st.headerRow] || [];
  const opts = (sel) => `<option value="">${esc(t('none'))}</option>` + headers.map((h, i) => `<option value="${i}" ${sel === i ? 'selected' : ''}>${esc(h || '#' + (i + 1))}</option>`).join('');
  $('#mapgrid').innerHTML = FIELDS.map((f) => `<div><label>${esc(t('f_' + f))}${f === 'title' ? ' <span class="req">*</span>' : ''}</label><select data-f="${f}">${opts(st.map[f])}</select></div>`).join('');
  $$('#mapgrid select').forEach((s) => s.onchange = () => {
    if (s.value === '') delete st.map[s.dataset.f]; else st.map[s.dataset.f] = Number(s.value);
    recompute();
  });
}
function renderPreview() {
  const rows = sheet().rows.slice(st.headerRow, st.headerRow + 7);
  $('#prev').innerHTML = rows.map((r, i) => `<tr>${r.map((c) => (i === 0 ? `<th>${esc(c)}</th>` : `<td>${esc(c)}</td>`)).join('')}</tr>`).join('');
}

function options() {
  return {
    ...DEFAULT_OPTIONS,
    status: $('#o_status').value, pricingMode: $('#o_mode').value,
    markupPercent: Number($('#o_markup').value) || 0, markupFixed: Number($('#o_fixed').value) || 0,
    rounding: $('#o_round').value, fxRate: Number($('#o_fx').value) || 1,
    vendorOverride: $('#o_vendor').value.trim(), inStockQty: Math.max(0, Number($('#o_instock').value) || 0),
    weightUnit: $('#o_wunit').value, language: lang,
  };
}
$$('#s3 select, #s3 input').forEach((el) => el.addEventListener('input', () => recompute()));
$$('.tabs button').forEach((b) => b.onclick = () => { st.tab = b.dataset.tab; $$('.tabs button').forEach((x) => x.classList.toggle('on', x === b)); renderOut(); });

function recompute() {
  if (!st.file) return;
  if (st.map.title === undefined || (st.map.price === undefined && st.map.cost === undefined)) {
    st.result = null; $('#stats').innerHTML = `<div class="err" style="grid-column:1/-1">${esc(t('e_need'))}</div>`; $('#out').innerHTML = '';
    $$('.dl button').forEach((b) => b.disabled = true); return;
  }
  $$('.dl button').forEach((b) => b.disabled = false);
  st.result = convert({ rows: sheet().rows, headerRow: st.headerRow }, st.map, options());
  saveTemplate();
  const s = st.result.stats;
  const ready = s.sourceRows - s.held;
  const box = (cls, n, l) => `<div class="stat ${cls}"><b>${n}</b>${esc(t(l))}</div>`;
  $('#stats').innerHTML = box('', s.sourceRows, 'st_src') + box('', s.products, 'st_prod') + box('', s.variants, 'st_var') + box('ok', ready, 'st_ok') + box(s.held ? 'bad' : '', s.held, 'st_hold') + box(s.flagged ? 'warn' : '', s.flagged, 'st_check') + (s.skipped ? box('', s.skipped, 'st_skip') : '');
  renderOut();
}
function renderOut() {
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

function download(name, text) {
  const blob = new Blob([text], { type: 'text/csv;charset=utf-8' });
  const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = name; document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(a.href), 2000);
}
const base = () => (st.name || 'supplier').replace(/\.[^.]+$/, '');
$('#dlShop').onclick = () => st.result && download(`${base()}-shopify.csv`, toShopifyCSV(st.result));
$('#dlWoo').onclick = () => st.result && download(`${base()}-woocommerce.csv`, toWooCSV(st.result));
$('#dlRev').onclick = () => st.result && download(`${base()}-review.csv`, toReviewCSV(st.result, lang));

const drop = $('#drop');
$('#file').onchange = async (e) => { const f = e.target.files[0]; if (f) loadBytes(await f.arrayBuffer(), f.name); };
['dragover', 'dragenter'].forEach((ev) => drop.addEventListener(ev, (e) => { e.preventDefault(); drop.classList.add('over'); }));
['dragleave', 'drop'].forEach((ev) => drop.addEventListener(ev, (e) => { e.preventDefault(); drop.classList.remove('over'); }));
drop.addEventListener('drop', async (e) => { const f = e.dataTransfer.files[0]; if (f) loadBytes(await f.arrayBuffer(), f.name); });
$$('[data-sample]').forEach((b) => b.onclick = async () => {
  const n = b.dataset.sample === 'ar' ? 'sample-arabic.xlsx' : 'sample-english.xlsx';
  const buf = await (await fetch('./' + n)).arrayBuffer(); loadBytes(buf, n);
});
applyLang();
