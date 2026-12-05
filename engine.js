// DaftarGo conversion engine. Pure functions, no DOM, no network.
// Works in the browser and in Node. The XLSX library is injected by the caller.
// Rule: never guess a value. Anything unclear is flagged, and risky rows are held.

export const FIELDS = [
  'title', 'sku', 'price', 'cost', 'stock', 'brand', 'category', 'description',
  'barcode', 'weight', 'image', 'size', 'color', 'group', 'tags',
];

// ---------- text helpers ----------
const AR_DIGITS = '٠١٢٣٤٥٦٧٨٩';
const FA_DIGITS = '۰۱۲۳۴۵۶۷۸۹';

export function westernDigits(s) {
  return String(s).replace(/[٠-٩]/g, (d) => AR_DIGITS.indexOf(d)).replace(/[۰-۹]/g, (d) => FA_DIGITS.indexOf(d));
}

export function normText(s) {
  return westernDigits(String(s ?? ''))
    .toLowerCase()
    .replace(/[\u064B-\u065F\u0670\u0640]/g, '') // tashkeel, tatweel
    .replace(/[أإآ]/g, 'ا')
    .replace(/ى/g, 'ي')
    .replace(/ة/g, 'ه')
    .replace(/[_\-./()\\:]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

const SYN = {
  title: ['name', 'product name', 'product', 'title', 'item name', 'item', 'product title', 'article name', 'item description', 'bezeichnung',
    'الاسم', 'اسم المنتج', 'اسم الصنف', 'المنتج', 'الصنف', 'البيان', 'اسم السلعه', 'السلعه', 'وصف الصنف', 'اسم'],
  sku: ['sku', 'code', 'item code', 'item no', 'item number', 'item #', 'art no', 'article', 'ref', 'reference', 'part number', 'part no', 'product code', 'model', 'model no', 'stock code',
    'كود', 'الكود', 'رقم الصنف', 'كود الصنف', 'كود المنتج', 'رقم المنتج', 'الموديل', 'موديل', 'رمز'],
  price: ['price', 'retail', 'retail price', 'srp', 'msrp', 'rrp', 'selling price', 'sale price', 'suggested retail', 'unit price', 'pvp',
    'السعر', 'سعر', 'سعر البيع', 'سعر المستهلك', 'سعر القطاعي', 'سعر الجمهور', 'سعر القطاعى', 'سعر التجزئه', 'سعر الوحده'],
  cost: ['cost', 'wholesale', 'wholesale price', 'dealer', 'dealer price', 'unit cost', 'net', 'net price', 'trade price', 'ek netto', 'purchase price', 'buy price',
    'سعر الجمله', 'جمله', 'سعر التكلفه', 'التكلفه', 'تكلفه', 'سعر الشراء', 'سعر التاجر', 'سعر الموزع'],
  stock: ['stock', 'qty', 'quantity', 'inventory', 'available', 'on hand', 'availability', 'in stock', 'bestand',
    'الكميه', 'كميه', 'المخزون', 'مخزون', 'الرصيد', 'رصيد', 'متاح', 'المتاح', 'التوافر'],
  brand: ['brand', 'vendor', 'manufacturer', 'make', 'supplier', 'company',
    'الماركه', 'ماركه', 'البراند', 'براند', 'الشركه', 'الشركة المصنعه', 'المصنع', 'المورد'],
  category: ['category', 'type', 'product type', 'group name', 'department', 'collection', 'family', 'class',
    'الفئه', 'فئه', 'القسم', 'قسم', 'التصنيف', 'تصنيف', 'النوع', 'نوع', 'المجموعه'],
  description: ['description', 'desc', 'details', 'long description', 'short description', 'notes', 'الوصف', 'وصف', 'التفاصيل', 'تفاصيل'],
  barcode: ['barcode', 'ean', 'upc', 'gtin', 'ean13', 'isbn', 'الباركود', 'باركود'],
  weight: ['weight', 'weight kg', 'weight g', 'gewicht', 'الوزن', 'وزن'],
  image: ['image', 'image url', 'image link', 'photo', 'picture', 'img', 'image src', 'الصوره', 'صوره', 'رابط الصوره', 'صورة المنتج'],
  size: ['size', 'sizes', 'dimension', 'المقاس', 'مقاس', 'الحجم', 'حجم', 'size name'],
  color: ['color', 'colour', 'colors', 'اللون', 'لون', 'الالوان'],
  group: ['group id', 'parent', 'parent sku', 'style', 'style code', 'family id', 'product group', 'variant group', 'مجموعه المنتج', 'كود الاب', 'كود المجموعه'],
  tags: ['tags', 'tag', 'keywords', 'الوسوم', 'كلمات مفتاحيه'],
};

const SYN_N = {};
for (const f of Object.keys(SYN)) SYN_N[f] = SYN[f].map(normText);

function headerScore(cell, field) {
  const c = normText(cell);
  if (!c) return 0;
  let best = 0;
  for (const s of SYN_N[field]) {
    if (c === s) return 10;
    const re = new RegExp('(^| )' + s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + '( |$)');
    if (re.test(c)) best = Math.max(best, 4 + Math.min(s.length, 6) / 10);
  }
  return best;
}

// ---------- decoding and parsing ----------
export function decodeBytes(bytes) {
  // bytes: Uint8Array. Try UTF-8 strictly, then Windows-1256 (Arabic), then Latin-1.
  let b = bytes;
  if (b[0] === 0xEF && b[1] === 0xBB && b[2] === 0xBF) b = b.subarray(3);
  try {
    return { text: new TextDecoder('utf-8', { fatal: true }).decode(b), encoding: 'utf-8' };
  } catch { /* fall through */ }
  for (const enc of ['windows-1256', 'windows-1252']) {
    try { return { text: new TextDecoder(enc).decode(b), encoding: enc }; } catch { /* next */ }
  }
  return { text: Array.from(b, (x) => String.fromCharCode(x)).join(''), encoding: 'latin1' };
}

export function parseCSV(text) {
  const firstLines = text.split(/\r?\n/).slice(0, 10).join('\n');
  const counts = { ',': 0, ';': 0, '\t': 0, '|': 0 };
  for (const ch of firstLines) if (ch in counts) counts[ch]++;
  const delim = Object.entries(counts).sort((a, b) => b[1] - a[1])[0][0];
  const rows = [];
  let row = [], cell = '', q = false;
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (q) {
      if (ch === '"') { if (text[i + 1] === '"') { cell += '"'; i++; } else q = false; } else cell += ch;
    } else if (ch === '"' && cell === '') q = true;
    else if (ch === delim) { row.push(cell); cell = ''; }
    else if (ch === '\n' || ch === '\r') {
      if (ch === '\r' && text[i + 1] === '\n') i++;
      row.push(cell); cell = ''; rows.push(row); row = [];
    } else cell += ch;
  }
  if (cell !== '' || row.length) { row.push(cell); rows.push(row); }
  return rows.filter((r) => r.some((c) => String(c).trim() !== ''));
}

export function readFile(XLSX, bytes, filename = 'file') {
  // bytes: Uint8Array or Buffer. Returns { sheets:[{name, rows}], encoding }
  const u8 = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
  const isZip = u8[0] === 0x50 && u8[1] === 0x4B;
  const isOle = u8[0] === 0xD0 && u8[1] === 0xCF;
  if (isZip || isOle || /\.xlsx?$/i.test(filename)) {
    const wb = XLSX.read(u8, { type: 'array', cellDates: false });
    const sheets = wb.SheetNames.map((name) => {
      const rows = XLSX.utils.sheet_to_json(wb.Sheets[name], { header: 1, raw: true, defval: '', blankrows: false })
        .map((r) => r.map((c) => (c === null || c === undefined ? '' : typeof c === 'number' ? String(c) : String(c))));
      return { name, rows: rows.filter((r) => r.some((c) => c.trim() !== '')) };
    }).filter((s) => s.rows.length > 0);
    return { sheets, encoding: 'xlsx' };
  }
  const { text, encoding } = decodeBytes(u8);
  return { sheets: [{ name: 'CSV', rows: parseCSV(text) }], encoding };
}

// ---------- header detection and mapping ----------
export function detectHeaderRow(rows) {
  let best = { idx: 0, score: -1 };
  const limit = Math.min(rows.length - 1, 30);
  for (let i = 0; i < limit; i++) {
    const r = rows[i];
    let score = 0;
    const filled = r.filter((c) => String(c).trim() !== '').length;
    for (const c of r) {
      let m = 0;
      for (const f of FIELDS) m = Math.max(m, headerScore(c, f));
      if (m >= 4) score += m >= 10 ? 4 : 2;
    }
    if (filled < 2) continue;
    const textish = r.filter((c) => String(c).trim() !== '' && isNaN(Number(westernDigits(c)))).length;
    score += textish / Math.max(filled, 1);
    if (score > best.score) best = { idx: i, score };
  }
  return best.idx;
}

export function autoMap(headers) {
  const cand = [];
  headers.forEach((h, ci) => {
    for (const f of FIELDS) {
      const s = headerScore(h, f);
      if (s >= 4) cand.push({ ci, f, s });
    }
  });
  cand.sort((a, b) => b.s - a.s);
  const map = {}; const used = new Set();
  for (const c of cand) {
    if (map[c.f] !== undefined || used.has(c.ci)) continue;
    map[c.f] = c.ci; used.add(c.ci);
  }
  return map; // field -> column index
}

// ---------- value parsing ----------
const CURRENCY_RE = /(egp|e\.?\s?g\.?\s?p|l\.?\s?e\.?|جنيه|جنية|ج\.?\s?م|ج\.م|usd|eur|sar|aed|gbp|us\$|\$|€|£|ريال|درهم|ر\.س|د\.إ)/gi;

export function parseNumber(raw) {
  // returns { value:number|null, note?:string, error?:string }
  if (raw === null || raw === undefined) return { value: null };
  let s = westernDigits(String(raw)).trim();
  if (s === '') return { value: null };
  s = s.replace(/٫/g, '.').replace(/٬/g, ',').replace(/،/g, ',');
  s = s.replace(CURRENCY_RE, '').replace(/[\s\u00A0]/g, '');
  let neg = false;
  if (/^\(.*\)$/.test(s)) { neg = true; s = s.slice(1, -1); }
  if (s.startsWith('-')) { neg = true; s = s.slice(1); }
  s = s.replace(/[^0-9.,]/g, '');
  if (!/[0-9]/.test(s)) return { value: null, error: 'not a number' };
  const lastDot = s.lastIndexOf('.'), lastCom = s.lastIndexOf(',');
  let note;
  if (lastDot >= 0 && lastCom >= 0) {
    const dec = lastDot > lastCom ? '.' : ',';
    const thou = dec === '.' ? ',' : '.';
    s = s.split(thou).join('').replace(dec, '.');
  } else if (lastCom >= 0 || lastDot >= 0) {
    const sep = lastCom >= 0 ? ',' : '.';
    const parts = s.split(sep);
    if (parts.length > 2) s = parts.join('');
    else {
      const [a, b] = parts;
      if (b.length === 3 && a.length <= 3 && a.length >= 1 && a !== '0') {
        if (sep === ',') s = a + b; // 1,250 -> 1250
        else { s = a + b; note = `"${raw}" read as ${a + b} (thousands separator). Check if it should be ${a}.${b}`; }
      } else s = a + '.' + b;
    }
  }
  const v = Number(s);
  if (!Number.isFinite(v)) return { value: null, error: 'not a number' };
  return { value: neg ? -v : v, note };
}

const IN_STOCK_WORDS = ['in stock', 'available', 'yes', 'متوفر', 'موجود', 'متاح', 'avaliable', 'auf lager'];
const OUT_STOCK_WORDS = ['out of stock', 'sold out', 'unavailable', 'no', 'غير متوفر', 'غير متاح', 'نفذ', 'نفذت الكميه', 'خلص', 'مش متوفر', 'ausverkauft', '0'];

export function parseStock(raw, inStockQty = 1) {
  const s = String(raw ?? '').trim();
  if (s === '') return { value: null };
  const n = normText(s);
  if (OUT_STOCK_WORDS.includes(n)) return { value: 0 };
  if (IN_STOCK_WORDS.includes(n)) return { value: inStockQty, note: `"${s}" has no number. Used ${inStockQty}.` };
  const plus = /^(\d+)\s*\+$/.exec(n);
  if (plus) return { value: Number(plus[1]), note: `"${s}" used as ${plus[1]}.` };
  const p = parseNumber(s);
  if (p.value === null) return { value: null, error: `stock "${s}" not understood` };
  if (p.value < 0) return { value: null, error: 'negative stock' };
  if (!Number.isInteger(p.value)) return { value: Math.floor(p.value), note: `stock ${p.value} rounded down` };
  return { value: p.value };
}

export function parseWeightGrams(raw, assumeUnit = 'kg') {
  const s0 = westernDigits(String(raw ?? '')).trim().toLowerCase();
  if (!s0) return { value: null };
  let unit = assumeUnit;
  if (/(^|[\d\s])(g|gr|gram|grams|جم|جرام)\b/.test(s0) && !/kg/.test(s0)) unit = 'g';
  else if (/kg|كجم|كيلو/.test(s0)) unit = 'kg';
  else if (/\blb/.test(s0)) unit = 'lb';
  const p = parseNumber(s0.replace(/[a-zA-Zء-ي]+/g, ''));
  if (p.value === null || p.value < 0) return { value: null, error: 'weight not understood' };
  const g = unit === 'g' ? p.value : unit === 'kg' ? p.value * 1000 : p.value * 453.592;
  return { value: Math.round(g), note: unit === assumeUnit && !/[a-zA-Zء-ي]/.test(s0) ? `no unit given, assumed ${assumeUnit}` : undefined };
}

export function slugify(s) {
  return String(s ?? '')
    .normalize('NFKD').replace(/[\u064B-\u065F\u0670\u0640\u0300-\u036f]/g, '')
    .toLowerCase()
    .replace(/[^\p{L}\p{N}]+/gu, '-')
    .replace(/^-+|-+$/g, '')
    .slice(0, 80);
}

function cleanText(s) {
  return String(s ?? '').replace(/[\u200B-\u200F\u202A-\u202E\uFEFF]/g, '').replace(/\s+/g, ' ').trim();
}

// ---------- pricing ----------
export function applyPricing(base, o) {
  let v = base * (o.fxRate || 1);
  v = v * (1 + (o.markupPercent || 0) / 100) + (o.markupFixed || 0);
  switch (o.rounding) {
    case 'x99': v = Math.max(Math.ceil(v) - 0.01, 0.99); break;
    case 'int': v = Math.round(v); break;
    case 'x5': v = Math.round(v / 5) * 5; break;
    case 'x10': v = Math.round(v / 10) * 10; break;
    default: v = Math.round(v * 100) / 100;
  }
  return Math.round(v * 100) / 100;
}

export const DEFAULT_OPTIONS = {
  status: 'draft',           // draft | active
  markupPercent: 0,
  markupFixed: 0,
  rounding: 'none',          // none | int | x99 | x5 | x10
  pricingMode: 'file',       // file: use price column, fill gaps from cost+markup | cost: always cost + markup
  fxRate: 1,                 // multiply every price and cost (supplier currency to store currency)
  vendorOverride: '',
  inStockQty: 1,
  trackInventory: true,
  weightUnit: 'kg',
  language: 'en',            // option and report language: en | ar
};

// ---------- the main conversion ----------
export function convert(table, map, userOpts = {}) {
  // table: { rows, headerRow }. map: field -> column index.
  const o = { ...DEFAULT_OPTIONS, ...userOpts };
  const rows = table.rows;
  const data = rows.slice(table.headerRow + 1);
  const get = (r, f) => (map[f] === undefined || map[f] === null || map[f] === '' ? '' : cleanText(r[map[f]] ?? ''));
  const ar = o.language === 'ar';
  const optName = (k) => (k === 'size' ? (ar ? 'المقاس' : 'Size') : (ar ? 'اللون' : 'Color'));

  const items = []; // one per source row
  const seenSku = new Map();
  data.forEach((r, i) => {
    const srcRow = table.headerRow + 2 + i; // 1-based spreadsheet row number
    if (r.every((c) => String(c).trim() === '')) return;
    const issues = []; const holds = [];
    const it = { srcRow, raw: r };
    it.title = get(r, 'title');
    it.sku = get(r, 'sku');
    it.brand = o.vendorOverride || get(r, 'brand');
    it.category = get(r, 'category');
    it.description = get(r, 'description');
    it.barcode = get(r, 'barcode').replace(/\s/g, '');
    it.image = get(r, 'image');
    it.size = get(r, 'size'); it.color = get(r, 'color');
    it.group = get(r, 'group');
    it.tags = get(r, 'tags');

    // a row with a sku/price but no other data and no title is usually a section row (e.g. brand heading)
    const numericCells = r.filter((c) => String(c).trim() !== '' && parseNumber(c).value !== null).length;
    if (!it.title && numericCells === 0) { it.skip = 'section-or-note'; items.push(it); return; }

    if (!it.title) holds.push(ar ? 'مفيش اسم للمنتج' : 'Missing product name');
    if (it.title.length > 255) holds.push(ar ? 'الاسم أطول من 255 حرف' : 'Title longer than 255 characters');

    // numbers
    const pp = parseNumber(get(r, 'price'));
    const cp = parseNumber(get(r, 'cost'));
    if (pp.error) holds.push((ar ? 'السعر مش مفهوم: ' : 'Price not understood: ') + get(r, 'price'));
    if (cp.error) issues.push((ar ? 'سعر الجملة مش مفهوم: ' : 'Cost not understood: ') + get(r, 'cost'));
    if (pp.note) issues.push(pp.note);
    if (cp.note) issues.push(cp.note);
    let price = pp.value, cost = cp.value;
    if (o.pricingMode === 'cost' && cost !== null) {
      price = applyPricing(cost, o);
    } else if (price !== null) {
      price = applyPricing(price, { ...o, markupPercent: o.pricingMode === 'cost' ? o.markupPercent : 0, markupFixed: o.pricingMode === 'cost' ? o.markupFixed : 0 });
    } else if (cost !== null) {
      price = applyPricing(cost, o);
      issues.push(ar ? 'السعر محسوب من سعر الجملة + الهامش' : 'Price calculated from cost plus markup');
    }
    if (cost !== null) cost = Math.round(cost * (o.fxRate || 1) * 100) / 100;
    if (price === null && !pp.error) holds.push(ar ? 'مفيش سعر' : 'No price');
    if (price !== null && price <= 0) holds.push(ar ? 'السعر صفر أو سالب' : 'Price is zero or negative');
    if (price !== null && cost !== null && cost > 0 && price < cost) issues.push(ar ? 'السعر أقل من سعر الجملة' : 'Price is below cost');
    it.price = price; it.cost = cost;

    const st = parseStock(get(r, 'stock'), o.inStockQty);
    if (st.error) holds.push(st.error);
    if (st.note) issues.push(st.note);
    it.stock = st.value;

    const wt = parseWeightGrams(get(r, 'weight'), o.weightUnit);
    if (wt.error) issues.push(wt.error);
    if (wt.note) issues.push(wt.note);
    it.weightG = wt.value;

    if (it.image && !/^https?:\/\//i.test(it.image)) { issues.push(ar ? 'رابط الصورة مش صالح، اتشال' : 'Image is not a web link, left out'); it.image = ''; }
    if (it.barcode && !/^[0-9A-Za-z\-]{6,20}$/.test(it.barcode)) issues.push(ar ? 'الباركود شكله غريب' : 'Barcode looks odd');

    // duplicate sku
    if (it.sku) {
      const key = it.sku.toLowerCase();
      if (seenSku.has(key)) holds.push((ar ? `الكود متكرر (أول مرة في صف ${seenSku.get(key)})` : `Duplicate SKU (first seen on row ${seenSku.get(key)})`));
      else seenSku.set(key, srcRow);
    }
    it.issues = issues; it.holds = holds;
    items.push(it);
  });

  // group rows into products
  const products = []; const byKey = new Map();
  const usedHandles = new Map();
  const hasOpts = map.size !== undefined || map.color !== undefined;
  for (const it of items) {
    if (it.skip || it.holds.length) continue;
    let key;
    if (it.group) key = 'g:' + normText(it.group);
    else if (hasOpts && (it.size || it.color)) key = 't:' + normText(it.title) + '|' + normText(it.brand);
    else key = 'r:' + it.srcRow;
    let p = byKey.get(key);
    if (!p) {
      p = { key, title: it.title, brand: it.brand, category: it.category, description: it.description, tags: it.tags, image: it.image, variants: [], rows: [] };
      byKey.set(key, p); products.push(p);
    }
    p.variants.push(it); p.rows.push(it.srcRow);
  }

  // options and handles; duplicate option combos inside a product are held
  const finalProducts = [];
  for (const p of products) {
    const useSize = p.variants.some((v) => v.size);
    const useColor = p.variants.some((v) => v.color);
    const combos = new Set(); const okVariants = [];
    for (const v of p.variants) {
      const vals = [];
      if (useSize) vals.push(v.size || '-');
      if (useColor) vals.push(v.color || '-');
      let k = vals.join('/').toLowerCase();
      if (!vals.length) k = '__default';
      if (combos.has(k) && p.variants.length > 1) {
        v.holds.push(ar ? 'نفس المقاس/اللون متكرر في نفس المنتج' : 'Same size/color twice in one product');
        continue;
      }
      combos.add(k);
      v.optionValues = vals;
      okVariants.push(v);
    }
    p.variants = okVariants;
    if (!p.variants.length) continue;
    p.optionNames = [];
    if (useSize) p.optionNames.push(optName('size'));
    if (useColor) p.optionNames.push(optName('color'));
    // a variant product must not mix: if only one variant, treat as default title
    if (p.variants.length === 1 && !p.variants[0].group) { p.optionNames = []; p.variants[0].optionValues = []; }
    let h = slugify(p.title) || (p.variants[0].sku ? 'product-' + slugify(p.variants[0].sku) : 'product-' + p.rows[0]);
    const n = usedHandles.get(h) || 0;
    usedHandles.set(h, n + 1);
    p.handle = n ? `${h}-${n + 1}` : h;
    if (n) p.variants.forEach((v) => v.issues.push(ar ? `الاسم متكرر، الرابط بقى ${p.handle}` : `Same title as another product, handle is ${p.handle}`));
    finalProducts.push(p);
  }

  const heldItems = items.filter((i) => !i.skip && i.holds.length);
  const flagged = items.filter((i) => !i.skip && !i.holds.length && i.issues.length);
  const stats = {
    sourceRows: items.filter((i) => !i.skip).length,
    products: finalProducts.length,
    variants: finalProducts.reduce((a, p) => a + p.variants.length, 0),
    held: heldItems.length,
    flagged: flagged.length,
    skipped: items.filter((i) => i.skip).length,
  };
  return { products: finalProducts, held: heldItems, flagged, items, stats, options: o };
}

// ---------- writers ----------
export function toCSV(rows) {
  const esc = (v) => {
    const s = v === null || v === undefined ? '' : String(v);
    return /[",\n\r]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s;
  };
  return '\uFEFF' + rows.map((r) => r.map(esc).join(',')).join('\r\n') + '\r\n';
}

export const SHOPIFY_HEADERS = [
  'Title', 'URL handle', 'Description', 'Vendor', 'Product category', 'Type', 'Tags', 'Published on online store', 'Status',
  'SKU', 'Barcodes', 'Option1 name', 'Option1 value', 'Option2 name', 'Option2 value',
  'Price', 'Compare-at price', 'Cost per item', 'Charge tax', 'Inventory tracker', 'Inventory quantity',
  'Continue selling when out of stock', 'Weight value (grams)', 'Weight unit for display', 'Requires shipping', 'Fulfillment service',
  'Product image URL', 'Image position', 'Image alt text', 'Variant image URL', 'SEO title', 'SEO description',
];

export function toShopifyCSV(result) {
  const o = result.options;
  const out = [SHOPIFY_HEADERS];
  const active = o.status === 'active';
  for (const p of result.products) {
    p.variants.forEach((v, idx) => {
      const first = idx === 0;
      const opt1 = p.optionNames[0], opt2 = p.optionNames[1];
      out.push([
        first ? p.title : '',
        p.handle,
        first ? p.description : '',
        first ? p.brand : '',
        '',
        first ? p.category : '',
        first ? p.tags : '',
        first ? (active ? 'true' : 'false') : '',
        first ? (active ? 'active' : 'draft') : '',
        v.sku,
        v.barcode,
        opt1 || 'Title',
        opt1 ? v.optionValues[0] : 'Default Title',
        opt2 || '',
        opt2 ? v.optionValues[1] : '',
        v.price === null ? '' : v.price.toFixed(2),
        '',
        v.cost === null ? '' : v.cost.toFixed(2),
        'true',
        o.trackInventory && v.stock !== null ? 'shopify' : '',
        o.trackInventory && v.stock !== null ? v.stock : '',
        'deny',
        v.weightG ?? '',
        'kg',
        'true',
        'manual',
        first ? (p.image || '') : '',
        first && p.image ? 1 : '',
        '',
        '',
        '',
        '',
      ]);
    });
  }
  return toCSV(out);
}

export function toWooCSV(result) {
  const o = result.options;
  const H = ['Type', 'SKU', 'Name', 'Published', 'Regular price', 'In stock?', 'Stock', 'Categories', 'Tags', 'Brands', 'Description', 'Images', 'Weight (kg)', 'Parent',
    'Attribute 1 name', 'Attribute 1 value(s)', 'Attribute 1 visible', 'Attribute 1 global', 'Attribute 2 name', 'Attribute 2 value(s)', 'Attribute 2 visible', 'Attribute 2 global'];
  const out = [H];
  const pub = o.status === 'active' ? 1 : -1; // -1 = draft in WooCommerce import
  for (const p of result.products) {
    const stockOf = (v) => (v.stock === null ? ['', ''] : [v.stock > 0 ? 1 : 0, v.stock]);
    const w = (v) => (v.weightG ? v.weightG / 1000 : '');
    if (!p.optionNames.length) {
      const v = p.variants[0];
      out.push(['simple', v.sku, p.title, pub, v.price ?? '', ...stockOf(v), p.category, p.tags, p.brand, p.description, p.image, w(v), '', '', '', '', '', '', '', '', '']);
    } else {
      const parentSku = 'P-' + (p.handle || p.rows[0]);
      const vals = p.optionNames.map((_, i) => [...new Set(p.variants.map((v) => v.optionValues[i]))].join(', '));
      out.push(['variable', parentSku, p.title, pub, '', '', '', p.category, p.tags, p.brand, p.description, p.image, '',
        '', p.optionNames[0], vals[0], 1, 0, p.optionNames[1] || '', vals[1] || '', p.optionNames[1] ? 1 : '', p.optionNames[1] ? 0 : '']);
      for (const v of p.variants) {
        out.push(['variation', v.sku, `${p.title} - ${v.optionValues.join(' ')}`, pub, v.price ?? '', ...stockOf(v), '', '', '', '', '', w(v), parentSku,
          p.optionNames[0], v.optionValues[0], '', 0, p.optionNames[1] || '', v.optionValues[1] || '', '', 0]);
      }
    }
  }
  return toCSV(out);
}

export function toReviewCSV(result, language = 'en') {
  const ar = language === 'ar';
  const out = [ar ? ['رقم الصف', 'الحالة', 'الاسم', 'الكود', 'السبب'] : ['Source row', 'Status', 'Title', 'SKU', 'Reason']];
  for (const i of result.held) out.push([i.srcRow, ar ? 'متوقف (مش في الملف)' : 'HELD (not in import file)', i.title, i.sku, i.holds.join(' | ')]);
  for (const i of result.flagged) out.push([i.srcRow, ar ? 'راجع' : 'CHECK', i.title, i.sku, i.issues.join(' | ')]);
  out.sort((a, b) => (a[0] === out[0][0] ? -1 : Number(a[0]) - Number(b[0])));
  return toCSV(out);
}

// One call for the whole pipeline (used by the server and CLI)
export function run(XLSX, bytes, filename, opts = {}, overrides = {}) {
  const file = readFile(XLSX, bytes, filename);
  if (!file.sheets.length) throw new Error('No data found in file');
  // choose the sheet with the most rows that looks like a product sheet
  let best = null;
  for (const s of file.sheets) {
    const h = detectHeaderRow(s.rows);
    const m = autoMap(s.rows[h] || []);
    const score = Object.keys(m).length * 100 + s.rows.length;
    if (!best || score > best.score) best = { sheet: s, h, m, score };
  }
  const sheet = overrides.sheet ? file.sheets.find((s) => s.name === overrides.sheet) || best.sheet : best.sheet;
  const headerRow = overrides.headerRow ?? detectHeaderRow(sheet.rows);
  const map = overrides.map || autoMap(sheet.rows[headerRow] || []);
  const result = convert({ rows: sheet.rows, headerRow }, map, opts);
  return { file, sheet: sheet.name, headerRow, headers: sheet.rows[headerRow] || [], map, result };
}

// ---------- Update mode: match a supplier price list to products already in the store ----------
// Same rule as the new-products path: never guess. A SKU we cannot match, a price we cannot read,
// or a jump bigger than the user allows is held with its reason and kept out of the file.

const STORE_SYN = {
  sku: ['variant sku', 'sku', 'product code', 'code', 'item code', 'رمز المنتج', 'كود المنتج', 'كود', 'الكود', 'رمز'],
  handle: ['handle', 'url handle', 'slug', 'الرابط', 'رابط المنتج'],
  title: ['title', 'product name', 'name', 'اسم المنتج', 'الاسم', 'الصنف'],
  price: ['variant price', 'regular price', 'price', 'سعر البيع', 'السعر', 'السعر العادي'],
  stock: ['variant inventory qty', 'inventory qty', 'inventory quantity', 'stock', 'qty', 'quantity', 'الكمية', 'المخزون'],
  barcode: ['variant barcode', 'barcode', 'الباركود'],
};

const skuKey = (s) => String(s ?? '').trim().toUpperCase().replace(/\s+/g, '');

export function detectStoreColumns(headers) {
  const norm = headers.map((h) => normText(h));
  const out = {};
  for (const [field, list] of Object.entries(STORE_SYN)) {
    let hit = norm.findIndex((h) => list.includes(h));
    if (hit < 0) hit = norm.findIndex((h) => list.some((w) => h === w || h.startsWith(w + ' ') || h.endsWith(' ' + w)));
    if (hit < 0) hit = norm.findIndex((h) => list.some((w) => h.includes(w)));
    if (hit >= 0) out[field] = hit;
  }
  return out;
}

// Build a lookup of the products already in the store, keyed by SKU and by barcode.
export function storeIndex(table, cols) {
  const bySku = new Map();
  const byBarcode = new Map();
  const data = table.rows.slice(table.headerRow + 1);
  let usable = 0;
  data.forEach((r, i) => {
    if (!r || r.every((c) => String(c ?? '').trim() === '')) return;
    const pick = (f) => (cols[f] === undefined ? '' : cleanText(r[cols[f]] ?? ''));
    const sku = pick('sku');
    const barcode = pick('barcode').replace(/\s/g, '');
    const p = parseNumber(pick('price'));
    const st = parseStock(pick('stock'), 0);
    const rec = {
      sku,
      handle: pick('handle'),
      title: pick('title'),
      price: p.value,
      stock: st.value,
      barcode,
      srcRow: table.headerRow + 2 + i,
    };
    if (!sku && !barcode) return;
    usable++;
    if (sku && !bySku.has(skuKey(sku))) bySku.set(skuKey(sku), rec);
    if (barcode && !byBarcode.has(barcode)) byBarcode.set(barcode, rec);
  });
  return { bySku, byBarcode, usable, headerRow: table.headerRow, cols };
}

export function planUpdate(supplierTable, map, store, userOpts = {}) {
  const o = { ...DEFAULT_OPTIONS, ...userOpts };
  const ar = o.language === 'ar';
  const maxChange = Number.isFinite(Number(o.maxChangePercent)) ? Number(o.maxChangePercent) : 50;
  const get = (r, f) => (map[f] === undefined || map[f] === null || map[f] === '' ? '' : cleanText(r[map[f]] ?? ''));
  const data = supplierTable.rows.slice(supplierTable.headerRow + 1);
  const changes = [];
  const held = [];
  const same = [];
  const seen = new Set();
  let matched = 0;

  data.forEach((r, i) => {
    const srcRow = supplierTable.headerRow + 2 + i;
    if (!r || r.every((c) => String(c ?? '').trim() === '')) return;
    const title = get(r, 'title');
    const sku = get(r, 'sku');
    const barcode = get(r, 'barcode').replace(/\s/g, '');
    const rec = (sku && store.bySku.get(skuKey(sku))) || (barcode && store.byBarcode.get(barcode));
    const holds = [];
    if (!sku && !barcode) holds.push(ar ? 'مفيش كود في صف المورد' : 'No SKU in the supplier row');
    else if (!rec) holds.push(ar ? 'الكود ' + (sku || barcode) + ' مش موجود في ملف متجرك' : 'SKU ' + (sku || barcode) + ' is not in your store file');
    if (rec && sku && seen.has(skuKey(sku))) holds.push(ar ? 'نفس الكود متكرر في ملف المورد' : 'Same SKU twice in the supplier file');
    if (sku) seen.add(skuKey(sku));

    const p = parseNumber(get(r, 'price'));
    const c = parseNumber(get(r, 'cost'));
    let newPrice = null;
    const notes = [];
    if (o.pricingMode === 'cost') {
      if (c.value !== null && c.value > 0) newPrice = applyPricing(c.value, o);
      else holds.push(ar ? 'وضع سعر الجملة والصف مفيهوش سعر جملة' : 'Cost mode, but this row has no cost');
    } else if (p.value !== null && p.value > 0) {
      newPrice = applyPricing(p.value, o);
    } else if (c.value !== null && c.value > 0) {
      newPrice = applyPricing(c.value, o);
      notes.push(ar ? 'السعر محسوب من سعر الجملة + الهامش' : 'Price calculated from cost plus markup');
    }
    if (p.error) holds.push((ar ? 'السعر مش مفهوم: ' : 'Price not understood: ') + get(r, 'price'));
    if (newPrice === null && !holds.length) holds.push(ar ? 'مفيش سعر مفهوم في الصف' : 'No readable price in the row');
    if (newPrice !== null && newPrice <= 0) holds.push(ar ? 'السعر الناتج صفر أو سالب' : 'Resulting price is zero or negative');

    const stockRaw = get(r, 'stock');
    const stock = stockRaw === '' ? null : parseStock(stockRaw, o.inStockQty);

    if (holds.length) { held.push({ srcRow, sku, title, holds, oldPrice: rec ? rec.price : null, newPrice }); return; }
    matched++;

    const oldPrice = rec.price;
    const changePct = oldPrice && oldPrice > 0 ? ((newPrice - oldPrice) / oldPrice) * 100 : null;
    if (changePct !== null && Math.abs(changePct) > maxChange) {
      held.push({
        srcRow, sku, title, oldPrice, newPrice,
        holds: [(ar ? 'التغيير ' : 'Change of ') + Math.abs(changePct).toFixed(0) + (ar ? '% أكبر من الحد اللي حددته ' + maxChange + '%' : '% is over your limit of ' + maxChange + '%')],
      });
      return;
    }
    const priceChanged = newPrice !== null && (oldPrice === null || Math.abs(newPrice - oldPrice) >= 0.005);
    const stockChanged = o.updateStock && stock && stock.value !== null && stock.value !== rec.stock;
    const row = {
      srcRow, sku: sku || rec.sku, title: title || rec.title, handle: rec.handle,
      oldPrice, newPrice: priceChanged ? newPrice : oldPrice,
      oldStock: rec.stock, newStock: stockChanged ? stock.value : rec.stock,
      changePct, priceChanged, stockChanged, notes,
    };
    if (priceChanged || stockChanged) changes.push(row); else same.push(row);
  });

  const stats = {
    supplierRows: data.filter((r) => r && !r.every((c) => String(c ?? '').trim() === '')).length,
    matched, changed: changes.length, unchanged: same.length, held: held.length,
  };
  return { changes, held, same, stats, options: o };
}

const UPDATE_HEAD = (o, woo) => (woo
  ? ['SKU', 'Regular price', ...(o.updateStock ? ['Stock'] : [])]
  : ['Handle', 'Title', 'Variant SKU', 'Variant Price', ...(o.updateStock ? ['Variant Inventory Qty'] : [])]);

export function toUpdateCSV(plan, platform = 'shopify') {
  const o = plan.options;
  const woo = platform === 'woo';
  const out = [UPDATE_HEAD(o, woo)];
  for (const r of plan.changes) {
    const price = r.newPrice === null ? '' : Number(r.newPrice).toFixed(2);
    const stock = o.updateStock ? [r.newStock ?? ''] : [];
    out.push(woo ? [r.sku, price, ...stock] : [r.handle || slugify(r.title || r.sku), r.title, r.sku, price, ...stock]);
  }
  return toCSV(out);
}

export function toUpdateReport(plan, language = 'en') {
  const ar = language === 'ar';
  const out = [ar
    ? ['صف المورد', 'الحالة', 'الكود', 'الاسم', 'السعر القديم', 'السعر الجديد', 'الفرق %', 'السبب']
    : ['Supplier row', 'Status', 'SKU', 'Title', 'Old price', 'New price', 'Change %', 'Reason']];
  const fmt = (v) => (v === null || v === undefined ? '' : Number(v).toFixed(2));
  for (const r of plan.changes) {
    out.push([r.srcRow, ar ? 'هيتحدّث' : 'WILL UPDATE', r.sku, r.title, fmt(r.oldPrice), fmt(r.newPrice),
      r.changePct === null ? '' : r.changePct.toFixed(1), r.notes.join(' | ')]);
  }
  for (const r of plan.same) {
    out.push([r.srcRow, ar ? 'مفيش تغيير' : 'NO CHANGE', r.sku, r.title, fmt(r.oldPrice), fmt(r.newPrice), '', '']);
  }
  for (const r of plan.held) {
    out.push([r.srcRow, ar ? 'متوقف (مش في الملف)' : 'HELD (not in file)', r.sku, r.title, fmt(r.oldPrice), fmt(r.newPrice), '', r.holds.join(' | ')]);
  }
  return toCSV(out);
}

// ---------- PDF input ----------
// pdf.js gives text runs with x/y/width, not a table. We rebuild the grid from the header
// row's column spans. If the header cannot be found the caller asks the user to pick it;
// nothing is invented, and a PDF with no text layer is reported as such.
function pdfJoin(items) {
  const sorted = [...items].sort((a, b) => a.x - b.x);
  let out = '';
  let end = null;
  for (const it of sorted) {
    if (end !== null && it.x - end > 1.5) out += ' ';
    out += it.s;
    end = it.x + it.w;
  }
  return cleanText(out);
}

function pdfCells(items) {
  const sorted = [...items].sort((a, b) => a.x - b.x);
  const cells = [];
  for (const it of sorted) {
    const cur = cells[cells.length - 1];
    if (cur && it.x - cur.end <= 3.5) { cur.items.push(it); cur.end = Math.max(cur.end, it.x + it.w); }
    else cells.push({ items: [it], start: it.x, end: it.x + it.w });
  }
  return cells.map((c) => ({ start: c.start, end: c.end, text: pdfJoin(c.items) }));
}

export function pdfRowsFromItems(items) {
  const clean = (items || [])
    .filter((i) => i && String(i.s ?? i.str ?? '').trim() !== '')
    .map((i) => ({ s: String(i.s ?? i.str), x: Number(i.x ?? 0), y: Number(i.y ?? 0), w: Number(i.w ?? i.width ?? 0) }));
  if (!clean.length) return { error: 'no_text', rows: [] };

  const lines = [];
  for (const it of [...clean].sort((a, b) => b.y - a.y || a.x - b.x)) {
    const line = lines[lines.length - 1];
    if (line && Math.abs(line.y - it.y) <= 2.5) line.items.push(it);
    else lines.push({ y: it.y, items: [it] });
  }

  // the header line is the first line whose words map to at least two known fields
  let head = -1;
  let bestScore = 0;
  lines.forEach((line, i) => {
    const texts = pdfCells(line.items).map((c) => c.text);
    const score = Object.keys(autoMap(texts)).length;
    if (score >= 2 && score > bestScore) { bestScore = score; head = i; }
  });
  if (head < 0) return { error: 'no_header', rows: [] };

  const anchors = pdfCells(lines[head].items);
  const headTexts = anchors.map((a) => a.text);
  const rows = [headTexts];
  const columnOf = (it) => {
    const center = it.x + it.w / 2;
    let inside = -1;
    anchors.forEach((a, i) => { if (center >= a.start - 2 && center <= a.end + 2) inside = i; });
    if (inside >= 0) return inside;
    let best = 0;
    let bestDist = Infinity;
    anchors.forEach((a, i) => {
      const d = center < a.start ? a.start - center : center > a.end ? center - a.end : 0;
      if (d < bestDist) { bestDist = d; best = i; }
    });
    return best;
  };

  for (let i = head + 1; i < lines.length; i++) {
    const line = lines[i];
    const buckets = anchors.map(() => []);
    for (const it of line.items) buckets[columnOf(it)].push(it);
    const cells = buckets.map((b) => (b.length ? pdfJoin(b) : ''));
    // a repeated header (later pages) is not a data row
    const sameAsHead = cells.filter((c, k) => c && c === headTexts[k]).length >= Math.max(2, Math.ceil(headTexts.length * 0.6));
    if (sameAsHead) continue;
    if (cells.every((c) => !c)) continue;
    rows.push(cells);
  }
  return { rows, headerRow: 0, pdf: true, columns: headTexts.length };
}
