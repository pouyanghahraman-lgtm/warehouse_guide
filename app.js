/* =====================================================================
   انبار هوشمند — برداشت سفارش با نمایش موقعیت روی نقشه
   - دو فایل Excel نقشه:
       1) فایل بارکدها (warehouse_products-Barcode.xlsx) → بارکدها و هندسه خانه‌ها
       2) فایل لیوت (warehouse_layout_55x16.xlsx) → کد انبار که روی کارتن نوشته شده (مثل 720 P)
   - بارکد ۴ رقمی = پیشوند 626057300 + ۴ رقم؛ کدهای کامل همان‌طور استفاده می‌شوند
   - اقلام سفارش به ترتیب مسیر حرکت در انبار مرتب می‌شوند
   ===================================================================== */
(() => {
  'use strict';

  /* ---------- تنظیمات ---------- */
  const BARCODE_PREFIX = '626057300';
  const DEFAULT_MAP_URL = 'data/warehouse_products-Barcode.xlsx';
  const DEFAULT_MAP_NAME = 'warehouse_products-Barcode.xlsx';
  const DEFAULT_LAYOUT_URL = 'data/warehouse_layout_55x16.xlsx';
  const DEFAULT_LAYOUT_NAME = 'warehouse_layout_55x16.xlsx';
  const KEY_LAYOUT = 'wh.layout.v5';
  const KEY_ORDERS = 'wh.orders.v1';
  const KEY_THEME = 'wh.theme';
  const KEY_ME = 'wh.me.v1';
  const KEY_LAYOUTS = 'wh.layouts.v1';
  const WH2_URL = 'data/warehouse2_map_barcode.xlsx';
  const WH2_NAME = 'warehouse2_map_barcode.xlsx';
  const WH_IDS = ['1', '2'];
  const WH_NAMES = { 1: 'انبار ۱', 2: 'انبار ۲' };
  // انبار ۱: جای ستون‌ها (متر از پایین). با تغییر این اعداد بخش‌بندی نقشه عوض می‌شود
  const WH1_PILLARS = [6.5, 12, 20, 27.5, 37, 42, 45, 54];
  const WH1_COLORS = ['#9DC3E6', '#FFD966', '#A9D08E', '#B4A7D6', '#F4B183', '#8FD3CC', '#D2B48C', '#C9D96F', '#8EA9DB'];
  const ZOOMS = [1, 2, 4, 6];
  const ZOOM_LABEL = ['۱×', '۲×', '۴×', '۶×'];
  const DEFAULT_ZOOM = 1;
  const TEXT_ZOOM = 2;    // از این زوم به بعد کد روی همه قفسه‌ها دیده می‌شود
  const ROUTE_BAND_M = 2; // طول هر باند مسیر (متر)
  const MAP_PAD = 24;     // حاشیه نقشه (واحد SVG)
  const DOOR_SPACE = 74;  // فضای زیر نقشه برای ورودی

  /* ---------- عناصر صفحه ---------- */
  const app = document.getElementById('app');
  const fileInput = document.getElementById('fileInput');
  const subtitle = document.getElementById('subtitle');
  const btnHome = document.getElementById('btnHome');
  const btnTheme = document.getElementById('btnTheme');
  const toastEl = document.getElementById('toast');

  /* ---------- ذخیره‌سازی (فقط روی همین مرورگر) ---------- */
  const store = {
    read(key, fallback) {
      try { const raw = localStorage.getItem(key); return raw ? JSON.parse(raw) : fallback; }
      catch (e) { return fallback; }
    },
    write(key, value) {
      try { localStorage.setItem(key, JSON.stringify(value)); return true; }
      catch (e) { return false; }
    }
  };

  /* ---------- وضعیت برنامه ---------- */
  const state = {
    // نقشه هر انبار جدا نگه داشته می‌شود؛ layout یعنی نقشه‌ی انباری که الان نمایش داده می‌شود
    layouts: store.read(KEY_LAYOUTS, null) || (store.read(KEY_LAYOUT, null) ? { 1: store.read(KEY_LAYOUT, null) } : {}),
    wh: '1',
    get layout() { return this.layouts[this.wh] || null; },
    orders: store.read(KEY_ORDERS, []),
    view: { name: 'home' },
    importTarget: null,
    zoom: DEFAULT_ZOOM,
    mapError: '',
    lastPinKey: '',
    me: {},                         // موقعیت کاربر در هر انبار جدا: { 1: 'ردیف-ستون', 2: 'ردیف-ستون' }
    keepScroll: null,
    full: false,       // نقشه‌ی تمام‌صفحه
    fullScale: 2.5     // بزرگ‌نمایی در حالت تمام‌صفحه
  };
  // «2:10-1» → انبار ۲؛ کلید بدون شماره (نسخه‌ی قدیمی) مال انبار ۱ است
  const parseMe = (text) => {
    const [w, key] = text.includes(':') ? text.split(':') : ['1', text];
    return { [w]: key };
  };
  const savedMe = store.read(KEY_ME, null);
  if (savedMe) state.me = typeof savedMe === 'string' ? parseMe(savedMe) : savedMe;
  // لینک QR به شکل ?at=انبار:ردیف-ستون باز شود: موقعیت را ثبت کن و آدرس را تمیز کن
  try {
    const at = new URLSearchParams(location.search).get('at');
    if (at) {
      const place = parseMe(at.trim());
      Object.assign(state.me, place);
      state.wh = Object.keys(place)[0];
      store.write(KEY_ME, state.me);
      history.replaceState(null, '', location.pathname);
    }
  } catch (e) { /* بدون دسترسی به آدرس، نادیده بگیر */ }

  /* ---------- ابزارها ---------- */
  const DIGITS = {};
  '۰۱۲۳۴۵۶۷۸۹'.split('').forEach((d, i) => { DIGITS[d] = String(i); });
  '٠١٢٣٤٥٦٧٨٩'.split('').forEach((d, i) => { DIGITS[d] = String(i); });
  const toEn = (s) => String(s ?? '').replace(/[۰-۹٠-٩]/g, (d) => DIGITS[d]);
  const normFa = (s) => toEn(s).replace(/ي/g, 'ی').replace(/ك/g, 'ک').replace(/‌/g, ' ').replace(/\s+/g, ' ').trim();
  const esc = (s) => String(s ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const fa = (n) => Number(n).toLocaleString('fa-IR');
  const fmtM = (n) => Number(n).toLocaleString('fa-IR', { maximumFractionDigits: 1 });
  const uid = () => Math.random().toString(36).slice(2, 8) + Date.now().toString(36).slice(-4);
  const dateFa = (ts) => new Date(ts).toLocaleDateString('fa-IR', { year: 'numeric', month: 'short', day: 'numeric' });

  /** بارکد را به شکل کامل برمی‌گرداند: ۴ رقم یا کمتر → پیشوند + ۴ رقم */
  function normBarcode(v) {
    if (v === null || v === undefined || v === '') return '';
    let s = typeof v === 'number' ? String(Math.round(v)) : String(v);
    s = toEn(s).replace(/\D/g, '');
    if (!s) return '';
    return s.length <= 4 ? BARCODE_PREFIX + s.padStart(4, '0') : s;
  }

  function toast(msg, kind) {
    toastEl.textContent = msg;
    toastEl.className = 'toast' + (kind === 'error' ? ' error' : '');
    toastEl.hidden = false;
    clearTimeout(toast._t);
    toast._t = setTimeout(() => { toastEl.hidden = true; }, 3200);
  }

  /* ---------- تم روشن / تیره ---------- */
  function currentTheme() {
    const saved = document.documentElement.dataset.theme;
    if (saved === 'dark' || saved === 'light') return saved;
    return window.matchMedia && window.matchMedia('(prefers-color-scheme: dark)').matches ? 'dark' : 'light';
  }
  function toggleTheme() {
    const next = currentTheme() === 'dark' ? 'light' : 'dark';
    document.documentElement.dataset.theme = next;
    store.write(KEY_THEME, next);
    render();
  }

  /* ---------- خواندن نقشه از Excel ---------- */
  function fillOf(cell) {
    const s = cell && cell.s;
    if (!s || !s.fgColor || !s.fgColor.rgb) return null;
    if (s.patternType && s.patternType !== 'solid') return null;
    let rgb = String(s.fgColor.rgb);
    if (rgb.length === 8) rgb = rgb.slice(2);
    if (rgb.length !== 6 || rgb.toUpperCase() === 'FFFFFF') return null;
    return '#' + rgb;
  }

  const sheetOf = (wb) => wb.Sheets[wb.SheetNames.find((n) => /نقشه/.test(normFa(n))) || wb.SheetNames[0]];

  /**
   * wb  : فایل بارکدها (هندسه خانه‌ها، بارکدها، فاصله‌ها)
   * wbL : فایل لیوت (کد انبار روی کارتن) — اختیاری؛ به همان خانه‌ها وصل می‌شود
   */
  function parseLayout(wb, sourceName, wbL, layoutName) {
    const ws = sheetOf(wb);
    if (!ws || !ws['!ref']) throw new Error('شیت نقشه خالی است.');
    const wsL = wbL ? sheetOf(wbL) : null;
    const range = XLSX.utils.decode_range(ws['!ref']);
    const cellObj = (r, c) => ws[XLSX.utils.encode_cell({ r, c })];
    const val = (r, c) => { const cell = cellObj(r, c); return cell ? cell.v : null; };
    const num = (v) => { const n = parseFloat(toEn(v)); return Number.isFinite(n) ? n : null; };
    const labelAt = (r, c) => {
      const cl = wsL && wsL[XLSX.utils.encode_cell({ r, c })];
      return cl && cl.v !== null && cl.v !== undefined ? String(cl.v).replace(/\s*[\r\n]+\s*/g, ' ').trim() : '';
    };

    // ستون «فاصله از پایین»
    let yCol = -1;
    for (let r = 0; r <= Math.min(range.e.r, 10) && yCol < 0; r++) {
      for (let c = range.s.c; c <= range.e.c; c++) {
        if (/فاصله از پایین/.test(normFa(val(r, c)))) { yCol = c; break; }
      }
    }
    if (yCol < 0) yCol = 34; // AI

    // ردیف عرض‌ها (فاصله از چپ)
    let hdr = -1;
    for (let r = 0; r <= 10 && hdr < 0; r++) {
      let n = 0;
      for (let c = 1; c < yCol; c++) if (num(val(r, c)) !== null) n++;
      if (n >= 5) hdr = r;
    }
    if (hdr < 0) throw new Error('ردیف فاصله از چپ (۰٫۵ تا ۱۶ متر) پیدا نشد.');

    const xOf = {};
    for (let c = 1; c < yCol; c++) { const n = num(val(hdr, c)); if (n !== null) xOf[c] = n; }
    const knownCols = Object.keys(xOf).map(Number).sort((a, b) => a - b);
    for (let c = 1; c < yCol; c++) {
      if (xOf[c] !== undefined) continue;
      const left = [...knownCols].reverse().find((k) => k < c);
      const right = knownCols.find((k) => k > c);
      if (left !== undefined && right !== undefined) xOf[c] = (xOf[left] + xOf[right]) / 2;
    }

    const yKnown = {};
    for (let r = hdr + 1; r <= range.e.r; r++) { const n = num(val(r, yCol)); if (n !== null) yKnown[r] = n; }
    const knownRows = Object.keys(yKnown).map(Number).sort((a, b) => a - b);
    const rowM = (r) => {
      if (yKnown[r] !== undefined) return yKnown[r];
      const up = [...knownRows].reverse().find((k) => k < r);
      const down = knownRows.find((k) => k > r);
      if (up === undefined || down === undefined) return null;
      return yKnown[up] + ((yKnown[down] - yKnown[up]) * (r - up)) / (down - up);
    };

    /* ---- هندسه واقعی اکسل (پیکسل) ---- */
    const R0 = hdr, R1 = range.e.r, C0 = 0, C1 = range.e.c;
    const cols = ws['!cols'] || [];
    const rows = ws['!rows'] || [];
    const colPx = (c) => (cols[c] && cols[c].wpx) || (cols[c] && cols[c].width ? Math.round(cols[c].width * 7 + 5) : 64);
    const rowPx = (r) => (rows[r] && rows[r].hpx) || (rows[r] && rows[r].hpt ? rows[r].hpt * 4 / 3 : 20);
    const colX = [0];
    for (let c = C0; c <= C1; c++) colX.push(colX[colX.length - 1] + colPx(c));
    const rowY = [0];
    for (let r = R0; r <= R1; r++) rowY.push(rowY[rowY.length - 1] + rowPx(r));
    const X = (c) => colX[Math.min(Math.max(c - C0, 0), colX.length - 1)];
    const Y = (r) => rowY[Math.min(Math.max(r - R0, 0), rowY.length - 1)];

    const mergeTL = {};
    const covered = new Set();
    for (const m of ws['!merges'] || []) {
      for (let rr = m.s.r; rr <= m.e.r; rr++) {
        for (let cc = m.s.c; cc <= m.e.c; cc++) {
          if (rr === m.s.r && cc === m.s.c) continue;
          covered.add(rr + ':' + cc);
        }
      }
      mergeTL[m.s.r + ':' + m.s.c] = { rs: m.e.r - m.s.r + 1, cs: m.e.c - m.s.c + 1 };
    }

    const cells = [];
    const index = {};
    let maxX = 0;
    let maxY = 0;
    let labelCount = 0;
    let office = null;

    for (let r = R0; r <= R1; r++) {
      for (let c = C0; c <= C1; c++) {
        const key = r + ':' + c;
        if (covered.has(key)) continue;
        const cobj = cellObj(r, c);
        const v = cobj ? cobj.v : null;
        const text = v === null || v === undefined ? '' : (typeof v === 'number' ? String(Math.round(v)) : String(v));
        const fill = fillOf(cobj);
        const label = labelAt(r, c);
        if (!text.trim() && !fill && !label) continue;

        const span = mergeTL[key] || { rs: 1, cs: 1 };
        const x0 = X(c);
        const y0 = Y(r);
        const w = X(c + span.cs) - x0;
        const h = Y(r + span.rs) - y0;

        // مختصات متری و بارکدها فقط برای خانه‌های داخل بخش بارکد
        let mx = null;
        let my = null;
        const codes = [];
        const labels = [];
        if (r > hdr && c >= 1 && c < yCol && xOf[c] !== undefined) {
          const yy = rowM(r);
          if (yy !== null) { mx = xOf[c]; my = yy; }
        }
        if (mx !== null && text.trim()) {
          for (const raw of text.split(/[\r\n]+/)) {
            const t = toEn(raw).replace(/\s+/g, '');
            if (!t) continue;
            if (/^\d+$/.test(t)) codes.push(t.length <= 4 ? BARCODE_PREFIX + t.padStart(4, '0') : t);
            else labels.push(raw.trim());
          }
        }
        const uniq = [...new Set(codes)];
        const isBlue = !!(cobj && cobj.s && cobj.s.fgColor && cobj.s.fgColor.theme === 3);
        // ستون فاصله‌ها و ردیف عنوان، بلوک نیستند
        const isRuler = c === yCol || r === hdr;
        const kind = isRuler ? '' : uniq.length ? (isBlue ? 'pallet' : 'rack') : ((label || text.trim() || fill) ? 'zone' : '');
        const idx = cells.length;
        cells.push({
          r, c, x: mx, y: my,
          x0, y0, w, h,
          cx: x0 + w / 2, cy: y0 + h / 2,
          fill, kind,
          text: text.trim(),
          label: label || (uniq.length ? '' : text.trim()),
          codes: uniq, labels
        });
        if (/اداری/.test(normFa(label + ' ' + labels.join(' ')))) office = idx;
        for (const k of uniq) (index[k] ||= []).push(idx);
        labelCount += label ? 1 : 0;
        if (mx !== null) { maxX = Math.max(maxX, mx); maxY = Math.max(maxY, my); }
      }
    }
    if (!Object.keys(index).length) throw new Error('هیچ بارکدی روی نقشه پیدا نشد.');

    // بخش‌ها بین ستون‌ها، از ورودی (پایین) به بالا
    const yAt = (m) => { // پیکسلِ بالای ردیفی که روی «m متر» است
      for (let r = hdr + 1; r <= R1; r++) {
        const v = rowM(r);
        if (v !== null && v <= m) return Y(r);
      }
      return Y(knownRows[knownRows.length - 1] + 1);
    };
    const top = yKnown[knownRows[0]];
    const bounds = [0, ...WH1_PILLARS.filter((p) => p < top), top];
    const sections = bounds.slice(0, -1).map((from, i) => {
      const to = bounds[i + 1];
      const y0 = yAt(to);
      return {
        color: WH1_COLORS[i % WH1_COLORS.length],
        name: `بخش ${fa(i + 1)} (${fmtM(from)} تا ${fmtM(to)} متر)`,
        y0,
        h: yAt(from) - y0
      };
    });
    for (const cell of cells) {
      const sec = cell.x !== null && sections.find((z) => cell.cy >= z.y0 && cell.cy < z.y0 + z.h);
      if (!sec) continue;
      cell.color = sec.color;
      cell.section = sec.name;
    }

    // شبکه‌ی اکسل برای ویرایش انبار: لبه‌ی خانه‌ها و متر هر ستون و ردیف (null = بیرون از فضای چیدن)
    const grid = {
      r0: R0, c0: C0, xs: colX, ys: rowY,
      xm: colX.slice(1).map((_, k) => (k >= 1 && k < yCol && xOf[k] !== undefined ? xOf[k] : null)),
      ym: rowY.slice(1).map((_, k) => (k >= 1 ? rowM(R0 + k) : null))
    };

    return {
      grid,
      sections,
      source: sourceName,
      layoutSource: layoutName || null,
      savedAt: Date.now(),
      width: maxX + 0.5,
      length: maxY + 1.5,
      geo: { W: colX[colX.length - 1], H: rowY[rowY.length - 1] },
      cells,
      index,
      office,
      stats: {
        barcodes: Object.keys(index).length,
        locations: cells.filter((c) => c.codes.length).length,
        codes: labelCount
      }
    };
  }

  /* ---------- نقشه انبار ۲ ---------- */
  // شیت Map: ستون A فاصله از ورودی، ستون‌های B تا Q عرض انبار، هر پالت یک محدوده‌ی ادغام‌شده با بارکد داخلش
  // شیت «همه کالاها»: برای هر محدوده، «نوشته شما» (کد کارتن) و نام کالا
  const isWh2Book = (wb) => {
    const ws = wb.Sheets.Map;
    return !!(ws && ws.A1 && /از ورودی/.test(normFa(ws.A1.v)));
  };

  function parseWarehouse2(wb, sourceName) {
    const ws = wb.Sheets.Map;
    const CW = 48;   // عرض هر ستون روی نقشه
    const CH = 26;   // ارتفاع هر ردیف روی نقشه
    const LAST_COL = 16; // ستون Q
    const cellText = (cell) => {
      if (!cell || cell.v === null || cell.v === undefined) return '';
      return (typeof cell.v === 'number' ? String(Math.round(cell.v)) : String(cell.v)).trim();
    };

    const info = {};
    const listName = wb.SheetNames.find((n) => normFa(n) === 'همه کالاها');
    if (listName) {
      XLSX.utils.sheet_to_json(wb.Sheets[listName], { header: 1, defval: '' }).slice(1).forEach((row) => {
        const key = String(row[0]).trim().split(':')[0]; // خانه‌ی بالا-چپ محدوده
        const clean = (v) => { const t = String(v ?? '').trim(); return t === '-' ? '' : t; };
        if (key) info[key] = { label: clean(row[4]), name: clean(row[7]) };
      });
    }

    const lastRow = XLSX.utils.decode_range(ws['!ref']).e.r;
    const blocks = [];
    const covered = new Set();
    let door = null;
    for (const m of ws['!merges'] || []) {
      if (m.s.c < 1 || m.s.c > LAST_COL || m.s.r < 1) continue;
      for (let r = m.s.r; r <= m.e.r; r++) for (let c = m.s.c; c <= m.e.c; c++) covered.add(r + ':' + c);
      blocks.push(m);
    }
    for (let r = 1; r <= lastRow; r++) {
      for (let c = 1; c <= LAST_COL; c++) {
        if (covered.has(r + ':' + c)) continue;
        if (cellText(ws[XLSX.utils.encode_cell({ r, c })])) blocks.push({ s: { r, c }, e: { r, c } });
      }
    }

    // بخش‌ها: ردیف‌های پشت‌سرهم با یک رنگ در ستون A؛ نام بخش از ستون S
    const sections = [];
    for (let r = 1; r <= lastRow; r++) {
      const a = ws[XLSX.utils.encode_cell({ r, c: 0 })];
      const rgb = a && a.s && a.s.fgColor && a.s.fgColor.rgb;
      if (!rgb) continue;
      const color = '#' + String(rgb).slice(-6);
      const name = cellText(ws[XLSX.utils.encode_cell({ r, c: 18 })]);
      let sec = sections[sections.length - 1];
      if (!sec || sec.color !== color) {
        sec = { color, name: '', r0: r, r1: r };
        sections.push(sec);
      }
      sec.r1 = r;
      if (!sec.name && name) sec.name = name;
    }
    sections.forEach((sec) => { sec.y0 = (sec.r0 - 1) * CH; sec.h = (sec.r1 - sec.r0 + 1) * CH; });
    const sectionAt = (r) => sections.find((sec) => r >= sec.r0 && r <= sec.r1) || null;

    const cells = [];
    const index = {};
    let labelCount = 0;
    for (const m of blocks) {
      const addr = XLSX.utils.encode_cell(m.s);
      const text = cellText(ws[addr]);
      const x0 = (m.s.c - 1) * CW;
      const y0 = (m.s.r - 1) * CH;
      const w = (m.e.c - m.s.c + 1) * CW;
      const h = (m.e.r - m.s.r + 1) * CH;
      if (/^enter$/i.test(text)) { door = { x: x0 + w / 2, w: Math.min(w, 160) }; continue; }
      const compact = toEn(text).replace(/\s+/g, '');
      const codes = /^\d+$/.test(compact) ? [compact.length <= 4 ? BARCODE_PREFIX + compact.padStart(4, '0') : compact] : [];
      const meta = info[addr] || { label: '', name: '' };
      const label = meta.label || (codes.length ? '' : text);
      // فاصله از ورودی: عدد ستون A در پایین‌ترین ردیف پالت (نزدیک‌ترین به ورودی)
      const dist = parseFloat(toEn(cellText(ws[XLSX.utils.encode_cell({ r: m.e.r, c: 0 })])));
      const idx = cells.length;
      cells.push({
        r: m.s.r, c: m.s.c,
        x: m.s.c, y: Number.isFinite(dist) ? dist : lastRow - m.e.r + 1,
        x0, y0, w, h, cx: x0 + w / 2, cy: y0 + h / 2,
        fill: '', kind: codes.length ? 'pallet' : 'zone',
        text, label, codes, labels: meta.name ? [meta.name] : [], name: meta.name,
        color: (sectionAt(m.s.r) || {}).color || '',
        section: (sectionAt(m.s.r) || {}).name || ''
      });
      for (const k of codes) (index[k] ||= []).push(idx);
      if (meta.label) labelCount += 1;
    }
    if (!Object.keys(index).length) throw new Error('هیچ بارکدی روی نقشه‌ی انبار ۲ پیدا نشد.');

    const grid = {
      r0: 1, c0: 1,
      xs: Array.from({ length: LAST_COL + 1 }, (_, k) => k * CW),
      ys: Array.from({ length: lastRow + 1 }, (_, k) => k * CH),
      xm: Array.from({ length: LAST_COL }, (_, k) => k + 1),
      ym: Array.from({ length: lastRow }, (_, k) => {
        const d = parseFloat(toEn(cellText(ws[XLSX.utils.encode_cell({ r: k + 1, c: 0 })])));
        return Number.isFinite(d) ? d : lastRow - k;
      })
    };

    return {
      type: 'grid',
      grid,
      sections,
      source: sourceName,
      layoutSource: null,
      savedAt: Date.now(),
      geo: { W: LAST_COL * CW, H: lastRow * CH },
      cells,
      index,
      office: null,
      door,
      stats: {
        barcodes: Object.keys(index).length,
        locations: cells.filter((c) => c.codes.length).length,
        codes: labelCount
      }
    };
  }

  /* ---------- خواندن فایل سفارش ---------- */
  function parseOrder(wb) {
    const ws = wb.Sheets[wb.SheetNames[0]];
    const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '', raw: true, blankrows: false });
    const h = rows.findIndex((r) => r.some((v) => /بارک|barcode/i.test(normFa(v))));
    const head = h >= 0 ? rows[h].map((v) => normFa(v)) : [];
    const find = (re) => head.findIndex((v) => re.test(v));
    let cB = find(/بارک|barcode/i);
    let cN = find(/نام|محصول|کالا|product|name/i);
    let cQ = find(/تعداد|مقدار|order\s*count|count|qty|quantity/i);
    if (cB < 0) cB = 0;
    if (cN < 0) cN = cB === 1 ? 2 : 1;
    if (cQ < 0) cQ = [0, 1, 2].find((i) => i !== cB && i !== cN) ?? 2;

    const items = [];
    for (let i = h + 1; i < rows.length; i++) {
      const row = rows[i];
      const barcode = normBarcode(row[cB]);
      if (!barcode) continue;
      const name = String(row[cN] ?? '').trim() || 'کالای بدون نام';
      const q = parseInt(toEn(row[cQ]).replace(/[^\d]/g, ''), 10);
      items.push({ barcode, name, need: q > 0 ? q : 1 });
    }
    if (!items.length) throw new Error('هیچ ردیفی با بارکد در فایل پیدا نشد. ستون «بارکد» را بررسی کنید.');
    return items;
  }

  /* ---------- نقشه: جست‌وجو و مسیر ---------- */
  const cellAt = (i) => state.layout.cells[i];
  // باند ۲ متری از پایین به بالا؛ در باندهای زوج x صعودی، در باندهای فرد نزولی
  const routeKey = (c) => {
    if (!c || c.x === null) return 1e9;
    const band = Math.floor(c.y / ROUTE_BAND_M);
    return band * 1000 + (band % 2 === 0 ? c.x : 100 - c.x);
  };
  // محل‌ها در هر دو انبار: { w: شماره انبار، i: شماره خانه }
  const refCell = (ref) => state.layouts[ref.w].cells[ref.i];
  const hasMap = () => WH_IDS.some((w) => state.layouts[w]);
  const locsOf = (bc) => WH_IDS.flatMap((w) => {
    const L = state.layouts[w];
    return ((L && L.index[bc]) || []).slice()
      .sort((a, b) => routeKey(L.cells[a]) - routeKey(L.cells[b]))
      .map((i) => ({ w, i }));
  });
  const primaryOf = (item) => {
    const locs = locsOf(item.barcode);
    if (!locs.length) return null;
    return locs[Math.min(item.loc || 0, locs.length - 1)];
  };
  const posText = (c, w) => (state.layouts[w] && state.layouts[w].type === 'grid'
    ? [c.section, `ردیف ${fa(c.y)} از ورودی`, `ستون ${fa(c.x)}`].filter(Boolean)
    : [c.section, `${fmtM(c.x)} متر از چپ`, `${fmtM(c.y)} متر از پایین`].filter(Boolean));

  /* ---------- سفارش ---------- */
  function buildOrder(name, rawItems) {
    const items = rawItems.map((it) => ({
      id: uid(), barcode: it.barcode, name: it.name, need: it.need,
      picked: null, status: 'pending', loc: 0
    }));
    // اول همه‌ی اقلام انبار ۱، بعد انبار ۲؛ داخل هر انبار به ترتیب مسیر
    const orderKey = (bc) => {
      const first = locsOf(bc)[0];
      return first ? Number(first.w) * 1e7 + routeKey(refCell(first)) : 1e12;
    };
    items.sort((a, b) => orderKey(a.barcode) - orderKey(b.barcode));
    return { id: uid(), name, createdAt: Date.now(), items, cursor: items[0] ? items[0].id : null };
  }

  const orderById = (id) => state.orders.find((o) => o.id === id);
  const currentItem = (order) => {
    const byCursor = order.items.find((i) => i.id === order.cursor);
    if (byCursor) return byCursor;
    return order.items.find((i) => i.status === 'pending') || null;
  };
  const nextPending = (order, fromId) => {
    const idx = order.items.findIndex((i) => i.id === fromId);
    const after = order.items.slice(idx + 1).find((i) => i.status === 'pending');
    return after || order.items.find((i) => i.status === 'pending') || null;
  };
  const orderStats = (order) => {
    const done = order.items.filter((i) => i.status === 'done').length;
    const partial = order.items.filter((i) => i.status === 'partial').length;
    const missing = order.items.filter((i) => i.status === 'missing').length;
    return { done, partial, missing, handled: done + partial + missing, total: order.items.length };
  };
  const saveOrders = () => store.write(KEY_ORDERS, state.orders);

  /* ---------- نقشه SVG (طراحی اختصاصی) ---------- */
  function mapSVG(primaryIdx, hitSet, edit) {
    const L = state.layout;
    const W = L.geo.W;
    const H = L.geo.H;
    const P = MAP_PAD;
    const VW = W + 2 * P;
    const VH = H + DOOR_SPACE + 2 * P;
    const showText = textVisible();
    const out = [];

    out.push(`<svg class="map-svg" viewBox="${-P} ${-P} ${VW} ${VH}" xmlns="http://www.w3.org/2000/svg" role="img" aria-label="نقشه انبار">`);
    out.push(`<defs>
      <linearGradient id="gBlue" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#8FBBFF"/><stop offset="1" stop-color="#3D7BEE"/></linearGradient>
      <linearGradient id="gGreen" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#6ED9A2"/><stop offset="1" stop-color="#22A463"/></linearGradient>
      <linearGradient id="gZone" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#F3F5F9"/><stop offset="1" stop-color="#DFE5EE"/></linearGradient>
      <linearGradient id="gFloor" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#FFFFFF"/><stop offset="1" stop-color="#F1F4F9"/></linearGradient>
      <pattern id="dots" width="16" height="16" patternUnits="userSpaceOnUse"><circle cx="2" cy="2" r="1.1" fill="#D6DEE9"/></pattern>
      <filter id="shadow" x="-10%" y="-10%" width="120%" height="130%"><feDropShadow dx="0" dy="2" stdDeviation="2" flood-color="#0F172A" flood-opacity="0.22"/></filter>
    </defs>`);

    // سطح انبار با نقطه‌های شبکه
    out.push(`<rect class="floor" x="${-P}" y="${-P}" width="${VW}" height="${VH}" rx="22"/>`);
    out.push(`<rect class="floor-dots" x="${-P}" y="${-P}" width="${VW}" height="${VH}" rx="22" fill="url(#dots)"/>`);
    out.push(`<rect class="wall" x="0" y="0" width="${W}" height="${H}" rx="10"/>`);

    // بخش‌بندی رنگی انبار (همان رنگ‌های فایل اکسل)
    (L.sections || []).forEach((sec) => {
      out.push(`<rect x="0" y="${sec.y0}" width="${W}" height="${sec.h}" fill="${esc(sec.color)}" opacity=".28"/>`);
      out.push(`<line class="sec-line" x1="0" x2="${W}" y1="${sec.y0}" y2="${sec.y0}" stroke="${esc(sec.color)}"/>`);
    });

    // بلوک‌ها: پالت (آبی)، قفسه (سبز)، ناحیه‌ها (خاکستری)
    let blocks = '';
    let texts = '';
    L.cells.forEach((c, i) => {
      if (!c.kind) return;
      const inset = 1.6;
      const x = c.x0 + inset;
      const y = c.y0 + inset;
      const w = Math.max(1, c.w - 2 * inset);
      const h = Math.max(1, c.h - 2 * inset);
      const fill = (c.kind === 'pallet' || c.kind === 'rack') && c.color ? esc(c.color) : c.kind === 'pallet' ? 'url(#gBlue)' : c.kind === 'rack' ? 'url(#gGreen)' : 'url(#gZone)';
      const isSel = i === primaryIdx;
      const isHit = !isSel && hitSet.has(i);
      const cls = `blk ${c.kind}${isSel ? ' sel' : isHit ? ' hit' : ''}`;
      blocks += `<rect class="${cls}" x="${x.toFixed(2)}" y="${y.toFixed(2)}" width="${w.toFixed(2)}" height="${h.toFixed(2)}" rx="${Math.min(5, h / 3).toFixed(2)}" fill="${fill}"/>`;
      if (c.kind !== 'zone' && h > 8) {
        blocks += `<rect x="${(x + 1.5).toFixed(2)}" y="${(y + 1.2).toFixed(2)}" width="${Math.max(0, w - 3).toFixed(2)}" height="${Math.min(2.2, h / 4).toFixed(2)}" rx="1" fill="#FFFFFF" opacity=".45"/>`;
      }
      const label = c.label || '';
      if (label && (showText || isSel || isHit || c.kind === 'zone')) {
        const fit = L.type === 'grid' ? w / (label.length * 0.62) : Infinity; // کدهای بلند انبار ۲ از پالت بیرون نزنند
        const fs = Math.max(4.5, Math.min(h * 0.46, 10, w * 0.22, fit));
        const color = isSel ? '#0F172A' : c.kind === 'zone' ? '#475569' : '#0B1B33';
        texts += `<text x="${c.cx.toFixed(2)}" y="${c.cy.toFixed(2)}" font-size="${fs.toFixed(2)}" fill="${color}" text-anchor="middle" dominant-baseline="central" font-weight="700">${esc(label)}</text>`;
      }
    });
    out.push(`<g class="blocks" filter="url(#shadow)">${blocks}</g>`);
    out.push(`<g class="labels">${texts}</g>`);
    // نام هر بخش در فضای خالی وسط انبار
    (L.sections || []).forEach((sec) => {
      if (!sec.name) return;
      out.push(`<text class="sec-label" x="${(W * 0.41).toFixed(1)}" y="${(sec.y0 + sec.h / 2).toFixed(1)}" text-anchor="middle" dominant-baseline="central">${esc(sec.name.replace(/\d/g, (d) => '۰۱۲۳۴۵۶۷۸۹'[d]))}</text>`);
    });

    // نشانگر محل کالا
    if (primaryIdx !== null && primaryIdx !== undefined) {
      const p = L.cells[primaryIdx];
      const r = Math.max(12, W * 0.011);
      out.push(`<g class="pin">
        <circle class="pulse" cx="${p.cx.toFixed(2)}" cy="${p.cy.toFixed(2)}" r="${(r * 2.4).toFixed(1)}"/>
        <circle class="ring" cx="${p.cx.toFixed(2)}" cy="${p.cy.toFixed(2)}" r="${(r * 1.1).toFixed(1)}"/>
        <circle class="dot" cx="${p.cx.toFixed(2)}" cy="${p.cy.toFixed(2)}" r="${(r * 0.45).toFixed(1)}"/>
      </g>`);
    }

    // موقعیت فعلی کاربر (آبی، جدا از نشانگر کالا)
    const meIdx = edit ? null : meCellIndex();
    if (meIdx !== null) {
      const m = L.cells[meIdx];
      const r = Math.max(9, W * 0.008);
      out.push(`<g class="me-mark">
        <circle class="me-pulse" cx="${m.cx.toFixed(2)}" cy="${m.cy.toFixed(2)}" r="${(r * 2.2).toFixed(1)}"/>
        <circle class="me-ring" cx="${m.cx.toFixed(2)}" cy="${m.cy.toFixed(2)}" r="${(r * 0.9).toFixed(1)}"/>
        <circle class="me-dot" cx="${m.cx.toFixed(2)}" cy="${m.cy.toFixed(2)}" r="${(r * 0.45).toFixed(1)}"/>
      </g>`);
    }

    // ورودی انبار: کنار «اداری»، لبه پایین
    let door = L.door || null;
    if (!door && L.office !== null && L.office !== undefined) {
      const o = L.cells[L.office];
      door = { x: o.x0 + o.w / 2, w: Math.max(o.w * 2, 60) };
    }
    if (door) {
      out.push(`<rect class="door" x="${(door.x - door.w / 2).toFixed(2)}" y="${(H + 10).toFixed(2)}" width="${door.w.toFixed(2)}" height="12" rx="6"/>`);
      out.push(`<text class="entry" x="${door.x.toFixed(2)}" y="${(H + 44).toFixed(2)}" text-anchor="middle">ورودی انبار</text>`);
    }
    // خانه‌ی انتخاب‌شده در ویرایش انبار و دستگیره‌ی تغییر اندازه
    const picked = edit && L.cells[edit.sel];
    if (picked) {
      out.push(`<rect id="edSel" class="ed-sel" x="${picked.x0}" y="${picked.y0}" width="${picked.w}" height="${picked.h}" rx="4"/>`);
      out.push(`<circle id="edHandle" class="ed-handle" cx="${picked.x0 + picked.w}" cy="${picked.y0 + picked.h}" r="12"/>`);
    }
    out.push('</svg>');
    return out.join('');
  }

  /* ---------- موقعیت کاربر و جست‌وجو ---------- */
  function meRef(w = state.wh) {
    const L = state.layouts[w];
    if (!L || !state.me[w]) return null;
    const i = L.cells.findIndex((c) => c.kind && `${c.r}-${c.c}` === state.me[w]);
    return i >= 0 ? { w, i } : null;
  }

  function meCellIndex() {
    const m = meRef();
    return m ? m.i : null;
  }

  /** ثبت (key) یا پاک کردن (null) موقعیت در یک انبار؛ انبار دیگر دست نمی‌خورد */
  function setMe(w, key) {
    if (key) state.me[w] = key;
    else delete state.me[w];
    store.write(KEY_ME, state.me);
  }

  function cellName(c) {
    return c.label || (c.codes && c.codes[0]) || `ردیف ${fa(c.r + 1)} · ستون ${fa(c.c + 1)}`;
  }

  /** جست‌وجو: عدد → بارکد کامل (با پیشوند) یا برچسب دقیق؛ متن → بخشی از برچسب خانه‌ها */
  function findCells(q, w = state.wh) {
    const L = state.layouts[w];
    if (!L) return [];
    const compact = normFa(q).replace(/\s/g, '').toLowerCase();
    if (!compact) return [];
    const out = new Set();
    if (/^\d+$/.test(compact)) {
      (L.index[normBarcode(compact)] || []).forEach((i) => out.add(i));
    }
    const digits = /^\d+$/.test(compact);
    L.cells.forEach((c, i) => {
      if (!c.kind) return;
      const labels = [c.label, ...(c.labels || [])].filter(Boolean)
        .map((s) => normFa(s).replace(/\s/g, '').toLowerCase());
      if (labels.some((l) => (digits ? l === compact : l.includes(compact)))) out.add(i);
    });
    return [...out].sort((a, b) => {
      const A = L.cells[a];
      const B = L.cells[b];
      return (A.y - B.y) || (A.x - B.x);
    });
  }

  function searchFocus() {
    const hits = findCells(state.view.q || '');
    return hits.includes(state.view.focus) ? state.view.focus : (hits[0] ?? null);
  }

  function meBar() {
    // صفحه‌ی اصلی: موقعیت‌های هر دو انبار؛ کنار نقشه: فقط همان انباری که دیده می‌شود
    const home = state.view.name === 'home';
    const found = (home ? WH_IDS : [state.wh]).map((w) => meRef(w)).filter(Boolean);
    const many = WH_IDS.filter((w) => state.layouts[w]).length > 1;
    const text = found.length
      ? `موقعیت شما: ${found.map((m) => `<b>${esc(cellName(refCell(m)))}</b>${many ? ` (${WH_NAMES[m.w]})` : ''}`).join('، ')}`
      : `موقعیت شما ${many && !home ? 'در ' + WH_NAMES[state.wh] + ' ' : ''}مشخص نیست. روی نقشه بزنید یا QR کنار راهرو را اسکن کنید.`;
    return `<div class="me-bar">${ICON.pin}<span>${text}</span>${found.length ? '<button class="btn small ghost" data-action="me-clear">پاک کردن</button>' : ''}</div>`;
  }

  /** دکمه‌های انتخاب انبار؛ count اختیاری تعداد نتیجه یا محل را کنار نام نشان می‌دهد */
  function whTabs(count) {
    const ids = WH_IDS.filter((w) => state.layouts[w]);
    if (ids.length < 2) return '';
    return `<div class="wh-tabs">${ids.map((w) =>
      `<button type="button" class="chip ${w === state.wh ? 'on' : ''}" data-action="wh" data-w="${w}">${WH_NAMES[w]}${count ? ` (${fa(count(w))})` : ''}</button>`).join('')}</div>`;
  }

  const textVisible = () => (state.full ? state.fullScale >= 2.5 : state.zoom >= TEXT_ZOOM);

  const ICON_EXPAND = '<svg viewBox="0 0 24 24" width="22" height="22"><path d="M8 7l-5 5 5 5M16 7l5 5-5 5" fill="none" stroke="currentColor" stroke-width="2.4" stroke-linecap="round" stroke-linejoin="round"/></svg>';
  const ICON_CLOSE = '<svg viewBox="0 0 24 24" width="22" height="22"><path d="M6 6l12 12M18 6 6 18" fill="none" stroke="currentColor" stroke-width="2.4" stroke-linecap="round"/></svg>';

  function mapStage(svg, overlay = '') {
    const scale = state.full ? state.fullScale : ZOOMS[state.zoom];
    return `<div class="map-stage">
      <div class="map-wrap" id="mapWrap"><div class="map-inner" style="width:${scale * 100}%">${svg}</div></div>
      <button type="button" class="map-btn map-expand" data-action="full" aria-label="${state.full ? 'بستن نمای تمام‌صفحه' : 'نقشه تمام‌صفحه'}">${state.full ? ICON_CLOSE : ICON_EXPAND}</button>
      ${state.full ? `<div class="map-zoom">
        <button type="button" class="map-btn" data-action="full-zoom" data-f="1.35" aria-label="بزرگ‌تر">+</button>
        <button type="button" class="map-btn" data-action="full-zoom" data-f="0.74" aria-label="کوچک‌تر">−</button>
      </div>${overlay}` : ''}
    </div>`;
  }

  /** بزرگ‌نمایی در حالت تمام‌صفحه؛ نقطه‌ی (ax, ay) از قاب نقشه ثابت می‌ماند */
  function zoomTo(scale, ax, ay) {
    const wrap = document.getElementById('mapWrap');
    if (!wrap) return;
    const next = Math.min(8, Math.max(1, scale));
    const ratio = next / state.fullScale;
    const left = (wrap.scrollLeft + ax) * ratio - ax;
    const top = (wrap.scrollTop + ay) * ratio - ay;
    state.fullScale = next;
    wrap.querySelector('.map-inner').style.width = `${next * 100}%`;
    wrap.scrollLeft = left;
    wrap.scrollTop = top;
  }

  /** بعد از بزرگ‌نمایی، اگر نمایش کدها باید عوض شود نقشه دوباره رسم می‌شود */
  function refreshLabels(hadText) {
    if (hadText === textVisible()) return;
    const wrap = document.getElementById('mapWrap');
    state.keepScroll = wrap ? { top: wrap.scrollTop, left: wrap.scrollLeft } : null;
    render();
  }

  function setFull(on) {
    if (on === state.full) return;
    if (!on && history.state && history.state.whFull) { history.back(); return; } // popstate می‌بندد
    state.full = on;
    if (on) history.pushState({ whFull: true }, ''); // دکمه‌ی برگشت گوشی نقشه را می‌بندد
    state.lastPinKey = '';
    render();
  }

  const legendKinds = () => (state.layout && state.layout.sections
    ? '<span>رنگ‌ها: بخش‌های انبار</span>'
    : '<span><i class="lg-pallet"></i>پالت</span><span><i class="lg-rack"></i>قفسه</span>');

  const searchFormHTML = (q = '') => `
    <form class="search-form" id="searchForm">
      <input class="input" id="qInput" type="search" value="${esc(q)}" placeholder="کد کالا، مثلاً 280 یا 720P" autocomplete="off" enterkeyhint="search">
      <button class="btn primary" type="submit">جستجو</button>
    </form>`;

  function searchView(q) {
    // اگر در انبار فعلی نتیجه‌ای نیست، انباری که نتیجه دارد نمایش داده شود
    if (!findCells(q).length) state.wh = WH_IDS.find((w) => findCells(q, w).length) || state.wh;
    const tabs = whTabs((w) => findCells(q, w).length);
    const hits = findCells(q);
    const focus = searchFocus();
    subtitle.textContent = 'جستجوی کالا';
    const head = `<section class="order-head"><div><span class="eyebrow">جستجو</span><h2>${esc(q)}</h2></div></section>`;
    if (!state.layout) return `${head}${searchFormHTML(q)}<p class="warn-text">نقشه بارگذاری نشده است.</p>`;
    if (!hits.length) return `${head}${searchFormHTML(q)}${meBar()}<div class="card empty">چیزی با «${esc(q)}» روی نقشه پیدا نشد.</div>`;

    const list = hits.map((i) => {
      const c = cellAt(i);
      return `<button class="hit-item ${i === focus ? 'on' : ''}" data-action="search-focus" data-i="${i}">
        <b>${esc(cellName(c))}</b>
        <span>${posText(c, state.wh).join(' · ')}${c.name ? ' · ' + esc(c.name) : ''}</span>
      </button>`;
    }).join('');

    return `${head}${searchFormHTML(q)}${tabs}
      <article class="card map-card${state.full ? ' full' : ''}">
        <div class="map-tools">
          <h3>${fa(hits.length)} محل پیدا شد</h3>
          <button class="btn small ghost" data-action="zoom">بزرگ‌نمایی ${ZOOM_LABEL[state.zoom]}</button>
        </div>
        ${meBar()}
        ${mapStage(mapSVG(focus, new Set(hits)))}
        <div class="legend">
          ${legendKinds()}
          <span><i class="lg-pin"></i>محل کالا</span>
          <span><i class="lg-me"></i>شما</span>
        </div>
        <p class="hint">برای ثبت موقعیت خود، روی نقشه بزنید.</p>
      </article>
      <div class="hit-list">${list}</div>`;
  }

  /* ---------- قالب‌ها ---------- */
  const ICON = {
    upload: '<svg viewBox="0 0 24 24" width="24" height="24"><path d="M12 16V4m0 0-4 4m4-4 4 4M4 16v3a1 1 0 0 0 1 1h14a1 1 0 0 0 1-1v-3" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"/></svg>',
    pin: '<svg viewBox="0 0 24 24" width="16" height="16"><path d="M12 22s7-6.2 7-12a7 7 0 1 0-14 0c0 5.8 7 12 7 12Zm0-9.2a2.8 2.8 0 1 1 0-5.6 2.8 2.8 0 0 1 0 5.6Z" fill="currentColor"/></svg>',
    trash: '<svg viewBox="0 0 24 24" width="18" height="18"><path d="M4 7h16M10 11v6M14 11v6M6 7l1 12a2 2 0 0 0 2 2h6a2 2 0 0 0 2-2l1-12M9 7V4h6v3" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"/></svg>',
    box: '<svg viewBox="0 0 24 24" width="22" height="22"><path d="M12 2 3 6.5v11L12 22l9-4.5v-11L12 2Zm0 2.2 6.8 3.4L12 11 5.2 7.6 12 4.2ZM5 9.3l6 3v7.3l-6-3V9.3Zm8 10.3v-7.3l6-3v7.3l-6 3Z" fill="currentColor"/></svg>',
    map: '<svg viewBox="0 0 24 24" width="22" height="22"><path d="M9 4 3 6v14l6-2 6 2 6-2V4l-6 2-6-2Zm0 0v14m6-12v14" fill="none" stroke="currentColor" stroke-width="2" stroke-linejoin="round"/></svg>',
    plus: '<svg viewBox="0 0 24 24" width="22" height="22"><path d="M12 5v14M5 12h14" fill="none" stroke="currentColor" stroke-width="2.4" stroke-linecap="round"/></svg>',
    check: '<svg viewBox="0 0 24 24" width="32" height="32"><path d="m5 12.5 4.5 4.5L19 7.5" fill="none" stroke="currentColor" stroke-width="2.6" stroke-linecap="round" stroke-linejoin="round"/></svg>',
    alert: '<svg viewBox="0 0 24 24" width="22" height="22"><path d="M12 3 2 20h20L12 3Zm0 6v5m0 3h.01" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"/></svg>',
    moon: '<svg viewBox="0 0 24 24" width="20" height="20"><path d="M20 14.5A8 8 0 0 1 9.5 4a8 8 0 1 0 10.5 10.5Z" fill="none" stroke="currentColor" stroke-width="2" stroke-linejoin="round"/></svg>',
    sun: '<svg viewBox="0 0 24 24" width="20" height="20"><circle cx="12" cy="12" r="4" fill="none" stroke="currentColor" stroke-width="2"/><path d="M12 2v2m0 16v2M4.9 4.9l1.4 1.4m11.4 11.4 1.4 1.4M2 12h2m16 0h2M4.9 19.1l1.4-1.4m11.4-11.4 1.4-1.4" stroke="currentColor" stroke-width="2" stroke-linecap="round"/></svg>'
  };

  const STATUS_TEXT = { pending: 'در انتظار', done: 'برداشت شد', partial: 'کمتر از نیاز', missing: 'پیدا نشد' };

  function mapStatusCard() {
    if (hasMap()) {
      return WH_IDS.filter((w) => state.layouts[w]).map((w) => {
      const s = state.layouts[w].stats;
      const files = [state.layouts[w].source, state.layouts[w].layoutSource].filter(Boolean).join(' + ');
      return `
        <section class="hero">
          <h2>نقشه ${WH_NAMES[w]} آماده است</h2>
          <p>${esc(files)}</p>
          <div class="stats">
            <div class="stat"><b>${fa(s.barcodes)}</b><span>بارکد</span></div>
            <div class="stat"><b>${fa(s.locations)}</b><span>محل ثبت‌شده</span></div>
            <div class="stat"><b>${fa(s.codes)}</b><span>کد انبار</span></div>
          </div>
        </section>`;
      }).join('');
    }
    return `
      <div class="notice bad">${ICON.alert}<div>
        <b>نقشه بارگذاری نشده است.</b><br>${esc(state.mapError || 'فایل‌های نقشه را ایمپورت کنید.')}
      </div></div>`;
  }

  function homeView() {
    const orderCards = state.orders.length
      ? state.orders.map((o) => {
          const s = orderStats(o);
          const pct = s.total ? Math.round((s.handled / s.total) * 100) : 0;
          return `
          <article class="card order-card">
            <div class="order-row" data-action="open" data-id="${o.id}" role="button" tabindex="0">
              <div class="order-ico">${ICON.box}</div>
              <div class="order-meta">
                <h3>${esc(o.name)}</h3>
                <p>${fa(s.handled)} از ${fa(s.total)} قلم · ${dateFa(o.createdAt)}</p>
              </div>
              <button class="del" data-action="delete" data-id="${o.id}" aria-label="حذف سفارش">${ICON.trash}</button>
            </div>
            <div class="bar"><i style="width:${pct}%"></i></div>
          </article>`;
        }).join('')
      : `<div class="card empty">${ICON.box}<br>هنوز سفارشی ساخته نشده است.<br>فایل سفارش را ایمپورت کنید یا سفارش دستی بسازید.</div>`;

    return `
      ${mapStatusCard()}
      ${hasMap() ? `<section class="card search-card"><h3>جستجوی کالا یا کد</h3>${searchFormHTML()}${meBar()}</section>` : ''}
      <div class="action-grid">
        <button class="btn primary" data-action="import-order">${ICON.upload}<span>ایمپورت فایل سفارش</span></button>
        <button class="btn" data-action="manual">${ICON.plus}<span>سفارش دستی</span></button>
        <button class="btn" data-action="import-map">${ICON.map}<span>ایمپورت نقشه و لیوت</span></button>
        ${WH_IDS.every((w) => state.layouts[w]) ? '' : `<button class="btn" data-action="retry-default">${ICON.map}<span>بارگذاری نقشه پیش‌فرض</span></button>`}
      </div>
      <div class="section-title"><span>سفارش‌ها</span><span>${fa(state.orders.length)}</span></div>
      ${orderCards}`;
  }

  function orderView(order) {
    const s = orderStats(order);
    const pct = s.total ? Math.round((s.handled / s.total) * 100) : 0;
    const cur = currentItem(order);
    subtitle.textContent = 'برداشت سفارش';

    const header = `
      <section class="order-head">
        <div><span class="eyebrow">سفارش</span><h2>${esc(order.name)}</h2></div>
        <div class="progress">
          <div class="progress-row"><span>${fa(s.handled)} از ${fa(s.total)} قلم</span><span>${fa(pct)}٪</span></div>
          <div class="bar"><i style="width:${pct}%"></i></div>
        </div>
      </section>`;

    if (!cur) {
      return `${header}${summaryView(order, s)}${itemsView(order)}`;
    }

    const idxInOrder = order.items.indexOf(cur);
    const locs = locsOf(cur.barcode);
    const primary = primaryOf(cur);
    if (primary) state.wh = primary.w; // نقشه‌ی انبارِ محلِ انتخاب‌شده
    const primaryIdx = primary ? primary.i : null;
    const primaryLoc = primary ? refCell(primary) : null;
    const multiWh = WH_IDS.filter((w) => state.layouts[w]).length > 1;
    const curLoc = Math.min(cur.loc || 0, Math.max(0, locs.length - 1));
    const picked = cur.picked ?? cur.need;
    const isPending = cur.status === 'pending';

    const locBlock = !hasMap()
      ? `<p class="warn-text">نقشه بارگذاری نشده است.</p>`
      : primaryLoc
        ? `<div class="loc">
             ${primaryLoc.label ? `<div class="code-box"><span>کد روی کارتن</span><b>${esc(primaryLoc.label)}</b></div>` : ''}
             <div class="loc-pills">
               ${multiWh ? `<span class="pill">${ICON.box} ${WH_NAMES[primary.w]}</span>` : ''}
               ${posText(primaryLoc, primary.w).map((t) => `<span class="pill">${ICON.pin} ${t}</span>`).join('')}
             </div>
             ${locs.length > 1 ? `<div class="chips">${locs.map((ref, k) =>
               `<button class="chip ${k === curLoc ? 'on' : ''}" data-action="set-loc" data-i="${k}">${multiWh ? WH_NAMES[ref.w] + ' · ' : ''}محل ${fa(k + 1)}${refCell(ref).label ? ' · ' + esc(refCell(ref).label) : ''}</button>`).join('')}</div>` : ''}
           </div>`
        : `<p class="warn-text">این بارکد روی نقشه ثبت نشده است. کالا را دستی پیدا کنید یا نقشه را بررسی کنید.</p>`;

    const focus = `
      <article class="card focus">
        <div class="focus-top">
          <span class="badge">قلم ${fa(idxInOrder + 1)} از ${fa(order.items.length)}</span>
          <span class="status s-${cur.status}">${STATUS_TEXT[cur.status]}</span>
        </div>
        <h3 class="item-name">${esc(cur.name)}</h3>
        <span class="barcode">${esc(cur.barcode)}</span>
        <div class="need"><span>تعداد موردنیاز برای برداشت</span><strong>${fa(cur.need)}</strong><small>عدد</small></div>
        ${locBlock}
      </article>`;

    const pickWhere = primaryLoc
      ? [primaryLoc.label, multiWh ? WH_NAMES[primary.w] : '', ...posText(primaryLoc, primary.w)].filter(Boolean).join(' · ')
      : 'موقعیت روی نقشه ثبت نشده';
    const pickCard = `
      <div class="pick-card" dir="rtl">
        <div class="pick-info">
          <small>قلم ${fa(idxInOrder + 1)} از ${fa(order.items.length)}</small>
          <b>${esc(cur.name)}</b>
          <small>${esc(pickWhere)}</small>
        </div>
        ${isPending ? `
        <div class="pick-row">
          <div class="pick-qty">
            <button data-action="step" data-d="-1" aria-label="کم کردن">−</button>
            <span><output>${fa(picked)}</output> ${picked === cur.need ? 'عدد' : 'از ' + fa(cur.need)}</span>
            <button data-action="step" data-d="1" aria-label="اضافه کردن">+</button>
          </div>
          <button class="pick-ok" data-action="confirm" aria-label="تایید برداشت">${ICON.check}</button>
        </div>` : `<div class="pick-row"><span class="status s-${cur.status}">${STATUS_TEXT[cur.status]}</span></div>`}
      </div>`;

    const mapCard = state.layout ? `
      <article class="card map-card${state.full ? ' full' : ''}">
        <div class="map-tools">
          <h3>موقعیت در نقشه${multiWh ? ' ' + WH_NAMES[state.wh] : ''}</h3>
          <button class="btn small ghost" data-action="zoom">بزرگ‌نمایی ${ZOOM_LABEL[state.zoom]}</button>
        </div>
        ${meBar()}
        ${mapStage(mapSVG(primaryIdx ?? null, new Set(locs.filter((r) => r.w === state.wh).map((r) => r.i))), pickCard)}
        <div class="legend">
          ${legendKinds()}
          <span><i class="lg-pin"></i>محل کالا</span>
          <span><i class="lg-me"></i>شما</span>
          <span><i class="lg-door"></i>ورودی</span>
        </div>
      </article>` : '';

    const picker = isPending ? `
      <article class="card picker">
        <div class="stepper">
          <span class="lbl">تعداد برداشت‌شده</span>
          <div class="stepper-ctrl">
            <button data-action="step" data-d="-1" aria-label="کم کردن">−</button>
            <output>${fa(picked)}</output>
            <button data-action="step" data-d="1" aria-label="اضافه کردن">+</button>
          </div>
        </div>
        <div class="actions two">
          <button class="btn success" data-action="confirm">تایید برداشت</button>
          <button class="btn danger" data-action="missing">پیدا نشد</button>
        </div>
      </article>` : `
      <article class="card picker">
        <div class="actions">
          <button class="btn" data-action="reopen">بازگرداندن به لیست برداشت</button>
        </div>
      </article>`;

    return `${header}${focus}${mapCard}${picker}${itemsView(order)}`;
  }

  function itemsView(order) {
    const cur = currentItem(order);
    const rows = order.items.map((it, i) => {
      const locs = locsOf(it.barcode);
      const first = locs[0];
      const code = first
        ? (WH_IDS.filter((w) => state.layouts[w]).length > 1 ? ' · ' + WH_NAMES[first.w] : '') + (refCell(first).label ? ' · ' + esc(refCell(first).label) : '')
        : '';
      const sub = hasMap()
        ? (locs.length ? `${fa(locs.length)} محل${code}` : 'بدون موقعیت روی نقشه')
        : 'نقشه بارگذاری نشده';
      return `
        <div class="item-row ${cur && cur.id === it.id ? 'current' : ''}" data-action="focus" data-id="${it.id}" role="button" tabindex="0">
          <span class="n">${fa(i + 1)}</span>
          <div class="t"><b>${esc(it.name)}</b><small>${esc(it.barcode)} · ${sub}</small></div>
          <span class="s ${it.status}">${it.status === 'pending' ? fa(it.need) + ' عدد' : (it.status === 'missing' ? STATUS_TEXT.missing : fa(it.picked ?? 0) + ' از ' + fa(it.need))}</span>
        </div>`;
    }).join('');
    return `<div class="section-title"><span>همه اقلام (به ترتیب مسیر)</span><span>${fa(order.items.length)}</span></div>
            <div class="items">${rows}</div>`;
  }

  function summaryView(order, s) {
    subtitle.textContent = 'خلاصه برداشت';
    return `
      <article class="card done-card">
        <div class="check">${ICON.check}</div>
        <h2>برداشت این سفارش تمام شد</h2>
        <p>همه اقلام بررسی شدند. اقلام کم‌تر از نیاز یا پیدا‌نشده را در لیست زیر ببینید.</p>
        <div class="kpis">
          <div><b style="color:var(--ok)">${fa(s.done)}</b><span>برداشت شد</span></div>
          <div><b style="color:var(--warn)">${fa(s.partial)}</b><span>کمتر از نیاز</span></div>
          <div><b style="color:var(--bad)">${fa(s.missing)}</b><span>پیدا نشد</span></div>
        </div>
        <div class="actions" style="width:100%;margin-top:6px">
          <button class="btn" data-action="review-all">مرور همه اقلام</button>
        </div>
      </article>`;
  }

  const HELP = [
    ['شروع سریع', `
      <ol>
        <li>در «خانه»، فایل سفارش را با «ایمپورت فایل سفارش» انتخاب کنید.</li>
        <li>اپ اقلام را به ترتیب مسیر مرتب می‌کند.</li>
        <li>محل کالا را روی نقشه ببینید و بروید برداشت کنید.</li>
        <li>با تیک سبز تأیید کنید تا کالای بعدی بیاید.</li>
      </ol>`],
    ['ساخت سفارش', `
      <ul>
        <li><b>از فایل اکسل:</b> فایل باید ستون‌های «بارکد»، «نام محصول» و «تعداد» داشته باشد. ستون تعداد با نام Order count هم شناخته می‌شود.</li>
        <li><b>سفارش دستی:</b> بارکد کامل یا فقط ۴ رقم آخر بارکد را بنویسید، تعداد را وارد کنید و «ساخت سفارش» را بزنید. نام کالا اختیاری است.</li>
        <li>کالاهایی که بارکد کامل دارند (مثل <bdi>6260045200016</bdi>) همان‌طور که هستند شناخته می‌شوند.</li>
      </ul>`],
    ['برداشت کالا', `
      <ul>
        <li>کارت بالای صفحه نام کالا، بارکد، <b>تعداد موردنیاز</b> و <b>کد روی کارتن</b> (مثل <bdi>720 P</bdi>) را نشان می‌دهد. انباردار همین کد را روی کارتن‌ها می‌شناسد.</li>
        <li>نشانگر مشکی روی نقشه محل کالاست و فاصله‌اش از چپ و پایین (انبار ۱) یا ردیف و ستون (انبار ۲) نوشته می‌شود.</li>
        <li>اگر کالا در چند محل است، دکمه‌های «محل ۱»، «محل ۲» و … را بزنید تا بین آن‌ها جابه‌جا شوید.</li>
        <li>با <b>− و +</b> تعداد واقعی را وارد کنید و «تایید برداشت» را بزنید. اگر کمتر از نیاز برداشتید، ثبت می‌شود و کمبود نمایش داده می‌شود.</li>
        <li>اگر کالا نبود، «پیدا نشد» را بزنید تا به قلم بعدی بروید.</li>
        <li>در فهرست پایین صفحه هر قلم را بزنید تا دوباره باز شود. با «بازگرداندن به لیست برداشت» برداشت ثبت‌شده را برمی‌گردانید.</li>
      </ul>`],
    ['نقشه', `
      <ul>
        <li>در هر دو انبار، هر بخش (فاصله‌ی بین ستون‌ها) رنگ خودش را دارد و نام بخش روی آن نوشته شده است.</li>
        <li>با دکمه‌ی <b>&lt;&gt;</b> گوشه‌ی نقشه، نقشه تمام‌صفحه می‌شود. در آن حالت با انگشت بکشید، با <b>+ و −</b> یا با دو انگشت زوم کنید.</li>
        <li>در تمام‌صفحه، کارت پایین نام کالا و تعداد را نشان می‌دهد. با <b>تیک سبز</b> همان‌جا تأیید کنید و نقشه خودش به کالای بعدی می‌رود.</li>
        <li>برای بستن، ✕ یا دکمه‌ی برگشت گوشی را بزنید.</li>
      </ul>`],
    ['موقعیت من', `
      <ul>
        <li>روی نقشه نزدیک جایی که ایستاده‌اید بزنید. نشانگر نارنجی «شما» ثبت می‌شود و در گوشی می‌ماند.</li>
        <li>موقعیت هر انبار جدا ذخیره می‌شود.</li>
        <li>با «پاک کردن» موقعیت حذف می‌شود.</li>
        <li>موقعیت با GPS تشخیص داده نمی‌شود، چون داخل انبار دقیق نیست.</li>
      </ul>`],
    ['جستجو', `
      <ul>
        <li>در صفحه‌ی اصلی کد را بنویسید: عدد ۴ رقمی آخر بارکد (مثل <bdi>280</bdi>)، بارکد کامل، کد کارتن (مثل <bdi>720P</bdi>) یا بخشی از نام کالا.</li>
        <li>نتیجه‌ها با فاصله روی نقشه نشان داده می‌شوند. اگر در هر دو انبار نتیجه باشد، با دکمه‌ی «انبار ۱ / انبار ۲» بین آن‌ها جابه‌جا شوید.</li>
      </ul>`],
    ['دو انبار', `
      <ul>
        <li>یک سفارش می‌تواند کالاهایی از هر دو انبار داشته باشد. اول اقلام انبار ۱ و بعد انبار ۲ می‌آیند و اپ نقشه‌ی درست را خودش باز می‌کند.</li>
      </ul>`],
    ['ویرایش انبار', `
      <ul>
        <li>تب <b>«ویرایش»</b> پایین صفحه را باز کنید و انبار را انتخاب کنید.</li>
        <li><b>جابه‌جایی:</b> روی پالت بزنید تا انتخاب شود، بعد آن را بکشید یا با فلش‌ها خانه‌به‌خانه جابه‌جا کنید.</li>
        <li><b>تغییر اندازه:</b> دایره‌ی گوشه‌ی پالت را بکشید یا «عرض» و «طول» را کم و زیاد کنید.</li>
        <li><b>کالای جدید:</b> «+ کالای جدید» را بزنید، روی جای خالی بزنید و بارکد، کد کارتن و نام را پر کنید.</li>
        <li>پالت‌ها روی هم نمی‌افتند. اشتباه را با «برگرداندن» پس بگیرید.</li>
        <li><b>انتشار:</b> تغییرات فقط روی همین گوشی است. برای بقیه «دانلود فایل تغییرات» را بزنید و فایل <bdi>warehouse-edits.json</bdi> را در پوشه‌ی <bdi>data</bdi> گیت‌هاب آپلود کنید.</li>
        <li>اگر چند نفر ویرایش می‌کنند، پیش از شروع صبر کنید آخرین فایل منتشر شده باشد؛ آخرین فایل آپلودشده جای قبلی را می‌گیرد.</li>
        <li>رمز ویرایش فقط جلوی دست‌خوردن اشتباهی را می‌گیرد و امنیت کامل نیست.</li>
      </ul>`],
    ['تنظیمات و نصب', `
      <ul>
        <li><b>تم تیره:</b> دکمه‌ی ماه/خورشید بالای صفحه.</li>
        <li><b>نصب روی گوشی:</b> در Chrome اندروید «Install app» یا «Add to Home Screen» را بزنید. در آیفون با Safari دکمه‌ی Share و بعد «Add to Home Screen».</li>
        <li><b>ایمپورت نقشه و لیوت:</b> اگر نقشه خودکار بالا نیامد یا فایل‌ها عوض شدند، این دکمه را بزنید و فایل‌های اکسل نقشه را انتخاب کنید (می‌توانید هر دو انبار را با هم انتخاب کنید).</li>
      </ul>`],
    ['مشکلات رایج', `
      <ul>
        <li>«این بارکد روی نقشه ثبت نشده است»: کالا را دستی پیدا کنید و در نقشه اکسل ثبتش کنید.</li>
        <li>«نقشه بارگذاری نشده است»: اینترنت را بررسی کنید و «ایمپورت نقشه و لیوت» را بزنید.</li>
        <li>سفارش‌ها و موقعیت فقط روی همان گوشی ذخیره می‌شوند و بین گوشی‌ها همگام نمی‌شوند.</li>
        <li>ویرایش انبار هم تا وقتی فایل تغییرات را منتشر نکنید فقط روی همان گوشی است.</li>
      </ul>`]
  ];

  function helpView() {
    subtitle.textContent = 'آموزش';
    return `<section class="help">
      <h2 class="help-title">آموزش کار با اپ</h2>
      ${HELP.map(([title, body], i) => `<details class="help-item"${i === 0 ? ' open' : ''}><summary>${title}</summary><div class="help-body">${body}</div></details>`).join('')}
    </section>`;
  }

  function manualView() {
    subtitle.textContent = 'سفارش دستی';
    return `
      <section class="card" style="display:grid;gap:12px">
        <div>
          <h2 style="font-size:17px;font-weight:800">سفارش دستی</h2>
          <p style="color:var(--muted);font-size:13px;margin-top:4px">بارکد کامل یا ۴ رقم آخر بارکد را وارد کنید.</p>
        </div>
        <label class="field">نام سفارش
          <input id="mName" class="input" value="سفارش جدید">
        </label>
        <div id="mRows" style="display:grid;gap:10px">${mRowHTML()}</div>
        <div class="actions two">
          <button class="btn" data-action="add-row">${ICON.plus}<span>افزودن کالا</span></button>
          <button class="btn primary" data-action="save-manual">ساخت سفارش</button>
        </div>
      </section>`;
  }

  const mRowHTML = () => `
    <div class="mrow">
      <input class="input inp-bc" inputmode="numeric" placeholder="بارکد یا ۴ رقم آخر">
      <input class="input inp-qty" type="number" min="1" value="1" aria-label="تعداد">
      <input class="input inp-name" placeholder="نام کالا (اختیاری)">
      <div class="rm"><button class="btn small danger" data-action="rm-row">حذف</button></div>
    </div>`;

  /* ---------- رندر اصلی ---------- */
  function render() {
    const v = state.view;
    btnHome.hidden = v.name === 'home';
    const dark = currentTheme() === 'dark';
    btnTheme.innerHTML = dark ? ICON.sun : ICON.moon;
    btnTheme.setAttribute('aria-label', dark ? 'تم روشن' : 'تم تیره');
    let html;
    if (v.name === 'order') {
      const order = orderById(v.id);
      if (!order) { state.view = { name: 'home' }; return render(); }
      html = orderView(order);
    } else if (v.name === 'search') {
      html = searchView(v.q || '');
    } else if (v.name === 'help') {
      html = helpView();
    } else if (v.name === 'manual') {
      html = manualView();
    } else if (v.name === 'edit' && editor) {
      html = editor.view();
    } else {
      subtitle.textContent = 'مدیریت و برداشت سفارش';
      html = homeView();
    }
    const old = document.getElementById('mapWrap');
    const prev = old ? { top: old.scrollTop, left: old.scrollLeft } : null;
    app.innerHTML = html;
    if (state.full && !document.getElementById('mapWrap')) { // سفارش تمام شد یا نقشه‌ای نیست
      state.full = false;
      if (history.state && history.state.whFull) history.back();
    }
    document.body.classList.toggle('map-full', state.full);
    document.querySelectorAll('.tabbar [data-tab]').forEach((b) => b.classList.toggle('on', b.dataset.tab === (v.name === 'help' || v.name === 'edit' ? v.name : 'home')));
    afterRender(prev);
  }

  function afterRender(prev) {
    const wrap = document.getElementById('mapWrap');
    if (state.keepScroll) { // بعد از ثبت موقعیت با کلیک روی نقشه، جای اسکرول حفظ شود
      const k = state.keepScroll;
      state.keepScroll = null;
      if (wrap) { wrap.scrollTop = k.top; wrap.scrollLeft = k.left; }
      return;
    }
    if (!wrap) return;
    let pIdx = null;
    let key = '';
    if (state.view.name === 'order') {
      const order = orderById(state.view.id);
      const cur = order && currentItem(order);
      if (!cur) return;
      const primary = primaryOf(cur);
      pIdx = primary ? primary.i : null;
      key = `${order.id}|${cur.id}|${state.wh}|${pIdx}|${state.zoom}|${state.full}`;
    } else if (state.view.name === 'search') {
      pIdx = searchFocus();
      key = `s|${state.view.q}|${state.wh}|${pIdx}|${state.zoom}|${state.full}`;
    } else if (state.view.name === 'edit' && editor) {
      editor.after(wrap, prev);
      return;
    } else {
      return;
    }
    if (pIdx === null || pIdx === undefined) return;
    if (key === state.lastPinKey) { // همان قلم: جای قبلی نقشه حفظ شود
      if (prev) { wrap.scrollTop = prev.top; wrap.scrollLeft = prev.left; }
      return;
    }
    state.lastPinKey = key;
    // همین‌جا خوانده شود: تا فریم بعد ممکن است انبارِ در حال نمایش عوض شده باشد
    const c = cellAt(pIdx);
    const { W, H } = state.layout.geo;
    requestAnimationFrame(() => {
      const svg = wrap.querySelector('svg');
      if (!svg || !wrap.isConnected) return;
      const sw = svg.getBoundingClientRect().width;
      const sh = svg.getBoundingClientRect().height;
      const vw = W + 2 * MAP_PAD;
      const vh = H + DOOR_SPACE + 2 * MAP_PAD;
      wrap.scrollTop = Math.max(0, ((c.cy + MAP_PAD) / vh) * sh - wrap.clientHeight / 2);
      wrap.scrollLeft = Math.max(0, ((c.cx + MAP_PAD) / vw) * sw - wrap.clientWidth / 2);
    });
  }

  /* ---------- عملیات ---------- */
  function changeItem(order, item, patch) {
    Object.assign(item, patch);
    saveOrders();
  }

  function goNextAfter(order, item) {
    const n = nextPending(order, item.id);
    order.cursor = n ? n.id : null;
  }

  function confirmItem() {
    const order = orderById(state.view.id);
    const item = currentItem(order);
    if (!item) return;
    const picked = item.picked ?? item.need;
    changeItem(order, item, { picked, status: picked >= item.need ? 'done' : 'partial' });
    goNextAfter(order, item);
    saveOrders();
    toast(picked >= item.need ? 'برداشت ثبت شد' : `ثبت شد؛ ${fa(item.need - picked)} عدد کم است`);
    render();
  }

  function markMissing() {
    const order = orderById(state.view.id);
    const item = currentItem(order);
    if (!item) return;
    changeItem(order, item, { picked: 0, status: 'missing' });
    goNextAfter(order, item);
    saveOrders();
    toast('کالا پیدا نشد؛ به قلم بعدی رفتیم', 'error');
    render();
  }

  function reopenItem() {
    const order = orderById(state.view.id);
    const item = currentItem(order);
    if (!item) return;
    changeItem(order, item, { picked: null, status: 'pending' });
    order.cursor = item.id;
    saveOrders();
    render();
  }

  const readWB = async (file) => XLSX.read(await file.arrayBuffer(), { type: 'array', cellStyles: true });
  const isLayoutName = (name) => /layout|لیوت|لی‌اوت|لی اوت/i.test(name);

  async function handleFiles(files) {
    if (typeof XLSX === 'undefined') throw new Error('کتابخانه Excel بارگذاری نشده است. اتصال اینترنت را بررسی کنید.');
    if (state.importTarget === 'map') {
      const books = [];
      for (const f of files) books.push({ file: f, wb: await readWB(f) });
      const second = books.find((b) => isWh2Book(b.wb)) || null;
      const rest = books.filter((b) => b !== second);
      const layoutBook = rest.find((b) => isLayoutName(b.file.name)) || null;
      const barcodeBook = rest.find((b) => b !== layoutBook) || null;
      if (layoutBook && !barcodeBook) throw new Error('فایل بارکدها (نقشه اصلی) را هم انتخاب کنید.');
      const parsed = {};
      if (barcodeBook) {
        parsed[1] = parseLayout(barcodeBook.wb, barcodeBook.file.name, layoutBook ? layoutBook.wb : null, layoutBook ? layoutBook.file.name : null);
      }
      if (second) parsed[2] = parseWarehouse2(second.wb, second.file.name);
      const lost = Object.keys(parsed).filter((w) => state.layouts[w] && state.layouts[w].edited);
      if (lost.length && !confirm(`ویرایش‌های ${lost.map((w) => WH_NAMES[w]).join(' و ')} با ایمپورت اکسل از بین می‌رود. ادامه می‌دهید؟`)) return;
      Object.assign(state.layouts, parsed);
      store.write(KEY_LAYOUTS, state.layouts);
      state.mapError = '';
      state.lastPinKey = '';
      toast(`نقشه ایمپورت شد: ${Object.keys(parsed).map((w) => `${WH_NAMES[w]} با ${fa(parsed[w].stats.barcodes)} بارکد`).join('، ')}`);
      state.view = { name: 'home' };
    } else {
      const wb = await readWB(files[0]);
      const raw = parseOrder(wb);
      const name = files[0].name.replace(/\.(xlsx|xls)$/i, '');
      const order = buildOrder(name, raw);
      state.orders.unshift(order);
      saveOrders();
      state.view = { name: 'order', id: order.id };
      toast(`سفارش ساخته شد: ${fa(order.items.length)} قلم`);
    }
    render();
  }

  // نقشه‌ی ویرایش‌شده هرگز خودکار از اکسل بازنویسی نمی‌شود
  const needsLoad = (w) => {
    const L = state.layouts[w];
    return !L || (!L.edited && (!L.sections || !L.grid));
  };

  const fetchBook = async (url) => {
    const res = await fetch(url, { cache: 'no-cache' });
    if (!res.ok) throw new Error('HTTP ' + res.status);
    return XLSX.read(await res.arrayBuffer(), { type: 'array', cellStyles: true });
  };
  async function loadFromExcel(w) {
    if (w === '2') return parseWarehouse2(await fetchBook(WH2_URL), WH2_NAME);
    const wbP = await fetchBook(DEFAULT_MAP_URL);
    const wbL = await fetchBook(DEFAULT_LAYOUT_URL).catch(() => null);
    return parseLayout(wbP, DEFAULT_MAP_NAME, wbL, wbL ? DEFAULT_LAYOUT_NAME : null);
  }

  async function loadDefaultLayout() {
    if (typeof XLSX === 'undefined') {
      state.mapError = 'کتابخانه Excel بارگذاری نشده است. اتصال اینترنت را بررسی کنید.';
      return render();
    }
    for (const w of WH_IDS.filter(needsLoad)) {
      try { state.layouts[w] = await loadFromExcel(w); } catch (e) { /* انبار دیگر همچنان بارگذاری می‌شود */ }
    }
    if (hasMap()) store.write(KEY_LAYOUTS, state.layouts);
    state.mapError = hasMap() ? '' : 'نقشه پیش‌فرض باز نشد. برنامه را از طریق سرور محلی اجرا کنید یا با دکمه «ایمپورت نقشه» فایل‌ها را انتخاب کنید.';
    render();
  }

  function saveManual() {
    const name = (document.getElementById('mName').value || '').trim() || 'سفارش دستی';
    const rows = [...document.querySelectorAll('#mRows .mrow')];
    const items = [];
    for (const row of rows) {
      const barcode = normBarcode(row.querySelector('.inp-bc').value);
      if (!barcode) continue;
      const q = parseInt(toEn(row.querySelector('.inp-qty').value), 10);
      items.push({ barcode, name: row.querySelector('.inp-name').value.trim() || 'کالای بدون نام', need: q > 0 ? q : 1 });
    }
    if (!items.length) { toast('حداقل یک بارکد وارد کنید', 'error'); return; }
    const order = buildOrder(name, items);
    state.orders.unshift(order);
    saveOrders();
    state.view = { name: 'order', id: order.id };
    render();
  }

  /* ---------- رویدادها ---------- */
  document.addEventListener('click', (e) => {
    // کلیک روی نقشه = ثبت موقعیت من (نزدیک‌ترین خانه‌ی کد‌دار)
    const svgEl = e.target.closest ? e.target.closest('.map-svg') : null;
    if (svgEl && state.layout) {
      if (state.view.name === 'edit') { if (editor) editor.tap(e, svgEl); return; }
      const ctm = svgEl.getScreenCTM();
      if (ctm) {
        const pt = svgEl.createSVGPoint();
        pt.x = e.clientX;
        pt.y = e.clientY;
        const p = pt.matrixTransform(ctm.inverse());
        let best = -1;
        let bd = Infinity;
        state.layout.cells.forEach((c, i) => {
          if (!c.kind) return;
          const d = (c.cx - p.x) ** 2 + (c.cy - p.y) ** 2;
          if (d < bd) { bd = d; best = i; }
        });
        if (best >= 0) {
          const c = state.layout.cells[best];
          const near = bd <= (Math.max(c.w, c.h) * 1.5) ** 2;
          if (near) {
            const wrap = document.getElementById('mapWrap');
            state.keepScroll = wrap ? { top: wrap.scrollTop, left: wrap.scrollLeft } : null;
            setMe(state.wh, `${c.r}-${c.c}`);
            toast('موقعیت شما ثبت شد');
            render();
          }
        }
      }
      return;
    }

    const el = e.target.closest('[data-action]');
    if (!el) return;
    const a = el.dataset.action;
    if (a.startsWith('ed-')) { if (editor) editor.action(a, el); return; }
    switch (a) {
      case 'edit':
        state.view = { name: 'edit' };
        state.zoom = Math.max(state.zoom, 1);
        state.lastPinKey = '';
        window.scrollTo(0, 0);
        return render();
      case 'wh':
        state.wh = el.dataset.w;
        state.lastPinKey = '';
        if (state.view.name === 'search') state.view.focus = null;
        return render();
      case 'search-focus':
        state.view.focus = Number(el.dataset.i);
        state.lastPinKey = '';
        return render();
      case 'me-clear':
        (state.view.name === 'home' ? WH_IDS : [state.wh]).forEach((w) => setMe(w, null));
        state.lastPinKey = '';
        return render();
      case 'open':
        state.view = { name: 'order', id: el.dataset.id };
        state.lastPinKey = '';
        return render();
      case 'delete': {
        const o = orderById(el.dataset.id);
        if (o && confirm(`سفارش «${o.name}» حذف شود؟`)) {
          state.orders = state.orders.filter((x) => x.id !== o.id);
          saveOrders();
          toast('سفارش حذف شد');
          render();
        }
        return;
      }
      case 'theme':
        return toggleTheme();
      case 'home':
        state.view = { name: 'home' };
        return render();
      case 'help':
        state.view = { name: 'help' };
        window.scrollTo(0, 0);
        return render();
      case 'manual':
        state.view = { name: 'manual' };
        return render();
      case 'import-map':
        state.importTarget = 'map';
        fileInput.multiple = true;
        return fileInput.click();
      case 'import-order':
        state.importTarget = 'order';
        fileInput.multiple = false;
        return fileInput.click();
      case 'retry-default':
        return loadDefaultLayout();
      case 'confirm':
        return confirmItem();
      case 'missing':
        return markMissing();
      case 'reopen':
        return reopenItem();
      case 'focus': {
        const order = orderById(state.view.id);
        if (order) { order.cursor = el.dataset.id; state.lastPinKey = ''; }
        return render();
      }
      case 'step': {
        const order = orderById(state.view.id);
        const item = currentItem(order);
        if (!item) return;
        const cur = item.picked ?? item.need;
        changeItem(order, item, { picked: Math.max(0, cur + Number(el.dataset.d)) });
        return render();
      }
      case 'set-loc': {
        const order = orderById(state.view.id);
        const item = currentItem(order);
        if (!item) return;
        changeItem(order, item, { loc: Number(el.dataset.i) });
        state.lastPinKey = '';
        return render();
      }
      case 'full':
        return setFull(!state.full);
      case 'full-zoom': {
        const wrap = document.getElementById('mapWrap');
        const had = textVisible();
        zoomTo(state.fullScale * Number(el.dataset.f), wrap.clientWidth / 2, wrap.clientHeight / 2);
        return refreshLabels(had);
      }
      case 'zoom':
        state.zoom = (state.zoom + 1) % ZOOMS.length;
        state.lastPinKey = '';
        return render();
      case 'review-all': {
        const order = orderById(state.view.id);
        if (order) { order.cursor = order.items[0].id; state.lastPinKey = ''; }
        return render();
      }
      case 'add-row':
        document.getElementById('mRows').insertAdjacentHTML('beforeend', mRowHTML());
        return;
      case 'rm-row': {
        const rows = document.querySelectorAll('#mRows .mrow');
        if (rows.length > 1) el.closest('.mrow').remove();
        return;
      }
      case 'save-manual':
        return saveManual();
      default:
        return;
    }
  });

  document.addEventListener('keydown', (e) => {
    if ((e.key === 'Enter' || e.key === ' ') && e.target.matches('[role="button"][data-action]')) {
      e.preventDefault();
      e.target.click();
    }
  });

  window.addEventListener('popstate', () => {
    if (!state.full) return;
    state.full = false;
    state.lastPinKey = '';
    render();
  });

  // بزرگ‌نمایی با دو انگشت در حالت تمام‌صفحه (فقط خود نقشه، نه کل صفحه)
  let pinch = null;
  const spread = (t) => Math.hypot(t[0].clientX - t[1].clientX, t[0].clientY - t[1].clientY);
  document.addEventListener('touchstart', (e) => {
    if (state.full && e.touches.length === 2 && e.target.closest('#mapWrap')) {
      pinch = { dist: spread(e.touches), scale: state.fullScale, hadText: textVisible() };
    }
  }, { passive: true });
  document.addEventListener('touchmove', (e) => {
    if (!pinch || e.touches.length !== 2) return;
    e.preventDefault();
    const box = document.getElementById('mapWrap').getBoundingClientRect();
    zoomTo(pinch.scale * spread(e.touches) / pinch.dist,
      (e.touches[0].clientX + e.touches[1].clientX) / 2 - box.left,
      (e.touches[0].clientY + e.touches[1].clientY) / 2 - box.top);
  }, { passive: false });
  const endPinch = (e) => {
    if (!pinch || e.touches.length >= 2) return;
    const { hadText } = pinch;
    pinch = null;
    // اگر هنوز انگشتی روی صفحه است، رسم دوباره حرکت را قطع می‌کند
    if (e.touches.length === 0) refreshLabels(hadText);
  };
  document.addEventListener('touchend', endPinch, { passive: true });
  document.addEventListener('touchcancel', endPinch, { passive: true });

  document.addEventListener('submit', (e) => {
    if (e.target.id !== 'searchForm') return;
    e.preventDefault();
    const q = (document.getElementById('qInput').value || '').trim();
    if (!q) return;
    state.view = { name: 'search', q };
    state.lastPinKey = '';
    render();
  });

  fileInput.addEventListener('change', async () => {
    const files = [...(fileInput.files || [])];
    fileInput.value = '';
    if (!files.length) return;
    try { await handleFiles(files); }
    catch (err) { toast(err.message || 'خطا در خواندن فایل', 'error'); }
  });

  /* ---------- شروع ---------- */
  const editor = window.createEditor ? window.createEditor({
    state, store, render, toast, esc, fa, toEn, normFa, normBarcode, mapSVG, posText, whTabs, loadFromExcel,
    WH_IDS, WH_NAMES, KEY_LAYOUTS,
    zoomScale: () => ZOOMS[state.zoom],
    zoomLabel: () => ZOOM_LABEL[state.zoom],
    setSubtitle: (t) => { subtitle.textContent = t; }
  }) : null;
  render();
  (WH_IDS.some(needsLoad) ? loadDefaultLayout() : Promise.resolve())
    .then(() => editor && editor.checkPublished());
})();
