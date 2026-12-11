/* =====================================================================
   ویرایش انبار: جابه‌جایی، تغییر ابعاد، افزودن و حذف کالا روی نقشه
   تغییرات روی همین گوشی ذخیره می‌شود؛ برای رسیدن به بقیه، فایل تغییرات
   (warehouse-edits.json) در پوشه‌ی data گذاشته می‌شود.
   ===================================================================== */
window.createEditor = (ctx) => {
  'use strict';

  const { state, store, render, toast, esc, fa, toEn, normFa, normBarcode, mapSVG, WH_IDS, WH_NAMES } = ctx;

  const KEY_PUBLISHED = 'wh.published.v1';
  const KEY_PIN = 'wh.pin';
  const FILE_NAME = 'warehouse-edits.json';
  const FILE_URL = 'data/' + FILE_NAME;
  const MAX_UNDO = 40;

  const ed = { sel: null, wh: null, placing: false, unlocked: false, drag: null, skipClick: false, key: '' };
  const undo = { 1: [], 2: [] };

  const layout = () => state.layout;

  /* ---------- شبکه‌ی نقشه ---------- */
  // xs/ys لبه‌ی پیکسلی خانه‌ها؛ xm/ym متر (انبار ۱) یا ستون/ردیف (انبار ۲)، و null یعنی بیرون از فضای چیدن
  const nearest = (edges, v) => edges.reduce((best, e, k) => (Math.abs(e - v) < Math.abs(edges[best] - v) ? k : best), 0);
  const slotAt = (edges, v) => {
    for (let k = edges.length - 2; k >= 0; k--) if (v >= edges[k]) return k;
    return 0;
  };
  function rectOf(c) {
    const g = layout().grid;
    const gc = nearest(g.xs, c.x0);
    const gr = nearest(g.ys, c.y0);
    return { gc, gr, cs: Math.max(1, nearest(g.xs, c.x0 + c.w) - gc), rs: Math.max(1, nearest(g.ys, c.y0 + c.h) - gr) };
  }
  const pxOf = (r) => {
    const g = layout().grid;
    const x0 = g.xs[r.gc];
    const y0 = g.ys[r.gr];
    return { x0, y0, w: g.xs[r.gc + r.cs] - x0, h: g.ys[r.gr + r.rs] - y0 };
  };

  /** آیا مستطیل داخل فضای چیدن است و روی چیز دیگری نمی‌افتد؟ */
  function fits(r, self) {
    const g = layout().grid;
    if (r.gc < 0 || r.gr < 0 || r.cs < 1 || r.rs < 1) return false;
    if (r.gc + r.cs >= g.xs.length || r.gr + r.rs >= g.ys.length) return false;
    for (let k = r.gc; k < r.gc + r.cs; k++) if (g.xm[k] === null) return false;
    for (let k = r.gr; k < r.gr + r.rs; k++) if (g.ym[k] === null) return false;
    const a = pxOf(r);
    return !layout().cells.some((c, i) => i !== self && c.kind
      && a.x0 < c.x0 + c.w - 0.5 && c.x0 < a.x0 + a.w - 0.5
      && a.y0 < c.y0 + c.h - 0.5 && c.y0 < a.y0 + a.h - 0.5);
  }

  /** محل خانه را عوض می‌کند و متر، ردیف/ستون، بخش و رنگ را از نو حساب می‌کند */
  function place(c, r) {
    const L = layout();
    const g = L.grid;
    Object.assign(c, pxOf(r));
    c.cx = c.x0 + c.w / 2;
    c.cy = c.y0 + c.h / 2;
    c.r = g.r0 + r.gr;
    c.c = g.c0 + r.gc;
    c.x = g.xm[r.gc];
    c.y = L.type === 'grid' ? g.ym[r.gr + r.rs - 1] : g.ym[r.gr];
    const probe = L.type === 'grid' ? c.y0 + 1 : c.cy;
    const sec = (L.sections || []).find((z) => probe >= z.y0 && probe < z.y0 + z.h);
    c.color = sec ? sec.color : '';
    c.section = sec ? sec.name : '';
  }

  /* ---------- ذخیره و برگرداندن ---------- */
  function reindex(L) {
    L.index = {};
    L.cells.forEach((c, i) => (c.codes || []).forEach((k) => (L.index[k] ||= []).push(i)));
    if (L.type !== 'grid') {
      const o = L.cells.findIndex((c) => /اداری/.test(normFa([c.label, ...(c.labels || [])].join(' '))));
      L.office = o >= 0 ? o : null;
    }
    L.stats = {
      barcodes: Object.keys(L.index).length,
      locations: L.cells.filter((c) => c.codes.length).length,
      codes: L.cells.filter((c) => c.codes.length && c.label).length
    };
  }

  const save = () => {
    if (!store.write(ctx.KEY_LAYOUTS, state.layouts)) toast('حافظه‌ی گوشی پر است؛ تغییر ذخیره نشد', 'error');
  };

  function remember() {
    const stack = undo[state.wh];
    stack.push(JSON.stringify(layout().cells));
    if (stack.length > MAX_UNDO) stack.shift();
  }

  function commit() {
    const L = layout();
    reindex(L);
    Object.assign(L, { edited: true, share: true, dirty: true, savedAt: Date.now() });
    save();
  }

  function stepBack() {
    const snap = undo[state.wh].pop();
    if (!snap) return;
    layout().cells = JSON.parse(snap);
    ed.sel = null;
    commit();
    render();
  }

  /* ---------- کارهای روی خانه‌ی انتخاب‌شده ---------- */
  function change(next) {
    const c = layout().cells[ed.sel];
    if (!fits(next, ed.sel)) { toast('آنجا جا نیست', 'error'); return false; }
    remember();
    place(c, next);
    commit();
    return true;
  }

  function addAt(p) {
    const L = layout();
    const g = L.grid;
    const gc = slotAt(g.xs, p.x);
    const gr = slotAt(g.ys, p.y);
    const sizes = L.type === 'grid' ? [[1, 2], [1, 1]] : [[2, 2], [1, 2], [2, 1], [1, 1]];
    let rect = null;
    for (const [cs, rs] of sizes) {
      // خانه‌ای که زده شده می‌تواند هر گوشه‌ی کالای جدید باشد
      for (const [dc, dr] of [[0, 0], [cs - 1, 0], [0, rs - 1], [cs - 1, rs - 1]]) {
        const r = { gc: gc - dc, gr: gr - dr, cs, rs };
        if (fits(r, -1)) { rect = r; break; }
      }
      if (rect) break;
    }
    if (!rect) { toast('اینجا خالی نیست؛ جای دیگری بزنید', 'error'); return; }
    remember();
    const cell = { fill: '', kind: 'pallet', text: '', label: '', name: '', codes: [], labels: [] };
    place(cell, rect);
    L.cells.push(cell);
    ed.sel = L.cells.length - 1;
    ed.placing = false;
    commit();
    render();
    toast('کالا اضافه شد؛ بارکد و نام را پر کنید');
  }

  function setField(field, value) {
    const c = layout().cells[ed.sel];
    if (!c) return;
    remember();
    if (field === 'label') c.label = value.trim();
    if (field === 'name') {
      c.name = value.trim();
      c.labels = c.name ? [c.name] : [];
    }
    if (field === 'codes') {
      c.codes = [...new Set(value.split(/[\n,،]+/).map((v) => normBarcode(v)).filter(Boolean))];
      if (c.codes.length && c.kind === 'zone') c.kind = 'pallet';
    }
    commit();
    redraw();
    const status = document.getElementById('edStatus');
    if (status) status.textContent = statusText();
    const btn = document.querySelector('[data-action="ed-undo"]');
    if (btn) btn.disabled = false;
  }

  /* ---------- نمایش ---------- */
  const statusText = () => (WH_IDS.some((w) => state.layouts[w] && state.layouts[w].dirty)
    ? 'تغییراتی دارید که فقط روی این گوشی است. برای دیدن بقیه، فایل تغییرات را دانلود و منتشر کنید.'
    : 'تغییر منتشرنشده‌ای ندارید.');

  function panel() {
    const c = layout().cells[ed.sel];
    if (!c) {
      return `<p class="hint">${ed.placing ? 'روی یک جای خالی نقشه بزنید تا کالای جدید آنجا گذاشته شود.' : 'روی یک پالت بزنید تا انتخاب شود. بعد آن را بکشید، یا از گوشه‌ی گرد اندازه‌اش را تغییر دهید.'}</p>`;
    }
    const r = rectOf(c);
    const barcodeText = (c.codes || []).join('\n');
    return `
      <article class="card ed-panel">
        <div class="ed-head">
          <b>${esc(c.label || c.name || (c.codes && c.codes[0]) || 'بدون نام')}</b>
          <small>${esc(ctx.posText(c, state.wh).join(' · '))}</small>
        </div>
        <div class="ed-controls">
          <div class="ed-arrows" dir="ltr">
            <button type="button" data-action="ed-move" data-dc="0" data-dr="-1" class="up" aria-label="بالا">▲</button>
            <button type="button" data-action="ed-move" data-dc="-1" data-dr="0" class="left" aria-label="چپ">◀</button>
            <button type="button" data-action="ed-move" data-dc="1" data-dr="0" class="right" aria-label="راست">▶</button>
            <button type="button" data-action="ed-move" data-dc="0" data-dr="1" class="down" aria-label="پایین">▼</button>
          </div>
          <div class="ed-sizes">
            <div><span>عرض</span><button type="button" data-action="ed-size" data-dc="-1" data-dr="0" aria-label="عرض کمتر">−</button><output>${fa(r.cs)}</output><button type="button" data-action="ed-size" data-dc="1" data-dr="0" aria-label="عرض بیشتر">+</button></div>
            <div><span>طول</span><button type="button" data-action="ed-size" data-dc="0" data-dr="-1" aria-label="طول کمتر">−</button><output>${fa(r.rs)}</output><button type="button" data-action="ed-size" data-dc="0" data-dr="1" aria-label="طول بیشتر">+</button></div>
          </div>
        </div>
        <label class="field">کد روی کارتن<input class="input" data-edit="label" value="${esc(c.label || '')}" autocomplete="off"></label>
        <label class="field">نام کالا<input class="input" data-edit="name" value="${esc(c.name || (c.labels || [])[0] || '')}" autocomplete="off"></label>
        <label class="field">بارکد (هر خط یک بارکد؛ ۴ رقم آخر هم کافی است)<textarea class="input" data-edit="codes" rows="2" inputmode="numeric" dir="ltr">${esc(barcodeText)}</textarea></label>
        <button type="button" class="btn danger" data-action="ed-delete">حذف از نقشه</button>
      </article>`;
  }

  function view() {
    ctx.setSubtitle('ویرایش انبار');
    if (store.read(KEY_PIN, null) && !ed.unlocked) {
      return `
        <article class="card ed-lock">
          <h2>ویرایش انبار قفل است</h2>
          <label class="field">رمز ویرایش<input class="input" id="edPin" type="password" dir="ltr" autocomplete="off" autocapitalize="off" spellcheck="false"></label>
          <button type="button" class="btn primary" data-action="ed-unlock">ورود</button>
        </article>`;
    }
    if (!state.layout) state.wh = WH_IDS.find((w) => state.layouts[w]) || state.wh;
    const L = state.layout;
    if (!L || !L.grid) return '<div class="card empty">نقشه بارگذاری نشده است.</div>';
    if (ed.wh !== state.wh) { ed.wh = state.wh; ed.sel = null; ed.placing = false; }
    if (!L.cells[ed.sel]) ed.sel = null;
    return `
      ${ctx.whTabs()}
      <article class="card map-card">
        <div class="map-tools">
          <h3>${WH_NAMES[state.wh]}</h3>
          <button type="button" class="btn small ghost" data-action="zoom">بزرگ‌نمایی ${ctx.zoomLabel()}</button>
        </div>
        <div class="ed-bar">
          <button type="button" class="btn small ${ed.placing ? 'primary' : ''}" data-action="ed-add">${ed.placing ? 'انصراف' : '+ کالای جدید'}</button>
          <button type="button" class="btn small" data-action="ed-undo" ${undo[state.wh].length ? '' : 'disabled'}>↶ برگرداندن</button>
        </div>
        <div class="map-wrap ed-wrap" id="mapWrap"><div class="map-inner" style="width:${ctx.zoomScale() * 100}%">${mapSVG(null, new Set(), { sel: ed.sel })}</div></div>
      </article>
      ${panel()}
      <article class="card ed-publish">
        <h3>انتشار و تنظیمات</h3>
        <p class="hint" id="edStatus">${statusText()}</p>
        <button type="button" class="btn primary" data-action="ed-export">دانلود فایل تغییرات</button>
        <button type="button" class="btn" data-action="ed-import">باز کردن فایل تغییرات</button>
        <button type="button" class="btn" data-action="ed-pin">${store.read(KEY_PIN, null) ? 'تغییر یا حذف رمز ویرایش' : 'گذاشتن رمز ویرایش'}</button>
        <button type="button" class="btn danger" data-action="ed-reset">بازگشت ${WH_NAMES[state.wh]} به نقشه‌ی اکسل</button>
      </article>`;
  }

  /** دایره‌ی تغییر اندازه روی صفحه همیشه هم‌اندازه دیده شود */
  const pxPerUnit = (svg) => svg.getBoundingClientRect().width / svg.viewBox.baseVal.width;
  function sizeHandle() {
    const svg = document.querySelector('#mapWrap svg');
    const handle = document.getElementById('edHandle');
    if (svg && handle) handle.setAttribute('r', (11 / pxPerUnit(svg)).toFixed(1));
  }

  function redraw() {
    const inner = document.querySelector('#mapWrap .map-inner');
    if (!inner) return;
    inner.innerHTML = mapSVG(null, new Set(), { sel: ed.sel });
    sizeHandle();
  }

  function after(wrap, prev) {
    const key = `${state.wh}|${state.zoom}`;
    sizeHandle();
    if (key === ed.key && prev) {
      wrap.scrollTop = prev.top;
      wrap.scrollLeft = prev.left;
      return;
    }
    ed.key = key;
    const c = layout().cells[ed.sel];
    const svg = wrap.querySelector('svg');
    const k = pxPerUnit(svg);
    const box = svg.viewBox.baseVal;
    wrap.scrollTop = c ? (c.cy - box.y) * k - wrap.clientHeight / 2 : wrap.scrollHeight; // بدون انتخاب: از ورودی
    wrap.scrollLeft = c ? (c.cx - box.x) * k - wrap.clientWidth / 2 : wrap.scrollWidth;
  }

  /* ---------- لمس و کشیدن ---------- */
  function pointIn(svg, e) {
    const pt = svg.createSVGPoint();
    pt.x = e.clientX;
    pt.y = e.clientY;
    return pt.matrixTransform(svg.getScreenCTM().inverse());
  }

  /** اگر انگشت روی دستگیره یا خود خانه‌ی انتخاب‌شده است، نوع کشیدن را برمی‌گرداند */
  function grab(e, point) {
    if (state.view.name !== 'edit' || ed.placing || ed.sel === null) return null;
    const svg = e.target.closest ? e.target.closest('.map-svg') : null;
    const c = svg && layout().cells[ed.sel];
    if (!c) return null;
    const p = pointIn(svg, point);
    const reach = 20 / pxPerUnit(svg);
    if (Math.hypot(p.x - (c.x0 + c.w), p.y - (c.y0 + c.h)) <= reach) return { svg, p, mode: 'size' };
    if (p.x >= c.x0 && p.x <= c.x0 + c.w && p.y >= c.y0 && p.y <= c.y0 + c.h) return { svg, p, mode: 'move' };
    return null;
  }

  // روی خانه‌ی انتخاب‌شده، صفحه اسکرول نشود
  document.addEventListener('touchstart', (e) => {
    if (e.touches.length === 1 && grab(e, e.touches[0])) e.preventDefault();
  }, { passive: false });

  document.addEventListener('pointerdown', (e) => {
    ed.skipClick = false;
    const hit = grab(e, e);
    if (!hit) return;
    e.preventDefault();
    if (document.activeElement) document.activeElement.blur(); // متن نیمه‌تمام ذخیره شود
    const svg = document.querySelector('#mapWrap svg');
    const start = rectOf(layout().cells[ed.sel]);
    ed.drag = { svg, mode: hit.mode, from: pointIn(svg, e), start, next: start, x: e.clientX, y: e.clientY, moved: false };
  });

  document.addEventListener('pointermove', (e) => {
    const d = ed.drag;
    if (!d) return;
    if (!d.moved && Math.hypot(e.clientX - d.x, e.clientY - d.y) < 6) return;
    d.moved = true;
    const g = layout().grid;
    const p = pointIn(d.svg, e);
    const dx = p.x - d.from.x;
    const dy = p.y - d.from.y;
    const s = d.start;
    d.next = d.mode === 'move'
      ? { ...s, gc: nearest(g.xs, g.xs[s.gc] + dx), gr: nearest(g.ys, g.ys[s.gr] + dy) }
      : { ...s, cs: Math.max(1, nearest(g.xs, g.xs[s.gc + s.cs] + dx) - s.gc), rs: Math.max(1, nearest(g.ys, g.ys[s.gr + s.rs] + dy) - s.gr) };
    if (d.next.gc + d.next.cs >= g.xs.length || d.next.gr + d.next.rs >= g.ys.length) return;
    const r = pxOf(d.next);
    const box = d.svg.querySelector('#edSel');
    box.setAttribute('x', r.x0);
    box.setAttribute('y', r.y0);
    box.setAttribute('width', r.w);
    box.setAttribute('height', r.h);
    box.classList.toggle('bad', !fits(d.next, ed.sel));
    const handle = d.svg.querySelector('#edHandle');
    handle.setAttribute('cx', r.x0 + r.w);
    handle.setAttribute('cy', r.y0 + r.h);
  });

  const drop = (cancelled) => {
    const d = ed.drag;
    if (!d) return;
    ed.drag = null;
    if (!d.moved) return;
    ed.skipClick = true;
    const same = ['gc', 'gr', 'cs', 'rs'].every((k) => d.next[k] === d.start[k]);
    if (cancelled || same || !change(d.next)) redraw();
    else render();
  };
  document.addEventListener('pointerup', () => drop(false));
  document.addEventListener('pointercancel', () => drop(true));

  /** ضربه روی نقشه: انتخاب خانه یا گذاشتن کالای جدید */
  function tap(e, svg) {
    if (ed.skipClick) { ed.skipClick = false; return; }
    const p = pointIn(svg, e);
    if (ed.placing) return addAt(p);
    let found = null;
    layout().cells.forEach((c, i) => {
      if (c.kind && p.x >= c.x0 && p.x <= c.x0 + c.w && p.y >= c.y0 && p.y <= c.y0 + c.h) found = i;
    });
    if (found === ed.sel) return;
    ed.sel = found;
    render();
  }

  document.addEventListener('change', (e) => {
    const field = e.target.dataset && e.target.dataset.edit;
    if (field && state.view.name === 'edit') setField(field, toEn(e.target.value));
  });

  /* ---------- فایل تغییرات ---------- */
  function exportFile() {
    const layouts = {};
    WH_IDS.forEach((w) => {
      const L = state.layouts[w];
      if (L && L.share) layouts[w] = { ...L, dirty: false };
    });
    if (!Object.keys(layouts).length) { toast('هنوز تغییری ندادید', 'error'); return; }
    const version = Date.now();
    const url = URL.createObjectURL(new Blob([JSON.stringify({ app: 'wh-picker', version, layouts })], { type: 'application/json' }));
    const a = document.createElement('a');
    a.href = url;
    a.download = FILE_NAME;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 5000);
    Object.keys(layouts).forEach((w) => { state.layouts[w].dirty = false; });
    save();
    store.write(KEY_PUBLISHED, version);
    render();
    toast('فایل دانلود شد؛ آن را در پوشه‌ی data بگذارید');
  }

  const validFile = (data) => data && data.app === 'wh-picker' && data.layouts
    && Object.values(data.layouts).every((L) => L && L.grid && L.geo && L.stats && L.index && Array.isArray(L.cells));

  function apply(data) {
    Object.entries(data.layouts).forEach(([w, L]) => {
      if (!WH_IDS.includes(w)) return;
      state.layouts[w] = { ...L, dirty: false };
      undo[w] = [];
    });
    ed.sel = null;
    ed.key = '';
    state.lastPinKey = '';
    save();
    store.write(KEY_PUBLISHED, data.version);
    render();
  }

  const hasDirty = () => WH_IDS.some((w) => state.layouts[w] && state.layouts[w].dirty);

  function importFile() {
    const input = document.createElement('input');
    input.type = 'file';
    input.accept = '.json,application/json';
    input.onchange = async () => {
      try {
        const data = JSON.parse(await input.files[0].text());
        if (!validFile(data)) throw new Error('bad');
        if (hasDirty() && !confirm('تغییرات منتشرنشده‌ی این گوشی با فایل جایگزین شود؟')) return;
        apply(data);
        toast('فایل تغییرات اعمال شد');
      } catch (err) { toast('این فایل تغییرات انبار نیست', 'error'); }
    };
    input.click();
  }

  /** اگر نسخه‌ی تازه‌تری از تغییرات کنار برنامه منتشر شده، اعمالش کن */
  async function checkPublished() {
    let data;
    try {
      const res = await fetch(FILE_URL, { cache: 'no-cache' });
      if (!res.ok) return;
      data = await res.json();
    } catch (e) { return; }
    if (!validFile(data) || !(data.version > store.read(KEY_PUBLISHED, 0))) return;
    if (hasDirty() && !confirm('نقشه‌ی جدیدی منتشر شده است. تغییرات منتشرنشده‌ی این گوشی با آن جایگزین شود؟')) {
      store.write(KEY_PUBLISHED, data.version);
      return;
    }
    apply(data);
    toast('نقشه‌ی انبار به‌روز شد');
  }

  /* ---------- دکمه‌ها ---------- */
  function action(a, el) {
    if (a === 'ed-unlock') {
      // بزرگی و کوچکی حروف مهم نیست: کیبورد گوشی گاهی حرف اول را خودش بزرگ می‌کند
      const same = (v) => normFa(v).toLowerCase();
      if (same(document.getElementById('edPin').value) === same(store.read(KEY_PIN, ''))) { ed.unlocked = true; render(); }
      else toast('رمز درست نیست', 'error');
    } else if (a === 'ed-add') {
      ed.placing = !ed.placing;
      ed.sel = null;
      render();
    } else if (a === 'ed-undo') {
      stepBack();
    } else if (a === 'ed-move' || a === 'ed-size') {
      const r = rectOf(layout().cells[ed.sel]);
      const dc = Number(el.dataset.dc);
      const dr = Number(el.dataset.dr);
      const next = a === 'ed-move' ? { ...r, gc: r.gc + dc, gr: r.gr + dr } : { ...r, cs: r.cs + dc, rs: r.rs + dr };
      if (next.cs >= 1 && next.rs >= 1 && change(next)) render();
    } else if (a === 'ed-delete') {
      const c = layout().cells[ed.sel];
      if (!confirm(`«${c.label || c.name || c.codes[0] || 'این خانه'}» از نقشه حذف شود؟`)) return;
      remember();
      layout().cells.splice(ed.sel, 1);
      ed.sel = null;
      commit();
      render();
      toast('حذف شد؛ با «برگرداندن» برمی‌گردد');
    } else if (a === 'ed-export') {
      exportFile();
    } else if (a === 'ed-import') {
      importFile();
    } else if (a === 'ed-pin') {
      const next = prompt('رمز جدید ویرایش (برای حذف رمز خالی بگذارید):', '');
      if (next === null) return;
      const pin = toEn(next).trim();
      store.write(KEY_PIN, pin || null);
      ed.unlocked = true;
      render();
      toast(pin ? 'رمز ثبت شد' : 'رمز حذف شد');
    } else if (a === 'ed-reset') {
      const w = state.wh;
      if (!confirm(`همه‌ی تغییرات ${WH_NAMES[w]} پاک شود و نقشه‌ی اکسل برگردد؟`)) return;
      ctx.loadFromExcel(w).then((L) => {
        state.layouts[w] = { ...L, share: true, dirty: true };
        undo[w] = [];
        ed.sel = null;
        save();
        render();
        toast('نقشه‌ی اکسل برگشت');
      }).catch(() => toast('فایل اکسل نقشه باز نشد؛ تغییری انجام نشد', 'error'));
    }
  }

  return { view, after, tap, action, checkPublished };
};
