/* ============================================================
   image-to-pdf.js - Image to PDF (runs fully in the browser)
   Quality: JPEG and PNG photos are put into the PDF as they are
   (the same bytes), so nothing is re-compressed = no quality loss.
   Other types (WebP, GIF, BMP, AVIF, HEIC...) are converted to PNG
   (lossless) first.
   ============================================================ */
(function () {
  'use strict';
  const { $, toast, tick, safeName, download, hideAgain, need, wireDrop, setProgress } = Tool;

  const SIZES = { a4: [595.28, 841.89], letter: [612, 792] };
  const MARGINS = { none: 0, small: 24, big: 56 };
  const FIT_LONG_SIDE = 842;
  const opts = { orient: 'portrait', size: 'a4', margin: 'none', merge: true };
  const grid = $('grid'), layout = $('toolLayout'), convertBtn = $('convertBtn'), progressBox = $('progressBox');
  let items = [], nextId = 1, sortDir = 1, busy = false;

  /* ---------- reading images ---------- */
  async function loadBitmap(file) {
    try { return await createImageBitmap(file, { imageOrientation: 'from-image' }); } catch (e) { }
    try { return await createImageBitmap(file); } catch (e) { }
    return await new Promise((res, rej) => {
      const url = URL.createObjectURL(file), img = new Image();
      img.onload = () => { img.close = () => URL.revokeObjectURL(url); res(img); };
      img.onerror = () => { URL.revokeObjectURL(url); rej(new Error('decode')); };
      img.src = url;
    });
  }
  const bw = b => b.width || b.naturalWidth, bh = b => b.height || b.naturalHeight;

  function drawRotated(bmp, rot, s, white) {
    const sw = bw(bmp), sh = bh(bmp), odd = rot % 2 === 1;
    const c = document.createElement('canvas');
    c.width = Math.max(1, Math.round((odd ? sh : sw) * s));
    c.height = Math.max(1, Math.round((odd ? sw : sh) * s));
    const x = c.getContext('2d');
    if (white) { x.fillStyle = '#fff'; x.fillRect(0, 0, c.width, c.height); }
    x.translate(c.width / 2, c.height / 2);
    x.rotate(rot * Math.PI / 2);
    x.drawImage(bmp, -sw * s / 2, -sh * s / 2, sw * s, sh * s);
    return c;
  }

  /* EXIF orientation of a JPEG (1..8), 1 when there is none */
  function exifOrientation(u8) {
    if (u8[0] !== 0xFF || u8[1] !== 0xD8) return 1;
    let p = 2;
    while (p + 4 < u8.length && p < 70000) {
      if (u8[p] !== 0xFF) break;
      const m = u8[p + 1], len = (u8[p + 2] << 8) | u8[p + 3];
      if (m === 0xE1 && u8[p + 4] === 0x45 && u8[p + 5] === 0x78) {           // "Ex"if
        const t = p + 10, le = u8[t] === 0x49;
        const r16 = o => le ? u8[t + o] | (u8[t + o + 1] << 8) : (u8[t + o] << 8) | u8[t + o + 1];
        const r32 = o => le ? (u8[t + o] | (u8[t + o + 1] << 8) | (u8[t + o + 2] << 16) | (u8[t + o + 3] << 24)) : ((u8[t + o] << 24) | (u8[t + o + 1] << 16) | (u8[t + o + 2] << 8) | u8[t + o + 3]);
        const ifd = r32(4), n = r16(ifd);
        for (let i = 0; i < n; i++) { const e = ifd + 2 + i * 12; if (r16(e) === 0x0112) return r16(e + 8) || 1; }
        return 1;
      }
      p += 2 + len;
    }
    return 1;
  }
  const EXIF_ROT = { 1: 0, 3: 2, 6: 1, 8: 3 };        // quarter turns clockwise. 2,4,5,7 are mirrored -> PNG route

  const isHeic = f => /image\/hei[cf]/i.test(f.type) || /\.(heic|heif)$/i.test(f.name);

  async function prepareFile(f) {
    if (!isHeic(f)) return f;
    await need('heic');
    const out = await heic2any({ blob: f, toType: 'image/png' });
    const blob = Array.isArray(out) ? out[0] : out;
    return new File([blob], f.name.replace(/\.[^.]+$/, '') + '.png', { type: 'image/png' });
  }

  /* ---------- adding photos ---------- */
  async function addFiles(list) {
    const files = list.filter(f => f.type.startsWith('image/') || /\.(jpe?g|png|webp|gif|bmp|avif|svg|heic|heif|tiff?|ico)$/i.test(f.name));
    if (!files.length) { toast('Please choose image files (JPG, PNG, WebP, HEIC...).', true); return; }
    hideAgain();
    layout.dataset.state = 'ready'; document.body.classList.add('has-files');
    $('workspace').hidden = false; $('optionsPanel').hidden = false;
    let failed = 0, next = 0;
    const slots = new Array(files.length);
    async function worker() {
      while (next < files.length) {
        const i = next++;
        try {
          const f = await prepareFile(files[i]);
          const bmp = await loadBitmap(f);
          const w = bw(bmp), h = bh(bmp);
          const base = drawRotated(bmp, 0, Math.min(1, 480 / Math.max(w, h)), true);
          if (bmp.close) bmp.close();
          slots[i] = makeItem(f, w, h, base);
        } catch (e) { console.warn(e); failed++; }
        await tick();
      }
    }
    await Promise.all([worker(), worker(), worker()]);      // 3 photos at a time
    slots.forEach(it => it && items.push(it));
    render();
    if (failed) toast(failed + ' file(s) could not be read.', true);
    if (!items.length) reset();
  }
  function reset() { layout.dataset.state = 'empty'; document.body.classList.remove('has-files'); $('workspace').hidden = true; $('optionsPanel').hidden = true; }

  const addTile = document.createElement('li');
  addTile.className = 'thumb add-tile'; addTile.setAttribute('role', 'button'); addTile.tabIndex = 0;
  addTile.innerHTML = '<div class="stage"><span class="plus"><i class="bi bi-plus-lg"></i></span><span>Add more photos</span></div>';
  addTile.addEventListener('click', () => $('fileInput').click());
  addTile.addEventListener('keydown', e => { if (e.key === 'Enter') $('fileInput').click(); });

  function makeItem(file, w, h, base) {
    const it = { id: nextId++, file, name: file.name, w, h, rot: 0, base, selected: false };
    const li = document.createElement('li');
    li.className = 'thumb pop'; li.dataset.id = it.id;
    li.innerHTML =
      '<button type="button" class="t-check" aria-label="Select photo"><i class="bi bi-check-lg"></i></button>' +
      '<div class="t-tools">' +
      '<button type="button" data-act="view" title="View big"><i class="bi bi-arrows-fullscreen"></i></button>' +
      '<button type="button" data-act="rot" title="Rotate"><i class="bi bi-arrow-clockwise"></i></button>' +
      '<button type="button" data-act="del" class="del" title="Remove"><i class="bi bi-x-lg"></i></button></div>' +
      '<div class="stage"><div class="page-preview"></div></div><span class="t-num"></span><div class="t-name"></div>';
    li.querySelector('.t-name').textContent = file.name; li.querySelector('.t-name').title = file.name;
    it.el = li; it.page = li.querySelector('.page-preview');
    paintCanvas(it);
    li.addEventListener('animationend', () => li.classList.remove('pop'), { once: true });
    return it;
  }
  const paintCanvas = it => it.page.replaceChildren(drawRotated(it.base, it.rot, 1, false));
  const dims = it => (it.rot % 2 ? [it.h, it.w] : [it.w, it.h]);

  /* ---------- page geometry (preview + real PDF) ---------- */
  function pageGeometry(it) {
    const m = MARGINS[opts.margin], [iw, ih] = dims(it);
    let pw, ph;
    if (opts.size === 'fit') {
      const k = Math.min(0.75, FIT_LONG_SIDE / Math.max(iw, ih));
      pw = iw * k + 2 * m; ph = ih * k + 2 * m;
    } else {
      [pw, ph] = SIZES[opts.size];
      if (opts.orient === 'landscape') [pw, ph] = [ph, pw];
    }
    return { pw, ph, m, iw, ih };
  }

  /* ---------- grid ---------- */
  function render() {
    items.forEach((it, i) => {
      grid.appendChild(it.el);
      it.el.querySelector('.t-num').textContent = i + 1;
      it.el.classList.toggle('selected', it.selected);
    });
    grid.appendChild(addTile);                                   // the + tile always stays last
    $('countNum').textContent = items.length;
    const sel = items.filter(i => i.selected).length;
    $('selInfo').innerHTML = sel ? '<small>(' + sel + ' selected)</small>' : '';
    ['toFront', 'toEnd', 'rotSel', 'delSel'].forEach(id => $(id).disabled = !sel);
    $('selAll').querySelector('span').textContent = sel && sel === items.length ? 'Deselect' : 'Select all';
    convertBtn.disabled = busy || !items.length;
    updatePreviews();
  }
  function updatePreviews() {
    const stageAr = 5 / 6;
    items.forEach(it => {
      const g = pageGeometry(it), p = it.page;
      p.style.aspectRatio = g.pw + ' / ' + g.ph;
      if (g.pw / g.ph >= stageAr) { p.style.width = '100%'; p.style.height = 'auto'; } else { p.style.height = '100%'; p.style.width = 'auto'; }
      p.style.padding = (g.m / g.pw * 100) + '%';
    });
  }
  const byId = id => items.find(i => i.id === Number(id));
  function moveSelected(front) {
    const sel = items.filter(i => i.selected), rest = items.filter(i => !i.selected);
    items = front ? sel.concat(rest) : rest.concat(sel); render();
    toast(front ? 'Moved to the front.' : 'Moved to the end.');
  }
  function rotate(list) { list.forEach(it => { it.rot = (it.rot + 1) % 4; paintCanvas(it); }); updatePreviews(); }
  function removeItems(list) {
    list.forEach(it => it.el.remove());
    items = items.filter(i => !list.includes(i));
    if (!items.length) reset();
    render();
  }

  grid.addEventListener('click', e => {
    const li = e.target.closest('.thumb:not(.add-tile)'); if (!li) return;
    const it = byId(li.dataset.id); if (!it) return;
    const btn = e.target.closest('button');
    if (btn && btn.dataset.act === 'view') openViewer(it);
    else if (btn && btn.dataset.act === 'rot') rotate([it]);
    else if (btn && btn.dataset.act === 'del') removeItems([it]);
    else { it.selected = !it.selected; render(); }
  });

  /* ---------- drag to change the order (mouse + touch) ----------
     The card follows the pointer, a dashed slot shows where it will land and
     the other cards slide smoothly into their new places.                    */
  const SLIDE = { duration: 300, easing: 'cubic-bezier(.25, .8, .25, 1)' };
  let drag = null;
  const photoTiles = () => [...grid.querySelectorAll(':scope > .thumb:not(.add-tile)')];

  function pressStart(target, x, y, touchId) {
    if (drag || target.closest('button')) return;
    const li = target.closest('.thumb:not(.add-tile)'); if (!li) return;
    drag = { li, touchId, x, y, sx: x, sy: y, float: null };
    if (touchId !== null) drag.timer = setTimeout(lift, 160);       // phone: press and hold, so swiping still scrolls
  }

  function lift() {
    const d = drag, li = d.li;
    li.classList.remove('pop');
    const r = li.getBoundingClientRect(), f = li.cloneNode(true);
    f.classList.add('sortable-drag');
    Object.assign(f.style, { position: 'fixed', left: r.left + 'px', top: r.top + 'px', width: r.width + 'px', height: r.height + 'px', margin: '0', pointerEvents: 'none' });
    const from = li.querySelectorAll('canvas');                      // a copied card has empty canvases, so draw them again
    f.querySelectorAll('canvas').forEach((c, i) => c.getContext('2d').drawImage(from[i], 0, 0));
    document.body.appendChild(f);
    d.float = f;
    li.classList.add('sortable-ghost');
    document.documentElement.classList.add('dragging-photo');
    if (d.touchId !== null && navigator.vibrate) try { navigator.vibrate(12); } catch (e) { }
    follow();
    d.raf = requestAnimationFrame(autoScroll);
  }

  function pressMove(x, y) {
    const d = drag; d.x = x; d.y = y;
    const moved = Math.hypot(x - d.sx, y - d.sy);
    if (d.float) { follow(); reorder(); }
    else if (d.touchId === null) { if (moved > 4) { lift(); reorder(); } }
    else if (moved > 8) { clearTimeout(d.timer); drag = null; }      // the finger is scrolling the page
  }
  const follow = () => { drag.float.style.transform = 'translate3d(' + (drag.x - drag.sx) + 'px,' + (drag.y - drag.sy) + 'px,0)'; };

  /* which place is the pointer over? Uses the grid places, not the moving cards, so it never flickers */
  function reorder() {
    const list = photoTiles(), from = list.indexOf(drag.li); if (from < 0) return;
    const box = grid.getBoundingClientRect(), cells = [...grid.children];
    const originX = cells[0].offsetLeft, originY = cells[0].offsetTop;
    const to = cells.findIndex(c => {
      const left = box.left + c.offsetLeft - originX, top = box.top + c.offsetTop - originY;
      return drag.x >= left - 8 && drag.x < left + c.offsetWidth + 8 && drag.y >= top - 8 && drag.y < top + c.offsetHeight + 8;
    });
    if (to < 0) return;
    const target = Math.min(to, list.length - 1);                    // over the + tile = last place
    if (target === from) return;

    const before = new Map(list.map(el => [el, el.getBoundingClientRect()]));   // where each card is seen right now
    grid.insertBefore(drag.li, target > from ? list[target].nextSibling : list[target]);
    list.forEach(el => el.getAnimations().forEach(a => a.cancel()));
    list.forEach(el => {
      if (el === drag.li) return;
      const was = before.get(el), now = el.getBoundingClientRect(), dx = was.left - now.left, dy = was.top - now.top;
      if (dx || dy) el.animate([{ transform: 'translate(' + dx + 'px,' + dy + 'px)' }, { transform: 'none' }], SLIDE);
    });
  }

  function autoScroll() {                                            // near the top or bottom edge the page scrolls
    if (!drag) return;
    const edge = 80, y = drag.y, over = y < edge ? y - edge : Math.max(0, y - (window.innerHeight - edge));
    if (over) { window.scrollBy({ top: Math.max(-14, Math.min(14, over / 4)), behavior: 'instant' }); reorder(); }
    drag.raf = requestAnimationFrame(autoScroll);
  }

  function pressEnd() {
    const d = drag; if (!d) return;
    drag = null; clearTimeout(d.timer);
    if (!d.float) return;                                            // it was just a click / tap
    cancelAnimationFrame(d.raf);
    document.documentElement.classList.remove('dragging-photo');
    const swallow = e => { e.stopPropagation(); e.preventDefault(); };   // dropping must not tick the photo
    window.addEventListener('click', swallow, true);
    setTimeout(() => window.removeEventListener('click', swallow, true), 0);
    items = photoTiles().map(li => byId(li.dataset.id)).filter(Boolean); render();
    const r = d.li.getBoundingClientRect(), f = d.float;             // the card glides into its place
    const land = f.animate([{ transform: f.style.transform },
      { transform: 'translate3d(' + (r.left - parseFloat(f.style.left)) + 'px,' + (r.top - parseFloat(f.style.top)) + 'px,0)' }],
      { duration: 200, easing: SLIDE.easing, fill: 'forwards' });
    const done = () => { f.remove(); if (!drag || drag.li !== d.li) d.li.classList.remove('sortable-ghost'); };
    land.onfinish = done; land.oncancel = done;
  }

  grid.addEventListener('mousedown', e => { if (e.button === 0) { pressStart(e.target, e.clientX, e.clientY, null); if (drag) e.preventDefault(); } });
  window.addEventListener('mousemove', e => { if (drag && drag.touchId === null) { if (e.buttons & 1) pressMove(e.clientX, e.clientY); else pressEnd(); } });
  window.addEventListener('mouseup', () => { if (drag && drag.touchId === null) pressEnd(); });
  window.addEventListener('blur', pressEnd);
  grid.addEventListener('touchstart', e => {
    const t = e.changedTouches[0];
    if (e.touches.length === 1) { if (drag) pressEnd(); pressStart(e.target, t.clientX, t.clientY, t.identifier); }
  }, { passive: true });
  const myTouch = e => drag && [...e.changedTouches].find(t => t.identifier === drag.touchId);
  grid.addEventListener('touchmove', e => {
    const t = myTouch(e); if (!t) return;
    if (drag.float) e.preventDefault();                              // the page must not scroll while dragging
    pressMove(t.clientX, t.clientY);
  }, { passive: false });
  ['touchend', 'touchcancel'].forEach(n => grid.addEventListener(n, e => {
    if (!myTouch(e)) return;
    if (drag.float && e.cancelable) e.preventDefault();
    pressEnd();
  }));
  grid.addEventListener('contextmenu', e => { if (drag && drag.touchId !== null) e.preventDefault(); });

  $('selAll').onclick = () => { const all = items.every(i => i.selected); items.forEach(i => i.selected = !all); render(); };
  $('toFront').onclick = () => moveSelected(true);
  $('toEnd').onclick = () => moveSelected(false);
  $('rotSel').onclick = () => rotate(items.filter(i => i.selected));
  $('delSel').onclick = () => removeItems(items.filter(i => i.selected));
  $('clearAll').onclick = () => removeItems(items.slice());
  $('reverse').onclick = () => { items.reverse(); render(); };
  $('sortAz').onclick = () => {
    items.sort((a, b) => sortDir * a.name.localeCompare(b.name, undefined, { numeric: true, sensitivity: 'base' }));
    $('sortAz').querySelector('i').className = 'bi ' + (sortDir === 1 ? 'bi-sort-alpha-down' : 'bi-sort-alpha-up');
    $('sortAz').querySelector('span').textContent = sortDir === 1 ? 'A-Z' : 'Z-A';
    sortDir = -sortDir; render();
  };

  /* ---------- big viewer ---------- */
  const viewer = $('viewer'); let viewIdx = 0, viewToken = 0;
  async function showViewer() {
    const it = items[viewIdx]; if (!it) return closeViewer();
    const token = ++viewToken;
    $('vInfo').textContent = (viewIdx + 1) + ' / ' + items.length + '  ·  ' + it.name;
    $('vLoad').hidden = false; viewer.querySelector('canvas')?.remove();
    try {
      const bmp = await loadBitmap(it.file);
      if (token !== viewToken) return;
      const c = drawRotated(bmp, it.rot, Math.min(1, 1800 / Math.max(bw(bmp), bh(bmp))), true);
      if (bmp.close) bmp.close();
      viewer.querySelector('canvas')?.remove(); viewer.appendChild(c);
    } catch (e) { toast('Could not open this photo.', true); }
    $('vLoad').hidden = true;
  }
  function openViewer(it) { viewIdx = items.indexOf(it); viewer.classList.add('open'); showViewer(); }
  function closeViewer() { viewer.classList.remove('open'); viewer.querySelector('canvas')?.remove(); viewToken++; }
  $('vClose').onclick = closeViewer;
  $('vPrev').onclick = () => { viewIdx = (viewIdx - 1 + items.length) % items.length; showViewer(); };
  $('vNext').onclick = () => { viewIdx = (viewIdx + 1) % items.length; showViewer(); };
  viewer.addEventListener('click', e => { if (e.target === viewer) closeViewer(); });
  window.addEventListener('keydown', e => {
    if (!viewer.classList.contains('open')) return;
    if (e.key === 'Escape') closeViewer(); else if (e.key === 'ArrowLeft') $('vPrev').click(); else if (e.key === 'ArrowRight') $('vNext').click();
  });

  /* ---------- options ---------- */
  function bindGroup(id, key) {
    $(id).addEventListener('click', e => {
      const b = e.target.closest('.opt-btn'); if (!b) return;
      $(id).querySelectorAll('.opt-btn').forEach(x => x.classList.toggle('active', x === b));
      opts[key] = b.dataset.v; updatePreviews(); hideAgain();
    });
  }
  bindGroup('optOrient', 'orient'); bindGroup('optMargin', 'margin');
  $('optSize').onchange = e => {
    opts.size = e.target.value;
    $('optOrient').classList.toggle('off', opts.size === 'fit'); $('orientNote').hidden = opts.size !== 'fit';
    updatePreviews(); hideAgain();
  };
  $('optMerge').onchange = e => { opts.merge = e.target.checked; };

  wireDrop({ dropzone: $('dropzone'), input: $('fileInput'), onFiles: addFiles });

  /* ---------- making the PDF ---------- */
  /* put the picture into the page. r = quarter turns (clockwise) already inside the picture data */
  function drawRaw(page, img, r, bx, by, dw, dh) {
    const odd = r % 2 === 1, rw = odd ? dh : dw, rh = odd ? dw : dh;
    const P = { 0: [bx, by, 0], 1: [bx, by + dh, -90], 2: [bx + dw, by + dh, -180], 3: [bx + dw, by, -270] }[r];
    page.drawImage(img, { x: P[0], y: P[1], width: rw, height: rh, rotate: PDFLib.degrees(P[2]) });
  }

  /* returns { img, turn }  turn = extra quarter turns needed on the page (EXIF) */
  async function embedItem(doc, it) {
    const buf = new Uint8Array(await it.file.arrayBuffer());
    const isJpg = buf[0] === 0xFF && buf[1] === 0xD8;
    const isPng = buf[0] === 0x89 && buf[1] === 0x50 && buf[2] === 0x4E && buf[3] === 0x47;
    if (isJpg) {
      const o = exifOrientation(buf);
      if (o in EXIF_ROT) { try { return { img: await doc.embedJpg(buf), turn: EXIF_ROT[o] }; } catch (e) { /* use the PNG route */ } }
    } else if (isPng) {
      try { return { img: await doc.embedPng(buf), turn: 0 }; } catch (e) { }
    }
    /* any other type (or special JPEG): decode and keep it lossless as PNG */
    const bmp = await loadBitmap(it.file);
    const c = drawRotated(bmp, 0, 1, false);
    if (bmp.close) bmp.close();
    const blob = await new Promise(r => c.toBlob(r, 'image/png'));
    c.width = c.height = 1;
    return { img: await doc.embedPng(new Uint8Array(await blob.arrayBuffer())), turn: 0 };
  }

  async function addPage(doc, it) {
    const { img, turn } = await embedItem(doc, it);
    const g = pageGeometry(it);
    const page = doc.addPage([g.pw, g.ph]);
    const k = Math.min((g.pw - 2 * g.m) / g.iw, (g.ph - 2 * g.m) / g.ih);
    const dw = g.iw * k, dh = g.ih * k;
    drawRaw(page, img, (turn + it.rot) % 4, (g.pw - dw) / 2, (g.ph - dh) / 2, dw, dh);
  }
  async function makeDoc(title) {
    const doc = await PDFLib.PDFDocument.create();
    doc.setTitle(title); doc.setCreator('Kanishka Web Studio - Image to PDF'); doc.setProducer('Kanishka Web Studio');
    return doc;
  }

  async function convert() {
    if (busy || !items.length) return;
    busy = true; hideAgain(); convertBtn.disabled = true; progressBox.hidden = false;
    const list = items.slice(), total = list.length, base = safeName($('optName').value) || 'PDF-Foundry';
    try {
      setProgress(0, total, 'Starting…');
      const merging = opts.merge || total === 1;
      await need('pdflib', ...(merging ? [] : ['jszip']));
      let blob, name;
      if (merging) {
        const doc = await makeDoc(base);
        for (let i = 0; i < total; i++) { setProgress(i, total); await tick(); await addPage(doc, list[i]); }
        setProgress(total, total, 'Saving PDF…'); await tick();
        blob = new Blob([await doc.save()], { type: 'application/pdf' }); name = base + '.pdf';
      } else {
        const zip = new JSZip();
        for (let i = 0; i < total; i++) {
          setProgress(i, total); await tick();
          const doc = await makeDoc(list[i].name); await addPage(doc, list[i]);
          zip.file(String(i + 1).padStart(2, '0') + '-' + (safeName(list[i].name) || 'photo') + '.pdf', await doc.save());
        }
        setProgress(total, total, 'Packing ZIP…'); await tick();
        blob = await zip.generateAsync({ type: 'blob', compression: 'STORE' }); name = base + '-pdfs.zip';
      }
      progressBox.hidden = true;
      download(blob, name);
      clearAll();                                              // photos are removed after the download
    } catch (err) {
      console.error(err); progressBox.hidden = true;
      toast('Something went wrong while making the PDF. Try fewer photos at once.', true);
    }
    busy = false; render();
  }
  function clearAll() {
    items.forEach(it => it.el.remove()); items = [];
    reset(); window.scrollTo({ top: 0, behavior: 'smooth' });
  }
  convertBtn.onclick = convert;
  window.__tool = { get items() { return items; }, opts, addFiles, convert };
  render();
})();
