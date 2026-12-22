/* ============================================================
   word-to-pdf.js - Word (.docx) to PDF in the browser
   The Word file is drawn page by page (docx-preview), every page is
   captured in high resolution (html2canvas) and put in a PDF (pdf-lib).
   ============================================================ */
(function () {
  'use strict';
  const { $, toast, tick, fmtSize, safeName, download, hideAgain, need, sortable, wireDrop, setProgress } = Tool;
  const layout = $('toolLayout'), list = $('fileList'), convertBtn = $('convertBtn'), progressBox = $('progressBox');
  let files = [], nextId = 1, busy = false;
  const opts = { merge: true, scale: 4 };          // 4 = best quality (about 290 dpi)

  const addRow = document.createElement('li');
  addRow.className = 'file-row add-row'; addRow.tabIndex = 0; addRow.setAttribute('role', 'button');
  addRow.innerHTML = '<span class="plus"><i class="bi bi-plus-lg"></i></span> Add more Word files';
  addRow.onclick = () => $('fileInput').click();
  addRow.onkeydown = e => { if (e.key === 'Enter') $('fileInput').click(); };

  function addFiles(arr) {
    const ok = arr.filter(f => /\.docx$/i.test(f.name));
    const old = arr.filter(f => /\.doc$/i.test(f.name));
    if (old.length) toast('Old .doc files are not supported. Open it in Word and "Save As" .docx first.', true);
    if (!ok.length) { if (!old.length) toast('Please choose Word files (.docx).', true); return; }
    hideAgain();
    ok.forEach(f => files.push({ id: nextId++, file: f, state: '' }));
    layout.dataset.state = 'ready'; document.body.classList.add('has-files');
    $('workspace').hidden = false; $('optionsPanel').hidden = false;
    render();
  }

  function render() {
    list.replaceChildren();
    files.forEach(it => {
      const li = document.createElement('li');
      li.className = 'file-row'; li.dataset.id = it.id;
      li.innerHTML = '<span class="grip" title="Drag"><i class="bi bi-grip-vertical"></i></span><div class="fr-ico word">W</div><div class="fr-info"><div class="fr-name"></div><div class="fr-meta"></div></div><button type="button" class="fr-btn" aria-label="Remove"><i class="bi bi-x-lg"></i></button>';
      li.querySelector('.fr-name').textContent = it.file.name;
      li.querySelector('.fr-meta').innerHTML = fmtSize(it.file.size) + (it.state ? ' · <span class="fr-state' + (it.err ? ' err' : '') + '">' + it.state + '</span>' : '');
      li.querySelector('.fr-btn').onclick = () => { files = files.filter(f => f !== it); if (!files.length) reset(); render(); };
      list.appendChild(li);
    });
    list.appendChild(addRow);
    $('countNum').textContent = files.length;
    $('mergeWrap').hidden = files.length < 2;
    convertBtn.disabled = busy || !files.length;
  }
  function reset() { layout.dataset.state = 'empty'; document.body.classList.remove('has-files'); $('workspace').hidden = true; $('optionsPanel').hidden = true; }

  sortable(list, {
    draggable: '.file-row:not(.add-row)', filter: '.fr-btn', preventOnFilter: false, onMove: e => !e.related.classList.contains('add-row'),
    onEnd() { files = [...list.querySelectorAll('.file-row:not(.add-row)')].map(li => files.find(f => f.id === Number(li.dataset.id))); render(); }
  });
  $('clearAll').onclick = () => { files = []; reset(); render(); };
  $('optMerge').onchange = e => { opts.merge = e.target.checked; };
  wireDrop({ dropzone: $('dropzone'), input: $('fileInput'), onFiles: addFiles });

  /* ---------- make pages like Word ----------
     docx-preview draws the page breaks Word saved. When a file has none (made by
     Google Docs, a script...), a long page is cut between paragraphs / table rows
     into real page-size pages, so no line is ever cut in half. */
  function paginate(holder) {
    holder.querySelectorAll('section.docx').forEach(sec => {
      const cs = getComputedStyle(sec), nominal = parseFloat(cs.minHeight) || sec.offsetHeight;
      if (sec.offsetHeight <= nominal + 2) return;
      const art = sec.querySelector('article'); if (!art) return;
      const hdr = sec.querySelector('header'), ftr = sec.querySelector('footer');
      const avail = nominal - parseFloat(cs.paddingTop) - parseFloat(cs.paddingBottom);   // header/footer sit inside the page margins
      if (avail < 100) return;
      const top0 = art.getBoundingClientRect().top;
      const box = el => { const r = el.getBoundingClientRect(), c = getComputedStyle(el); return { top: r.top - top0 - (parseFloat(c.marginTop) || 0), bottom: r.bottom - top0 + (parseFloat(c.marginBottom) || 0) }; };
      let units = [];
      [...art.children].forEach(el => units.push(Object.assign({ el }, box(el))));
      const pages = [[]]; let start = units.length ? units[0].top : 0;
      const place = u => {
        const cur = pages[pages.length - 1];
        if (u.bottom - start > avail && cur.length) { pages.push([]); start = u.top; }
        pages[pages.length - 1].push(u);
      };
      units.forEach(u => {
        const cur = pages[pages.length - 1];
        const fits = u.bottom - start <= avail;
        if (!fits && u.el.tagName === 'TABLE' && u.el.rows && u.el.rows.length > 1) {
          [...u.el.rows].forEach(tr => place(Object.assign({ el: tr, table: u.el }, (() => { const r = tr.getBoundingClientRect(); return { top: r.top - top0, bottom: r.bottom - top0 }; })())));
        } else place(u);
      });
      if (pages.length < 2) return;
      let prev = sec;
      pages.forEach((units, pi) => {
        let target = sec, art2 = art;
        if (pi > 0) {
          target = sec.cloneNode(false);
          if (hdr) target.appendChild(hdr.cloneNode(true));
          art2 = art.cloneNode(false); target.appendChild(art2);
          if (ftr) target.appendChild(ftr.cloneNode(true));
          prev.after(target); prev = target;
        }
        let curTable = null, curSrc = null;
        units.forEach(u => {
          if (u.table) {
            if (pi === 0) { curSrc = null; return; }                    // first page keeps its rows in place
            if (curSrc !== u.table) {
              curSrc = u.table; curTable = u.table.cloneNode(false);
              u.table.querySelectorAll(':scope > colgroup').forEach(cg => curTable.appendChild(cg.cloneNode(true)));
              const tb = document.createElement('tbody'); curTable.appendChild(tb); art2.appendChild(curTable);
            }
            curTable.tBodies[0].appendChild(u.el);
          } else { curSrc = null; if (pi > 0) art2.appendChild(u.el); }
        });
      });
    });
  }

  /* ---------- draw one page as a sharp picture ----------
     1) the browser itself draws the page (SVG foreignObject = exactly how it looks on screen)
     2) if that is not possible in this browser, html2canvas is used */
  function blankCanvas(c) {
    const x = c.getContext('2d'), w = c.width, h = c.height, d = x.getImageData(0, 0, w, h).data;
    for (let i = 0; i < d.length; i += 4 * 97) if (d[i] < 250 || d[i + 1] < 250 || d[i + 2] < 250) return false;
    return true;
  }
  async function snapNative(el, holder, scale) {
    const w = el.offsetWidth, h = el.offsetHeight;
    const clone = el.cloneNode(true);
    clone.style.margin = '0'; clone.style.boxShadow = 'none';
    const styles = [...holder.querySelectorAll('style')].map(x => x.outerHTML).join('');
    const body = new XMLSerializer().serializeToString(clone);
    const xhtml = '<div xmlns="http://www.w3.org/1999/xhtml" class="docx-wrapper" style="width:' + w + 'px;height:' + h + 'px;background:#fff;padding:0;margin:0;overflow:hidden">' + styles + body + '</div>';
    const svg = '<svg xmlns="http://www.w3.org/2000/svg" width="' + w + '" height="' + h + '"><foreignObject x="0" y="0" width="100%" height="100%">' + xhtml + '</foreignObject></svg>';
    const img = new Image();
    await new Promise((res, rej) => { img.onload = res; img.onerror = () => rej(new Error('svg')); img.src = 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(svg); });
    const c = document.createElement('canvas');
    c.width = Math.round(w * scale); c.height = Math.round(h * scale);
    const x = c.getContext('2d'); x.fillStyle = '#fff'; x.fillRect(0, 0, c.width, c.height);
    x.drawImage(img, 0, 0, c.width, c.height);
    if (blankCanvas(c) && el.textContent.trim().length > 20) throw new Error('blank');
    return c;
  }
  async function snapPage(el, holder) {
    try { return await snapNative(el, holder, opts.scale); } catch (e) { console.info('native page draw not possible, using html2canvas', e.message); }
    return await html2canvas(el, { scale: opts.scale, backgroundColor: '#ffffff', useCORS: true, logging: false, width: el.offsetWidth, height: el.offsetHeight });
  }

  /* ---------- prepare the Word file ----------
     docx-preview joins sections into one long page and misplaces pictures that are fixed to the page.
     So: every section is drawn on its own, and fixed pictures are placed by us. */
  const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const kids = (el, name) => [...el.children].filter(c => c.localName === name);
  const kid = (el, name) => el && kids(el, name)[0];
  const tags = (el, name) => [...el.getElementsByTagNameNS('*', name)];
  const wAttr = (el, name) => el ? el.getAttributeNS(W, name) : null;
  const MIME = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', svg: 'image/svg+xml', webp: 'image/webp' };

  function splitSections(body) {
    const parts = []; let cur = [], refs = [];
    const close = sect => {
      /* a section without its own header / footer uses the one before it */
      const own = sect ? [...sect.children].filter(c => /Reference$/.test(c.localName)) : [];
      if (sect) {
        refs.forEach(r => { if (!own.some(o => o.localName === r.localName && wAttr(o, 'type') === wAttr(r, 'type'))) sect.insertBefore(r.cloneNode(true), sect.firstChild); });
        refs = [...sect.children].filter(c => /Reference$/.test(c.localName));
      }
      const continuous = wAttr(kid(sect, 'type'), 'val') === 'continuous';
      if (continuous && parts.length) { parts[parts.length - 1].blocks.push(...cur); parts[parts.length - 1].sect = sect; }
      else parts.push({ blocks: cur, sect });
      cur = [];
    };
    [...body.children].forEach(el => {
      if (el.localName === 'sectPr') { close(el); return; }
      cur.push(el);
      const sect = kid(kid(el, 'pPr'), 'sectPr');
      if (sect) {
        sect.parentNode.removeChild(sect);
        if (cur.length > 1 && !el.textContent.trim() && !tags(el, 'drawing').length && !tags(el, 'br').length) cur.pop();   // the empty line that only holds the section break
        close(sect);
      }
    });
    if (cur.length) close(null);
    return parts;
  }

  /* take out pictures that have a fixed place on the page and remember where they go */
  async function takeFixedPictures(zip, blocks, sect, rels) {
    const mar = kid(sect, 'pgMar'), found = [];
    for (const block of blocks) for (const a of tags(block, 'anchor')) {
      const pos = n => { const p = kid(a, n), off = kid(p, 'posOffset'); if (!p || !off) return null; const from = p.getAttribute('relativeFrom'); if (from !== 'page' && from !== 'margin') return null;
        return Number(off.textContent) / 12700 + (from === 'margin' ? Number(wAttr(mar, n === 'positionH' ? 'left' : 'top') || 0) / 20 : 0); };
      const x = pos('positionH'), y = pos('positionV'), ext = kid(a, 'extent'), blip = tags(a, 'blip')[0];
      if (x === null || y === null || !ext || !blip) continue;
      const target = rels[blip.getAttributeNS(REL, 'embed')];
      const f = target && zip.file(target.startsWith('/') ? target.slice(1) : 'word/' + target);
      if (!f) continue;
      const mime = MIME[target.split('.').pop().toLowerCase()];
      if (!mime) continue;
      found.push({ x, y, w: Number(ext.getAttribute('cx')) / 12700, h: Number(ext.getAttribute('cy')) / 12700, behind: a.getAttribute('behindDoc') === '1',
        order: Number(a.getAttribute('relativeHeight') || 0), src: 'data:' + mime + ';base64,' + await f.async('base64') });
      const drawing = a.parentNode; drawing.parentNode.removeChild(drawing);
    }
    return found.sort((p, q) => p.order - q.order);
  }

  function placePictures(section, pictures) {
    section.style.position = 'relative'; section.style.isolation = 'isolate';
    pictures.forEach(p => {
      const im = document.createElement('img');
      im.src = p.src; im.alt = '';
      im.style.cssText = 'position:absolute;max-width:none;margin:0;left:' + p.x + 'pt;top:' + p.y + 'pt;width:' + p.w + 'pt;height:' + p.h + 'pt;z-index:' + (p.behind ? -1 : 2);
      section.appendChild(im);
    });
  }

  /* table position from the left margin */
  function indentTables(section, blocks) {
    const src = blocks.filter(b => b.localName === 'tbl');
    const drawn = [...section.querySelectorAll('article > table')];
    src.forEach((t, i) => {
      const ind = kid(kid(t, 'tblPr'), 'tblInd');
      if (drawn[i] && ind && wAttr(ind, 'type') !== 'pct') { drawn[i].style.marginLeft = Number(wAttr(ind, 'w')) / 20 + 'pt'; drawn[i].style.tableLayout = 'fixed'; }
    });
  }

  /* tabs go to the exact tab stop written in the Word file */
  function setTabs(section, blocks) {
    const src = blocks.flatMap(b => b.localName === 'p' ? [b] : tags(b, 'p').filter(x => x.namespaceURI === W));
    const drawn = [...section.querySelectorAll('article p')];
    if (src.length !== drawn.length) return;
    src.forEach((x, i) => {
      /* "exact" line height: letters must not make the line taller, as in Word */
      if (wAttr(kid(kid(x, 'pPr'), 'spacing'), 'lineRule') === 'exact') drawn[i].querySelectorAll('span, a').forEach(e => e.style.lineHeight = '0');
      const spans = drawn[i].querySelectorAll('.docx-tab-stop'); if (!spans.length) return;
      const pPr = kid(x, 'pPr'), tabs = kid(pPr, 'tabs'), ind = kid(pPr, 'ind');
      const stops = tabs ? kids(tabs, 'tab').filter(t => wAttr(t, 'val') !== 'clear').map(t => Number(wAttr(t, 'pos')) / 20) : [];
      const left = Number(wAttr(ind, 'left') || wAttr(ind, 'start') || 0) / 20;
      if (wAttr(ind, 'hanging')) stops.push(left);
      if (!stops.length) return;
      stops.sort((a, b) => a - b);
      spans.forEach(sp => {
        sp.textContent = ''; sp.style.cssText = 'display:inline-block;width:0;text-indent:0';
        const p = drawn[i], origin = p.getBoundingClientRect().left - left * 96 / 72;       // the page margin / cell edge
        const at = (sp.getBoundingClientRect().left - origin) * 72 / 96;
        const next = stops.find(v => v > at + 0.5);
        sp.style.width = (next !== undefined ? next - at : 36 - (at % 36)) + 'pt';
      });
    });
  }

  async function renderDocx(file, holder) {
    const zip = await JSZip.loadAsync(await file.arrayBuffer());
    const xml = new DOMParser().parseFromString(await zip.file('word/document.xml').async('string'), 'application/xml');
    const relFile = zip.file('word/_rels/document.xml.rels'), rels = {};
    if (relFile) tags(new DOMParser().parseFromString(await relFile.async('string'), 'application/xml'), 'Relationship').forEach(r => rels[r.getAttribute('Id')] = r.getAttribute('Target'));
    const body = xml.getElementsByTagNameNS(W, 'body')[0];
    const parts = splitSections(body), tabbed = [];
    for (const part of parts) {
      const pictures = await takeFixedPictures(zip, part.blocks, part.sect, rels);
      body.replaceChildren(...part.blocks, ...(part.sect ? [part.sect] : []));
      zip.file('word/document.xml', new XMLSerializer().serializeToString(xml));
      const box = document.createElement('div'); holder.appendChild(box);
      await docx.renderAsync(await zip.generateAsync({ type: 'arraybuffer', compression: 'STORE' }), box, null, {
        className: 'docx', inWrapper: true, breakPages: true, ignoreLastRenderedPageBreak: false, experimental: true,
        renderHeaders: true, renderFooters: true, renderFootnotes: true, renderEndnotes: true, useBase64URL: true
      });
      const first = box.querySelector('section.docx');
      if (first) { indentTables(first, part.blocks); placePictures(first, pictures); tabbed.push([first, part.blocks]); }
    }
    await new Promise(r => setTimeout(r, 700));                 // the previewer guesses tab widths after 0.5 s; then we set the real ones
    tabbed.forEach(([sec, blocks]) => setTabs(sec, blocks));
    await Promise.all([...holder.querySelectorAll('img')].map(i => i.decode().catch(() => { })));
  }

  /* lay one .docx out as pages inside a hidden box */
  async function layoutDocx(file) {
    const holder = document.createElement('div');
    holder.id = 'docxHolder';
    holder.style.cssText = 'position:fixed;left:-30000px;top:0;width:auto;background:#fff;color:#000;';
    document.body.appendChild(holder);
    try {
      await renderDocx(file, holder);
      await fixFidelity(file, holder);
      holder.querySelectorAll('.docx-wrapper').forEach(wr => { wr.style.background = '#fff'; wr.style.padding = '0'; });
      holder.querySelectorAll('section.docx').forEach(s => { s.style.boxShadow = 'none'; s.style.margin = '0'; });
      if (document.fonts && document.fonts.ready) await document.fonts.ready;
      await tick();
      paginate(holder);
      await tick();
      const pages = [...holder.querySelectorAll('section.docx')];
      if (!pages.length) throw new Error('empty');
      return { holder, pages };
    } catch (e) { holder.remove(); throw e; }
  }
  function pageSize(el) {
    const w = el.offsetWidth;
    const nominal = parseFloat(getComputedStyle(el).minHeight) || el.offsetHeight;
    const h = Math.max(nominal, 1) < el.offsetHeight ? el.offsetHeight : nominal;
    el.style.height = h + 'px'; el.style.minHeight = h + 'px';
    return { w, h };
  }

  /* ---- one .docx -> array of { png bytes, w, h in pt } ---- */
  /* Word features docx-preview skips: symbol-font bullets and "don't add space between paragraphs of the same style" */
  async function fixFidelity(file, holder) {
    const SYM = { f0b7: '\u2022', f0a7: '\u25AA', f0d8: '\u27A2', f0fc: '\u2713', f076: '\u2756', f0a8: '\u25CB', f06f: '\u25CB', f0b2: '\u2022' };
    document.querySelectorAll('style').forEach(st => {
      const t = st.textContent;
      if (!/docx-num-/.test(t) || !/[\uF000-\uF0FF]/.test(t)) return;
      st.textContent = t.replace(/content:\s*"([^"]*)";([^}]*?)font-family:\s*(Symbol|Wingdings[^;]*|Webdings);/g, (m, c, mid) => {
        const g = c.replace(/[\uF000-\uF0FF]/g, ch => SYM[ch.charCodeAt(0).toString(16)] || '\u2022');
        return 'content:"' + g + '";' + mid + 'font-family:Arial,"DejaVu Sans",sans-serif;';
      });
    });
    try {
      const zip = await JSZip.loadAsync(await file.arrayBuffer());
      const f = zip.file('word/styles.xml'); if (!f) return;
      const doc = new DOMParser().parseFromString(await f.async('string'), 'application/xml');
      const names = [];
      doc.querySelectorAll('style').forEach(el => {
        if (el.getAttribute('w:type') !== 'paragraph' && el.getAttribute('type') !== 'paragraph') return;
        const cs = el.getElementsByTagName('w:contextualSpacing')[0];
        if (!cs || /^(0|false)$/.test(cs.getAttribute('w:val') || '')) return;
        const nm = el.getElementsByTagName('w:name')[0];
        if (nm) names.push('docx_' + (nm.getAttribute('w:val') || '').toLowerCase().replace(/[^a-z0-9]/g, ''));
      });
      names.forEach(cn => holder.querySelectorAll('p.' + cn).forEach(p => {
        const n = p.nextElementSibling;
        if (n && n.tagName === 'P' && n.classList.contains(cn)) p.style.marginBottom = '0';
      }));
    } catch (e) { /* optional */ }
  }

  async function docxPages(file, onPage) {
    const { holder, pages } = await layoutDocx(file);
    try {
      const out = [];
      for (let i = 0; i < pages.length; i++) {
        const el = pages[i], { w, h } = pageSize(el);
        const canvas = await snapPage(el, holder);
        const blob = await new Promise(r => canvas.toBlob(r, 'image/png'));
        out.push({ bytes: new Uint8Array(await blob.arrayBuffer()), w: w * 0.75, h: h * 0.75 });
        canvas.width = canvas.height = 1;
        onPage && onPage(i + 1, pages.length);
        await tick();
      }
      return out;
    } finally { holder.remove(); }
  }

  async function addToDoc(pdf, pages) {
    for (const p of pages) {
      const img = await pdf.embedPng(p.bytes);
      const page = pdf.addPage([p.w, p.h]);
      page.drawImage(img, { x: 0, y: 0, width: p.w, height: p.h });
    }
  }
  const newPdf = async title => { const d = await PDFLib.PDFDocument.create(); d.setTitle(title); d.setCreator('PDF Foundry by Kanishka Web Studio'); d.setProducer('PDF Foundry'); return d; };
  const stem = f => safeName(f.name) || 'document';

  async function convert() {
    if (busy || !files.length) return;
    busy = true; hideAgain(); convertBtn.disabled = true; progressBox.hidden = false;
    const todo = files.slice(), total = todo.length, typed = safeName($('optName').value);
    files.forEach(f => { f.state = ''; f.err = false; });
    try {
      setProgress(0, total, 'Loading…');
      await need('jszip');                       // docx-preview needs JSZip first
      await need('pdflib', 'docxprev');
      const merge = opts.merge && total > 1;
      const merged = merge ? await newPdf(typed || 'document') : null;
      const zip = !merge && total > 1 ? new JSZip() : null;
      let single = null;
      for (let i = 0; i < total; i++) {
        const f = todo[i];
        setProgress(i, total, 'File ' + (i + 1) + ' / ' + total + ': reading…'); await tick();
        try {
          const pages = await docxPages(f.file, (n, m) => setProgress(i + n / m, total, 'File ' + (i + 1) + ' / ' + total + ': page ' + n + ' / ' + m));
          if (merge) await addToDoc(merged, pages);
          else {
            const d = await newPdf(stem(f.file)); await addToDoc(d, pages);
            const bytes = await d.save();
            if (zip) zip.file(stem(f.file) + '.pdf', bytes); else single = bytes;
          }
          f.state = 'done';
        } catch (e) { console.error(e); f.state = 'could not read'; f.err = true; }
        render();
      }
      if (!files.some(f => !f.err)) throw new Error('none');
      setProgress(total, total, 'Saving…'); await tick();
      let blob, name;
      if (merge) { blob = new Blob([await merged.save()], { type: 'application/pdf' }); name = (typed || 'document') + '.pdf'; }
      else if (zip) { blob = await zip.generateAsync({ type: 'blob', compression: 'STORE' }); name = (typed || 'documents') + '.zip'; }
      else { blob = new Blob([single], { type: 'application/pdf' }); name = (typed || stem(todo[0].file)) + '.pdf'; }
      progressBox.hidden = true;
      download(blob, name);
      files = []; reset(); window.scrollTo({ top: 0, behavior: 'smooth' });   // list is cleared after the download
    } catch (err) {
      console.error(err); progressBox.hidden = true;
      toast('Could not convert. Please check that the file is a normal .docx Word file.', true);
    }
    busy = false; render();
  }
  convertBtn.onclick = convert;
  window.__tool = { get files() { return files; }, opts, addFiles, convert };
  render();
})();
