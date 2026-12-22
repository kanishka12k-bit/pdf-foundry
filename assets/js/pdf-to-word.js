/* ============================================================
   pdf-to-word.js - PDF to Word (.docx) in the browser
   Text PDFs  -> editable Word text (pdf.js reads the text and positions,
                 docx builds the Word file)
   Scanned / picture pages -> put into Word as a picture so nothing is lost.
   ============================================================ */
(function () {
  'use strict';
  const { $, toast, tick, fmtSize, safeName, download, hideAgain, need, sortable, wireDrop, setProgress } = Tool;
  const layout = $('toolLayout'), list = $('fileList'), convertBtn = $('convertBtn'), progressBox = $('progressBox');
  let files = [], nextId = 1, busy = false;
  const opts = { mode: 'exact' };
  let pdfjsReady = null;
  function loadPdfjs() {
    return pdfjsReady || (pdfjsReady = need('pdfjs', 'docx').then(() => { pdfjsLib.GlobalWorkerOptions.workerSrc = './assets/js/vendor/pdf.worker.min.js'; }));
  }

  const addRow = document.createElement('li');
  addRow.className = 'file-row add-row'; addRow.tabIndex = 0; addRow.setAttribute('role', 'button');
  addRow.innerHTML = '<span class="plus"><i class="bi bi-plus-lg"></i></span> Add more PDF files';
  addRow.onclick = () => $('fileInput').click();
  addRow.onkeydown = e => { if (e.key === 'Enter') $('fileInput').click(); };

  function addFiles(arr) {
    const ok = arr.filter(f => f.type === 'application/pdf' || /\.pdf$/i.test(f.name));
    if (!ok.length) { toast('Please choose PDF files.', true); return; }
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
      li.innerHTML = '<span class="grip" title="Drag"><i class="bi bi-grip-vertical"></i></span><div class="fr-ico pdf">PDF</div><div class="fr-info"><div class="fr-name"></div><div class="fr-meta"></div></div><button type="button" class="fr-btn" aria-label="Remove"><i class="bi bi-x-lg"></i></button>';
      li.querySelector('.fr-name').textContent = it.file.name;
      li.querySelector('.fr-meta').innerHTML = fmtSize(it.file.size) + (it.state ? ' · <span class="fr-state' + (it.err ? ' err' : '') + '">' + it.state + '</span>' : '');
      li.querySelector('.fr-btn').onclick = () => { files = files.filter(f => f !== it); if (!files.length) reset(); render(); };
      list.appendChild(li);
    });
    list.appendChild(addRow);
    $('countNum').textContent = files.length;
    convertBtn.disabled = busy || !files.length;
  }
  function reset() { layout.dataset.state = 'empty'; document.body.classList.remove('has-files'); $('workspace').hidden = true; $('optionsPanel').hidden = true; }
  sortable(list, {
    draggable: '.file-row:not(.add-row)', filter: '.fr-btn', preventOnFilter: false, onMove: e => !e.related.classList.contains('add-row'),
    onEnd() { files = [...list.querySelectorAll('.file-row:not(.add-row)')].map(li => files.find(f => f.id === Number(li.dataset.id))); render(); }
  });
  $('clearAll').onclick = () => { files = []; reset(); render(); };
  $('optMode').onchange = e => { opts.mode = e.target.value; };
  wireDrop({ dropzone: $('dropzone'), input: $('fileInput'), onFiles: addFiles });

  /* ---------- reading the text of one page ---------- */
  function buildLines(items, vh) {
    const its = items.filter(t => t.str !== undefined && (t.str.trim() !== '' || t.width > 0)).map(t => ({
      s: t.str, x: t.transform[4], y: vh - t.transform[5], size: Math.abs(t.transform[3]) || t.height || 10, w: t.width
    }));
    its.sort((a, b) => a.y - b.y || a.x - b.x);
    const lines = [];
    for (const t of its) {
      let L = lines.find(l => Math.abs(l.y - t.y) <= Math.max(2, l.size * 0.45));
      if (!L) { L = { y: t.y, size: t.size, parts: [] }; lines.push(L); }
      L.parts.push(t); L.size = Math.max(L.size, t.size);
    }
    lines.forEach(L => {
      L.parts.sort((a, b) => a.x - b.x);
      let text = '', prevEnd = null;
      for (const p of L.parts) {
        if (prevEnd !== null) {
          const gap = p.x - prevEnd;
          if (gap > L.size * 2.2) text += '\t';
          else if (gap > L.size * 0.12 && !/\s$/.test(text) && !/^\s/.test(p.s)) text += ' ';
        }
        text += p.s; prevEnd = p.x + p.w;
      }
      L.text = text.replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g, '').replace(/[ ]+$/, '');
      L.x = L.parts[0].x; L.end = prevEnd;
    });
    return lines.filter(l => l.text.trim() !== '').sort((a, b) => a.y - b.y);
  }

  function pageParagraphs(lines, pw) {
    if (!lines.length) return [];
    const sizes = {}; lines.forEach(l => { const k = Math.round(l.size); sizes[k] = (sizes[k] || 0) + l.text.length; });
    const body = Number(Object.entries(sizes).sort((a, b) => b[1] - a[1])[0][0]);
    const minX = Math.min(...lines.map(l => l.x));
    const paras = [];
    let cur = null, prev = null;
    for (const l of lines) {
      const bullet = /^\s*([•●▪■◦\-–*]|\d+[.)]|[a-zA-Z][.)])\s/.test(l.text);
      const gap = prev ? l.y - prev.y : 0;
      const newPara = !cur || bullet || gap > prev.size * 1.75 || Math.abs(l.size - prev.size) > prev.size * 0.15 ||
        l.text.includes('\t') || prev.text.includes('\t') || Math.abs(l.x - prev.x) > prev.size * 1.5 && gap > prev.size * 1.3;
      if (newPara) { cur = { text: l.text, size: l.size, x: l.x, end: l.end, y: l.y, gapBefore: prev ? gap : 0 }; paras.push(cur); }
      else { cur.text += (/[-‐]$/.test(cur.text) ? '' : ' ') + l.text; cur.end = Math.max(cur.end, l.end); }
      prev = l;
    }
    paras.forEach(p => {
      p.heading = p.size > body * 1.25;
      const center = (p.x + p.end) / 2;
      p.center = Math.abs(center - pw / 2) < pw * 0.05 && p.x - minX > pw * 0.08;
      p.indent = p.center ? 0 : Math.max(0, p.x - minX);
    });
    return paras;
  }

  async function pageImage(page, scale) {
    const vp = page.getViewport({ scale });
    const c = document.createElement('canvas'); c.width = Math.ceil(vp.width); c.height = Math.ceil(vp.height);
    const ctx = c.getContext('2d'); ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, c.width, c.height);
    await page.render({ canvasContext: ctx, viewport: vp }).promise;
    const blob = await new Promise(r => c.toBlob(r, 'image/png'));
    const out = { bytes: new Uint8Array(await blob.arrayBuffer()), w: c.width, h: c.height };
    c.width = c.height = 1; return out;
  }


  /* ---------- PDF -> .docx blob (flowing / picture modes) ---------- */
  async function pdfToDocx(file, onPage) {
    const D = window.docx;
    await loadPdfjs();
    const pdf = await pdfjsLib.getDocument({ data: new Uint8Array(await file.arrayBuffer()) }).promise;
    if (opts.mode === 'exact') { const r = await PdfLayout.convert(pdf, file, onPage, tick); pdf.destroy(); return r; }
    const first = await pdf.getPage(1), v1 = first.getViewport({ scale: 1 });
    const pageW = Math.round(v1.width * 20), pageH = Math.round(v1.height * 20);   // twips
    const marginTw = 720;
    const children = [];
    let pictures = 0, textPages = 0;
    for (let n = 1; n <= pdf.numPages; n++) {
      const page = n === 1 ? first : await pdf.getPage(n);
      const vp = page.getViewport({ scale: 1 });
      const tc = await page.getTextContent();
      const chars = tc.items.reduce((a, t) => a + (t.str ? t.str.trim().length : 0), 0);
      let first_ = true;
      const pb = () => { const r = first_ && n > 1; first_ = false; return r; };

      if (opts.mode === 'image' || chars < 8) {
        const im = await pageImage(page, 2.5);
        const maxW = (v1.width * 20 - marginTw * 2) / 20 * (96 / 72);      // px at 96dpi
        const wpx = Math.min(maxW, vp.width * 96 / 72), hpx = wpx * im.h / im.w;
        children.push(new D.Paragraph({ pageBreakBefore: pb(), spacing: { before: 0, after: 0 }, children: [new D.ImageRun({ data: im.bytes, transformation: { width: Math.round(wpx), height: Math.round(hpx) } })] }));
        pictures++;
      } else {
        textPages++;
        const paras = pageParagraphs(buildLines(tc.items, vp.height), vp.width);
        paras.forEach(p => {
          const sizeHalfPt = Math.max(16, Math.round(p.size * 2));
          const runs = p.text.split('\t').flatMap((seg, i) => {
            const r = [];
            if (i > 0) r.push(new D.TextRun({ children: [new D.Tab()] }));
            r.push(new D.TextRun({ text: seg, size: sizeHalfPt, bold: p.heading }));
            return r;
          });
          children.push(new D.Paragraph({
            pageBreakBefore: pb(),
            alignment: p.center ? D.AlignmentType.CENTER : D.AlignmentType.LEFT,
            indent: p.indent > 8 ? { left: Math.min(Math.round(p.indent * 20), 4000) } : undefined,
            spacing: { before: Math.min(Math.round(Math.max(0, p.gapBefore - p.size * 1.2) * 12), 400), after: 60, line: 276 },
            children: runs
          }));
        });
        if (first_ && n > 1) children.push(new D.Paragraph({ pageBreakBefore: true, children: [] }));
      }
      onPage && onPage(n, pdf.numPages);
      page.cleanup(); await tick();
    }
    const doc = new D.Document({
      creator: 'PDF Foundry by Kanishka Web Studio', title: file.name.replace(/\.pdf$/i, ''),
      sections: [{ properties: { page: { size: { width: pageW, height: pageH }, margin: { top: marginTw, bottom: marginTw, left: marginTw, right: marginTw } } }, children }]
    });
    const blob = await D.Packer.toBlob(doc);
    pdf.destroy();
    return { blob, pictures, textPages };
  }

  async function convert() {
    if (busy || !files.length) return;
    busy = true; hideAgain(); convertBtn.disabled = true; progressBox.hidden = false;
    const todo = files.slice(), total = todo.length, typed = safeName($('optName').value);
    files.forEach(f => { f.state = ''; f.err = false; });
    try {
      setProgress(0, total, 'Loading…');
      await loadPdfjs(); if (total > 1) await need('jszip');
      const zip = total > 1 ? new JSZip() : null;
      let single = null, pictures = 0;
      for (let i = 0; i < total; i++) {
        const f = todo[i], stem = safeName(f.file.name) || 'document';
        setProgress(i, total, 'File ' + (i + 1) + ' / ' + total + ': reading…'); await tick();
        try {
          const r = await pdfToDocx(f.file, (n, m) => setProgress(i + n / m, total, 'File ' + (i + 1) + ' / ' + total + ': page ' + n + ' / ' + m));
          pictures += r.pictures; f.state = 'done';
          if (zip) zip.file(stem + '.docx', r.blob); else single = { blob: r.blob, name: (typed || stem) + '.docx' };
        } catch (e) {
          console.error(e); f.err = true;
          f.state = /password/i.test(String((e && e.name) + (e && e.message))) ? 'password protected' : 'could not read';
        }
        render();
      }
      if (!files.some(f => !f.err)) throw new Error('none');
      let blob, name;
      if (zip) { setProgress(total, total, 'Packing ZIP…'); await tick(); blob = await zip.generateAsync({ type: 'blob', compression: 'STORE' }); name = (typed || 'word-files') + '.zip'; }
      else { blob = single.blob; name = single.name; }
      progressBox.hidden = true;
      download(blob, name);
      if (pictures && opts.mode !== 'image') toast(pictures + ' page(s) had no usable text, so they were kept as pictures.');
      files = []; reset(); window.scrollTo({ top: 0, behavior: 'smooth' });
    } catch (err) {
      console.error(err); progressBox.hidden = true;
      toast('Could not convert. The PDF may be damaged or password protected.', true);
    }
    busy = false; render();
  }
  convertBtn.onclick = convert;
  window.__tool = { get files() { return files; }, opts, addFiles, convert };
  render();
})();
