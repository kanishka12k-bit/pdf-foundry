/* ============================================================
   tool-common.js - small helpers shared by the 3 tool pages
   (toast, download, file drop, loading extra libraries)
   ============================================================ */
window.Tool = (function () {
  'use strict';
  const $ = id => document.getElementById(id);

  function toast(msg, err) {
    let box = $('toastBox');
    if (!box) { box = document.createElement('div'); box.id = 'toastBox'; document.body.appendChild(box); }
    const d = document.createElement('div');
    d.className = 'toast-msg' + (err ? ' err' : '');
    d.textContent = msg;
    box.appendChild(d);
    setTimeout(() => { d.style.opacity = 0; d.style.transition = 'opacity .4s'; setTimeout(() => d.remove(), 450); }, err ? 5000 : 2800);
  }
  const tick = () => new Promise(r => setTimeout(r, 0));
  const fmtSize = b => b > 1048576 ? (b / 1048576).toFixed(2) + ' MB' : Math.max(1, Math.round(b / 1024)) + ' KB';
  /* file names: keep every language (Sinhala marks too), only remove characters Windows does not allow */
  const safeName = s => (s || '').replace(/[\\/:*?"<>|\u0000-\u001F]+/g, '').replace(/\.(pdf|docx?|zip)$/i, '').replace(/\s+/g, ' ').trim().replace(/^\.+|\.+$/g, '').slice(0, 80);

  /* download at once; keeps a link so the person can download again */
  let lastUrl = null;
  function download(blob, name) {
    if (lastUrl) URL.revokeObjectURL(lastUrl);
    lastUrl = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = lastUrl; a.download = name; a.style.display = 'none';
    document.body.appendChild(a); a.click(); a.remove();
    const again = $('dlAgain');
    if (again) { again.href = lastUrl; again.download = name; again.hidden = false; again.textContent = 'Downloaded ' + name + '. Did it not start? Click here to download again.'; }
    toast('Downloaded: ' + name + ' (' + fmtSize(blob.size) + ')');
  }
  function hideAgain() { const a = $('dlAgain'); if (a) a.hidden = true; }

  function loadScript(src) {
    return new Promise((res, rej) => {
      const s = document.createElement('script');
      s.src = src; s.onload = res; s.onerror = () => rej(new Error('Could not load ' + src));
      document.head.appendChild(s);
    });
  }

  /* drag and drop files on the whole page + click on the drop zone */
  /* heavy libraries are loaded only when they are needed (faster first load) */
  const LIBS = {
    pdflib: ['vendor/pdf-lib.min.js'], jszip: ['vendor/jszip.min.js'],
    docxprev: ['vendor/docx-preview.min.js', 'vendor/html2canvas.min.js'],
    pdfjs: ['vendor/pdf.min.js'], docx: ['vendor/docx.min.js'], heic: ['vendor/heic2any.min.js']
  };
  const loaded = {};
  function need(...names) {
    return Promise.all(names.map(n => loaded[n] || (loaded[n] = Promise.all(LIBS[n].map(f => loadScript('./assets/js/' + f))))));
  }

  /* drag to reorder: mouse = drag at once, touch = press the grip (instant) or press and hold the card */
  const coarse = window.matchMedia('(pointer: coarse)').matches;
  function sortable(el, opt) {
    const s = new Sortable(el, Object.assign({
      animation: 180, ghostClass: 'sortable-ghost', chosenClass: 'sortable-chosen', dragClass: 'sortable-drag',
      delay: 160, delayOnTouchOnly: true, touchStartThreshold: 6, fallbackTolerance: 4,
      forceFallback: coarse, fallbackOnBody: true, scroll: true, scrollSensitivity: 90, scrollSpeed: 14,
      onChoose() { if (navigator.vibrate) try { navigator.vibrate(12); } catch (e) { } }
    }, opt));
    const pick = e => { s.option('delay', e.target.closest && e.target.closest('.grip') ? 0 : 160); };
    el.addEventListener('pointerdown', pick, true);
    el.addEventListener('touchstart', pick, { capture: true, passive: true });
    return s;
  }

  function wireDrop({ dropzone, input, onFiles }) {
    dropzone.addEventListener('click', e => { if (!e.target.closest('button')) input.click(); });
    const pick = dropzone.querySelector('[data-pick]');
    if (pick) pick.addEventListener('click', e => { e.stopPropagation(); input.click(); });
    dropzone.addEventListener('keydown', e => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); input.click(); } });
    input.addEventListener('change', () => { if (input.files.length) onFiles([...input.files]); input.value = ''; });
    const has = e => e.dataTransfer && [...e.dataTransfer.types].includes('Files');
    ['dragenter', 'dragover'].forEach(ev => window.addEventListener(ev, e => { if (has(e)) { e.preventDefault(); dropzone.classList.add('over'); } }));
    ['dragleave', 'drop'].forEach(ev => window.addEventListener(ev, e => { if (ev === 'dragleave' && e.relatedTarget) return; dropzone.classList.remove('over'); }));
    window.addEventListener('drop', e => { if (has(e) && e.dataTransfer.files.length) { e.preventDefault(); onFiles([...e.dataTransfer.files]); } });
  }

  function setProgress(done, total, text) {
    const bar = $('pbBar'), t = $('pbText');
    if (bar) bar.style.width = (total ? done / total * 100 : 0) + '%';
    if (t) t.textContent = text || ('Converting ' + done + ' / ' + total + '…');
  }

  return { $, toast, tick, fmtSize, safeName, download, hideAgain, loadScript, need, sortable, wireDrop, setProgress };
})();
