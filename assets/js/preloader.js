/* ============================================================
   preloader.js - the loading screen (own file)
   Put <body data-scene="..."> and this script right after <body>.
   scenes: home | image-to-pdf | word-to-pdf | pdf-to-word
   Each scene plays its own animation. Style: css/preloader.css
   ============================================================ */
(function () {
  'use strict';
  const body = document.body;
  const scene = body.dataset.scene || 'home';

  const SCENES = {
    'home':         { tag: 'Free · Private · Fast', status: 'Loading PDF tools' },
    'image-to-pdf': { src: 'img',  dst: 'pdf',  tag: 'Image to PDF', status: 'Preparing Image to PDF' },
    'word-to-pdf':  { src: 'word', dst: 'pdf',  tag: 'Word to PDF',  status: 'Preparing Word to PDF' },
    'pdf-to-word':  { src: 'pdf',  dst: 'word', tag: 'PDF to Word',  status: 'Preparing PDF to Word' }
  };
  const cfg = SCENES[scene] || SCENES.home;

  /* ---- little drawing helpers (SVG strings) ---- */
  const COLORS = { pdf: ['#ff6b57', '#e5342d', 'PDF'], word: ['#3b82f6', '#1d4ed8', 'W'] };

  function doc(x, y, kind, delay, cls) {
    const c = COLORS[kind];
    const lines = [0, 1, 2, 3, 4].map(i =>
      '<rect class="ld-line" style="--d:' + (delay + 0.5 + i * 0.22) + 's" x="' + (x + 14) + '" y="' + (y + 78 + i * 15) +
      '" width="' + (i === 4 ? 46 : 92) + '" height="6" rx="3" fill="#cfd9f2"/>').join('');
    return '<g class="ld-pop ' + (cls || '') + '" style="--d:' + delay + 's">' +
      '<path d="M' + (x + 10) + ' ' + y + 'H' + (x + 88) + 'L' + (x + 120) + ' ' + (y + 32) + 'V' + (y + 140) + 'Q' + (x + 120) + ' ' + (y + 150) + ' ' + (x + 110) + ' ' + (y + 150) +
      'H' + (x + 10) + 'Q' + x + ' ' + (y + 150) + ' ' + x + ' ' + (y + 140) + 'V' + (y + 10) + 'Q' + x + ' ' + y + ' ' + (x + 10) + ' ' + y + 'Z" fill="#f4f7ff"/>' +
      '<path d="M' + (x + 88) + ' ' + y + 'V' + (y + 24) + 'Q' + (x + 88) + ' ' + (y + 32) + ' ' + (x + 96) + ' ' + (y + 32) + 'H' + (x + 120) + 'Z" fill="#cdd8f5"/>' +
      '<rect x="' + (x + 12) + '" y="' + (y + 14) + '" width="' + (kind === 'pdf' ? 58 : 40) + '" height="30" rx="8" fill="' + c[0] + '"/>' +
      '<text x="' + (x + 12 + (kind === 'pdf' ? 29 : 20)) + '" y="' + (y + 36) + '" text-anchor="middle" fill="#fff" font-family="Archivo,Arial Black,sans-serif" font-weight="900" font-size="' + (kind === 'pdf' ? 17 : 22) + '">' + c[2] + '</text>' +
      '</g>' + lines;
  }

  function photos(x, y) {
    const defs = ['#22d3ee', '#fbbf24', '#34d399'];
    return [0, 1, 2].map(i =>
      '<g class="ld-pop ld-photo" style="--d:' + (i * 0.18) + 's;--r:' + (i * 7 - 7) + 'deg"><g transform="translate(' + (x + i * 14) + ' ' + (y + i * 8) + ')">' +
      '<rect width="96" height="118" rx="10" fill="#f4f7ff"/><rect x="7" y="7" width="82" height="86" rx="6" fill="' + defs[i] + '"/>' +
      '<circle cx="68" cy="28" r="8" fill="#fff" opacity=".9"/><path d="M7 93L34 55L52 76L64 64L89 93Z" fill="#fff" opacity=".45"/>' +
      '<rect x="14" y="100" width="46" height="6" rx="3" fill="#cfd9f2"/></g></g>').join('');
  }

  function convertScene() {
    return '<svg class="ld-scene" viewBox="0 0 440 300" aria-hidden="true"><defs>' +
      '<linearGradient id="ldG" x1="0" y1="0" x2="1" y2="1"><stop offset="0" stop-color="#2563eb"/><stop offset="1" stop-color="#22d3ee"/></linearGradient></defs>' +
      '<g class="ld-ring"><circle cx="220" cy="150" r="140" fill="none" stroke="#3b82f6" stroke-opacity=".3" stroke-dasharray="3 9"/><circle cx="220" cy="10" r="5" fill="#22d3ee"/></g>' +
      '<g class="ld-float">' +
      (cfg.src === 'img' ? photos(46, 78) : doc(40, 70, cfg.src, 0)) +
      '<path class="ld-track" d="M184 148H256" stroke="url(#ldG)" stroke-width="3" stroke-dasharray="4 8" stroke-linecap="round"/>' +
      '<g class="ld-hub"><circle cx="220" cy="148" r="24" fill="#0a1540" stroke="url(#ldG)" stroke-width="3"/><path d="M210 148h20M224 140l8 8-8 8" fill="none" stroke="#fff" stroke-width="3.5" stroke-linecap="round" stroke-linejoin="round"/></g>' +
      '<rect class="ld-packet" style="--d:0s" x="186" y="143" width="10" height="10" rx="3" fill="#22d3ee"/>' +
      '<rect class="ld-packet" style="--d:.45s" x="186" y="143" width="10" height="10" rx="3" fill="#7cabff"/>' +
      '<rect class="ld-packet" style="--d:.9s" x="186" y="143" width="10" height="10" rx="3" fill="#fff"/>' +
      doc(278, 70, cfg.dst, 0.55, 'ld-dst') +
      '<g class="ld-pop" style="--d:2.1s"><circle cx="396" cy="66" r="20" fill="#28c840"/><path d="M387 66L393 72L405 59" fill="none" stroke="#fff" stroke-width="5" stroke-linecap="round" stroke-linejoin="round"/></g>' +
      '</g>' +
      '<g fill="#7ee7ff"><path class="ld-star" style="--d:0s" d="M58 40 Q60 46 66 48 Q60 50 58 56 Q56 50 50 48 Q56 46 58 40Z"/><path class="ld-star" style="--d:.7s" d="M404 140 Q406 145 411 147 Q406 149 404 154 Q402 149 397 147 Q402 145 404 140Z"/><path class="ld-star" style="--d:1.2s" d="M110 262 Q112 267 117 269 Q112 271 110 276 Q108 271 103 269 Q108 267 110 262Z"/></g>' +
      '</svg>';
  }

  /* home: three file types orbit around the studio logo */
  function homeScene() {
    const orbit = (label, col, i) =>
      '<g class="ld-orbit" style="--o:' + (i * 120) + 'deg"><g transform="translate(0 -96)"><g class="ld-up"><rect x="-26" y="-32" width="52" height="64" rx="9" fill="#f4f7ff"/>' +
      '<rect x="-20" y="-26" width="' + (label.length > 2 ? 36 : 26) + '" height="20" rx="6" fill="' + col + '"/>' +
      '<text x="' + (-20 + (label.length > 2 ? 18 : 13)) + '" y="-11" text-anchor="middle" fill="#fff" font-family="Archivo,Arial Black,sans-serif" font-weight="900" font-size="' + (label.length > 2 ? 11 : 14) + '">' + label + '</text>' +
      '<rect x="-20" y="2" width="40" height="5" rx="2.5" fill="#cfd9f2"/><rect x="-20" y="12" width="40" height="5" rx="2.5" fill="#cfd9f2"/><rect x="-20" y="22" width="22" height="5" rx="2.5" fill="#cfd9f2"/></g></g></g>';
    return '<svg class="ld-scene" viewBox="0 0 440 300" aria-hidden="true"><defs>' +
      '<linearGradient id="ldG" x1="0" y1="0" x2="1" y2="1"><stop offset="0" stop-color="#2563eb"/><stop offset="1" stop-color="#22d3ee"/></linearGradient></defs>' +
      '<g class="ld-ring"><circle cx="220" cy="150" r="140" fill="none" stroke="#3b82f6" stroke-opacity=".3" stroke-dasharray="3 9"/><circle cx="220" cy="10" r="5" fill="#22d3ee"/></g>' +
      '<circle cx="220" cy="150" r="96" fill="none" stroke="url(#ldG)" stroke-opacity=".5" stroke-width="1.5"/>' +
      '<g transform="translate(220 150)">' + orbit('JPG', '#fbbf24', 0) + orbit('W', '#3b82f6', 1) + orbit('PDF', '#ff6b57', 2) + '</g>' +
      '<g class="ld-pop" style="--d:.1s"><rect x="186" y="116" width="68" height="68" rx="18" fill="url(#ldG)"/><path d="M204 128H226L236 138V172H204Z" fill="#fff"/><path d="M226 128V138H236Z" fill="#bcd2ff"/><path d="M213 162V146H220.5a4.5 4.5 0 0 1 0 9H213" fill="none" stroke="#2563eb" stroke-width="4" stroke-linecap="round" stroke-linejoin="round"/></g>' +
      '</svg>';
  }

  const word = (t, from, color) => '<b class="word">' + [...t].map((ch, i) => '<span' + (color ? ' class="c"' : '') + ' style="--i:' + (from + i) + '">' + ch + '</span>').join('') + '</b>';

  const html =
    '<div id="pdfLoader" role="status" aria-live="polite">' +
    (scene === 'home' ? homeScene() : convertScene()) +
    '<div class="ld-title" aria-label="PDF Foundry">' + word('PDF', 0) + word('Foundry', 3, 1) + '</div>' +
    '<div class="ld-tag">' + cfg.tag + '</div>' +
    '<div class="ld-line-bar"><div id="ldBar"></div></div>' +
    '<div class="ld-status"><span id="ldText">' + cfg.status + '…</span> <b id="ldPercent">0%</b></div></div>';
  body.insertAdjacentHTML('afterbegin', html);

  /* ---- progress: stays until the page loaded AND the animation played ---- */
  const el = document.getElementById('pdfLoader');
  const bar = document.getElementById('ldBar'), pct = document.getElementById('ldPercent'), txt = document.getElementById('ldText');
  let seen = false;
  try { seen = sessionStorage.getItem('kws-pdf-seen-' + scene) === '1'; } catch (e) { }
  const MIN = seen ? 1500 : 2400;
  const MAX = 12000;
  const t0 = performance.now();
  let loaded = document.readyState === 'complete', done = false, last = -1;
  window.addEventListener('load', () => { loaded = true; });

  function finish() {
    setTimeout(() => {
      el.classList.add('hide'); setTimeout(function () { if (el.parentNode) el.parentNode.removeChild(el); }, 900);
      body.classList.add('page-ready');
      try { sessionStorage.setItem('kws-pdf-seen-' + scene, '1'); } catch (e) { }
      setTimeout(() => el.remove(), 700);
    }, 200);
  }
  function frame(now) {
    const t = now - t0;
    const fin = (loaded && t >= MIN) || t >= MAX;
    let r = Math.min(0.99, t / MIN);
    r = 1 - Math.pow(1 - r, 1.6);
    const p = fin ? 100 : Math.round(r * 99);
    bar.style.transform = 'scaleX(' + (fin ? 1 : r) + ')';
    if (p !== last) {
      last = p; pct.textContent = p + '%';
      txt.textContent = p < 100 ? (p < 60 ? cfg.status : 'Almost ready') + '…' : 'Ready 👋';
    }
    if (fin) { if (!done) { done = true; finish(); } return; }
    requestAnimationFrame(frame);
  }
  requestAnimationFrame(frame);
})();
