/* home.js - HOME PAGE ONLY: hero slider, typing code window, floating particles */

/* ── 1. Hero slider ──
   The new photo gets "active" (comes forward), the old one gets "last-active" (fades back).
   To add more photos just add more <img class="slide"> lines in index.html. */
(function () {
  const slides = document.querySelectorAll('.hero-bg .slide');
  const texts = document.querySelectorAll('.hero-copy-slide');
  const SLIDE_TIME = 5000;   // milliseconds
  let current = 0;

  function nextSlide() {
    slides.forEach(slide => slide.classList.remove('last-active'));
    slides[current].classList.remove('active');
    slides[current].classList.add('last-active');
    current = (current + 1) % slides.length;
    slides[current].classList.add('active');
    texts.forEach((text, i) => text.classList.toggle('active', i === current % texts.length));
  }

  // start the slideshow only after the loading screen is gone
  const waitReady = setInterval(() => {
    if (document.body.classList.contains('page-ready')) {
      clearInterval(waitReady);
      setInterval(nextSlide, SLIDE_TIME);
    }
  }, 100);
})();

/* ── 3. Floating particles behind the hero ── */
(function () {
  const canvas = document.getElementById('particles');
  if (window.matchMedia('(prefers-reduced-motion: reduce)').matches) return;
  const ctx = canvas.getContext('2d');
  let dots = [];
  let visible = true;
  let tick = 0;

  function resize() {
    canvas.width = canvas.offsetWidth;
    canvas.height = canvas.offsetHeight;
    const count = canvas.width < 768 ? 20 : 44;
    dots = Array.from({ length: count }, () => ({
      x: Math.random() * canvas.width,
      y: Math.random() * canvas.height,
      vx: (Math.random() - 0.5) * 0.35,
      vy: (Math.random() - 0.5) * 0.35,
      r: Math.random() * 2 + 0.6
    }));
  }

  /* the dots drift slowly, so 30 drawings a second look the same and cost half as much.
     Lines of the same strength are drawn together, which is far cheaper than one by one. */
  const SHADES = 6;
  function draw() {
    requestAnimationFrame(draw);
    if (++tick % 2 || !visible || document.hidden || !document.body.classList.contains('page-ready')) return;
    const w = canvas.width, h = canvas.height;
    ctx.clearRect(0, 0, w, h);
    ctx.fillStyle = 'rgba(56,189,248,.7)';
    ctx.beginPath();
    dots.forEach(d => {
      d.x = (d.x + d.vx * 2 + w) % w;
      d.y = (d.y + d.vy * 2 + h) % h;
      ctx.moveTo(d.x + d.r, d.y);
      ctx.arc(d.x, d.y, d.r, 0, Math.PI * 2);
    });
    ctx.fill();
    const paths = Array.from({ length: SHADES }, () => new Path2D());
    for (let i = 0; i < dots.length; i++) {
      for (let j = i + 1; j < dots.length; j++) {
        const dx = dots[i].x - dots[j].x, dy = dots[i].y - dots[j].y;
        const sq = dx * dx + dy * dy;
        if (sq >= 14400) continue;
        const path = paths[Math.min(SHADES - 1, Math.floor((1 - Math.sqrt(sq) / 120) * SHADES))];
        path.moveTo(dots[i].x, dots[i].y);
        path.lineTo(dots[j].x, dots[j].y);
      }
    }
    paths.forEach((path, k) => {
      ctx.strokeStyle = `rgba(56,189,248,${0.18 * (k + 0.5) / SHADES})`;
      ctx.stroke(path);
    });
  }

  new IntersectionObserver(e => { visible = e[0].isIntersecting; }).observe(canvas);
  window.addEventListener('resize', resize);
  resize();
  draw();
})();

