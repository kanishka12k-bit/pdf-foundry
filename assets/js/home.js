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

  function draw() {
    if (visible && !document.hidden && document.body.classList.contains('page-ready')) {
      ctx.clearRect(0, 0, canvas.width, canvas.height);
      dots.forEach((d, i) => {
        d.x = (d.x + d.vx + canvas.width) % canvas.width;
        d.y = (d.y + d.vy + canvas.height) % canvas.height;
        ctx.fillStyle = 'rgba(56,189,248,.7)';
        ctx.beginPath();
        ctx.arc(d.x, d.y, d.r, 0, Math.PI * 2);
        ctx.fill();
        for (let j = i + 1; j < dots.length; j++) {
          const dx = d.x - dots[j].x, dy = d.y - dots[j].y;
          const sq = dx * dx + dy * dy;                       // no square root unless needed
          if (sq < 14400) {
            ctx.strokeStyle = `rgba(56,189,248,${0.18 * (1 - Math.sqrt(sq) / 120)})`;
            ctx.beginPath();
            ctx.moveTo(d.x, d.y);
            ctx.lineTo(dots[j].x, dots[j].y);
            ctx.stroke();
          }
        }
      });
    }
    requestAnimationFrame(draw);
  }

  new IntersectionObserver(e => { visible = e[0].isIntersecting; }).observe(canvas);
  window.addEventListener('resize', resize);
  resize();
  draw();
})();

