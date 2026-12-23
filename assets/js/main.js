/* ============================================================
   main.js  -  CODE USED ON ALL PAGES
   (home.js, about.js ... only hold page-specific code)

   Contents:
     1. (preloader moved to preloader.js)
     2. Navbar changes after scrolling
     3. Scroll reveal animations
     4. Counter animation
     5. Scroll bar + floating WhatsApp + back-to-top
     6. Technology ticker
     7. 3D tilt cards + mouse glow
     8. Footer year
   ============================================================ */

/* Your WhatsApp number (also used by contact.js) */
const WHATSAPP_NUMBER = '94756270025';

function whatsappLink(message) {
  return 'https://wa.me/' + WHATSAPP_NUMBER + '?text=' + encodeURIComponent(message);
}

document.documentElement.classList.add('js');

/* Preloader lives in preloader.js (own file) */

/* ── Shared helper: run a function at most once per frame while scrolling ── */
const scrollTasks = [];
let scrollQueued = false;
function onScrollFrame(fn) {
  scrollTasks.push(fn);
  fn();
}
window.addEventListener('scroll', () => {
  if (scrollQueued) return;
  scrollQueued = true;
  requestAnimationFrame(() => {
    scrollQueued = false;
    scrollTasks.forEach(fn => fn());
  });
}, { passive: true });

/* ── 2. Navbar changes after scrolling ── */
const mainNav = document.getElementById('mainNav');
let navScrolled = null;
onScrollFrame(() => {
  const now = window.scrollY > 60;
  if (now !== navScrolled) { navScrolled = now; mainNav.classList.toggle('scrolled', now); }
});

/* close the side menu if the screen becomes desktop size */
window.matchMedia('(min-width: 1200px)').addEventListener('change', e => {
  const side = document.getElementById('sideNav');
  if (e.matches && window.bootstrap && side.classList.contains('show')) {
    bootstrap.Offcanvas.getOrCreateInstance(side).hide();
  }
});

/* ── 3. Scroll reveal animations ── */
const revealObserver = new IntersectionObserver(entries => {
  entries.forEach(entry => {
    if (!entry.isIntersecting) return;
    const el = entry.target;
    el.classList.add('visible');
    revealObserver.unobserve(el);
    // remove the helper classes afterwards so hover effects work normally
    setTimeout(() => el.classList.remove('reveal', 'reveal-left', 'reveal-right', 'delay-100', 'delay-200', 'delay-300'), 1300);
  });
}, { threshold: 0.12 });
document.querySelectorAll('.reveal, .reveal-left, .reveal-right, .reveal-zoom').forEach(el => revealObserver.observe(el));

/* ── 4. Counter animation ── */
const counterObserver = new IntersectionObserver(entries => {
  entries.forEach(entry => {
    if (!entry.isIntersecting) return;
    const el = entry.target;
    const target = Number(el.dataset.target);
    const start = performance.now();
    function step(now) {
      const progress = Math.min(1, (now - start) / 1600);
      el.textContent = Math.round(target * progress);
      if (progress < 1) requestAnimationFrame(step);
    }
    requestAnimationFrame(step);
    counterObserver.unobserve(el);
  });
}, { threshold: 0.5 });
document.querySelectorAll('.count-up').forEach(el => counterObserver.observe(el));

/* ── 5. Scroll bar + floating buttons (made here so HTML is not repeated) ── */
document.body.insertAdjacentHTML('beforeend',
  '<div id="scrollBar"></div>' +
  '<a class="float-whatsapp" target="_blank" rel="noopener" aria-label="Chat on WhatsApp"><i class="bi bi-whatsapp"></i></a>' +
  '<button type="button" class="back-top" aria-label="Back to top"><i class="bi bi-arrow-up"></i></button>');

document.querySelector('.float-whatsapp').href = whatsappLink('👋 Hello! Kanishka Web Studio... 💻 I saw your PDF tools and I would like a website.');
const scrollBar = document.getElementById('scrollBar');
const backTop = document.querySelector('.back-top');
backTop.addEventListener('click', () => window.scrollTo({ top: 0, behavior: 'smooth' }));

let pageHeight = 0, backTopShown = null;
function paintScroll() {
  const max = pageHeight - window.innerHeight;
  const done = max <= 0 ? 0 : window.scrollY >= max - 2 ? 1 : window.scrollY / max;
  scrollBar.style.transform = 'scaleX(' + done + ')';
  const show = window.scrollY > 500;
  if (show !== backTopShown) { backTopShown = show; backTop.classList.toggle('show', show); }
}
/* the page height changes while scrolling (sections render late), so keep measuring it */
function measurePage() { pageHeight = document.documentElement.scrollHeight; paintScroll(); }
measurePage();
window.addEventListener('load', measurePage);
window.addEventListener('resize', measurePage);
if ('ResizeObserver' in window) new ResizeObserver(measurePage).observe(document.body);
onScrollFrame(paintScroll);

/* ── 6. Technology ticker: copy the items once so it loops forever ── */
document.querySelectorAll('.marquee-track').forEach(track => {
  track.innerHTML += track.innerHTML;
});

/* ── 6b. Pause endless animations while they are off screen (saves CPU/GPU) ── */
if ('IntersectionObserver' in window) {
  const loopObserver = new IntersectionObserver(entries => {
    entries.forEach(e => e.target.classList.toggle('is-offscreen', !e.isIntersecting));
  }, { rootMargin: '80px' });
  document.querySelectorAll('.marquee-track, .photo-box, .cta-box, .float-chip, .code-window, .page-hero, .hero-bg, .float-whatsapp')
    .forEach(el => loopObserver.observe(el));
}

/* ── 7. 3D tilt cards + mouse glow (only with a real mouse) ── */
const hasMouse = window.matchMedia('(hover: hover) and (pointer: fine)').matches;
const calm = window.matchMedia('(prefers-reduced-motion: reduce)').matches;

if (hasMouse && !calm) {
  document.querySelectorAll('.tilt').forEach(card => {
    let frameId = 0, tx = 0, ty = 0;
    function paint() {
      frameId = 0;
      card.style.transform = `perspective(800px) rotateX(${-ty * 8}deg) rotateY(${tx * 8}deg) translateY(-6px)`;
    }
    card.addEventListener('mousemove', e => {
      const box = card.getBoundingClientRect();
      tx = (e.clientX - box.left) / box.width - 0.5;
      ty = (e.clientY - box.top) / box.height - 0.5;
      if (!frameId) frameId = requestAnimationFrame(paint);
    }, { passive: true });
    card.addEventListener('mouseleave', () => {
      if (frameId) { cancelAnimationFrame(frameId); frameId = 0; }
      card.style.transform = '';
    });
  });

  /* (the mouse-follow balls were removed) */
}

/* ── 8. Footer year ── */
document.querySelectorAll('.year').forEach(el => { el.textContent = new Date().getFullYear(); });
