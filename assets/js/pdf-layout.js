/* ============================================================
   pdf-layout.js - "Exact layout" PDF to Word
   Rebuilds each page with real Word parts:
     tables (borders, cell colours, merged cells), paragraphs, tab stops,
     pictures, clickable links. No full-page background picture and no text
     frames, so the file is easy to edit and also works in Word dark mode.
   ============================================================ */
window.PdfLayout = (function () {
  'use strict';
  const RES = 3;                                  // picture sharpness (x 72 dpi)
  const tw = pt => Math.round(pt * 20), emu = pt => Math.round(pt * 12700);
  const clean = t => t.replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g, '');
  const ICONY = /^[\s\u0000-\u001F\uE000-\uF8FF\uFFFD]*[\u0000-\u001F\uE000-\uF8FF\uFFFD][\s\u0000-\u001F\uE000-\uF8FF\uFFFD]*$/;
  const SYM = { '\uF0B7': '\u2022', '\uF0A7': '\u25AA', '\uF0D8': '\u27A2', '\uF0FC': '\u2713', '\uF076': '\u2756', '\uF0A8': '\u25CB', '\uF06F': '\u25CB', '\uF0B2': '\u2022' };
  const symFix = t => t.replace(/[\uF000-\uF0FF]/g, c => SYM[c] || '\u2022');
  const hex = v => {
    const m = String(v).match(/^#([0-9a-f]{6})/i); if (m) return m[1].toUpperCase();
    const r = String(v).match(/rgba?\((\d+),\s*(\d+),\s*(\d+)/);
    return r ? [r[1], r[2], r[3]].map(n => Number(n).toString(16).padStart(2, '0')).join('').toUpperCase() : '000000';
  };
  const rgb = a => a.length === 1 ? hex(a[0]) : [a[0], a[1], a[2]].map(n => Math.round(n).toString(16).padStart(2, '0')).join('').toUpperCase();

  /* ---------- fonts ---------- */
  const KNOWN = [[/^TimesNewRoman|^Times/i, 'Times New Roman'], [/^Arial/i, 'Arial'], [/^Helvetica/i, 'Arial'], [/^Calibri/i, 'Calibri'], [/^Cambria/i, 'Cambria'],
    [/^CourierNew|^Courier/i, 'Courier New'], [/^Verdana/i, 'Verdana'], [/^Tahoma/i, 'Tahoma'], [/^Georgia/i, 'Georgia'], [/^Segoe/i, 'Segoe UI'], [/^Trebuchet/i, 'Trebuchet MS'], [/^Garamond/i, 'Garamond'], [/^Consolas/i, 'Consolas']];
  function fontInfo(page, tc, fontName) {
    let f = null; try { f = page.commonObjs.get(fontName); } catch (e) { }
    const n = ((f && f.name) || '').replace(/^[A-Z]{6}\+/, '');
    const st = tc.styles && tc.styles[fontName];
    const bold = /bold|black|heavy|demi/i.test(n) || !!(f && f.bold), italic = /italic|oblique/i.test(n) || !!(f && f.italic);
    let fam = '';
    for (const [re, name] of KNOWN) if (re.test(n)) { fam = name; break; }
    if (!fam) {
      const base = n.split(/[-,]/)[0].replace(/(MT|PS|PSMT)$/i, '');
      if (base && !/^(g_d|f\d|[A-Za-z]?\d+$)/i.test(base) && base.length > 2) fam = base.replace(/([a-z])([A-Z])/g, '$1 $2');
    }
    if (!fam) fam = (f && f.isMonospace) || (st && /mono/i.test(st.fontFamily)) ? 'Courier New' : ((f && f.isSerifFont) || (st && /serif/i.test(st.fontFamily) && !/sans/i.test(st.fontFamily))) ? 'Times New Roman' : 'Arial';
    return { fam, bold, italic };
  }

  /* ---------- draw the page without its text (for pictures) and note the text colours ---------- */
  async function renderPage(page, scale, iconFonts) {
    const vp = page.getViewport({ scale });
    const c = document.createElement('canvas'); c.width = Math.ceil(vp.width); c.height = Math.ceil(vp.height);
    const ctx = c.getContext('2d'); ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, c.width, c.height);
    const rec = [], origFill = ctx.fillText.bind(ctx);
    ctx.fillText = function (t, x, y) {
      if (iconFonts.size && ICONY.test(t) && [...iconFonts].some(f => ctx.font.indexOf(f) >= 0)) { origFill(t, x, y); return; }
      try { const m = ctx.getTransform(); rec.push({ x: (m.a * x + m.c * y + m.e) / scale, y: (m.b * x + m.d * y + m.f) / scale, fill: ctx.fillStyle }); } catch (e) { }
    };
    ctx.strokeText = function () { };
    await page.render({ canvasContext: ctx, viewport: vp }).promise;
    return { canvas: c, rec };
  }
  async function crop(canvas, b) {
    const x = Math.max(0, Math.floor(b.x1 * RES)), y = Math.max(0, Math.floor(b.y1 * RES));
    const w = Math.min(canvas.width - x, Math.ceil(b.x2 * RES) - x), h = Math.min(canvas.height - y, Math.ceil(b.y2 * RES) - y);
    if (w < 2 || h < 2) return null;
    const c = document.createElement('canvas'); c.width = w; c.height = h;
    c.getContext('2d').drawImage(canvas, x, y, w, h, 0, 0, w, h);
    const blob = await new Promise(r => c.toBlob(r, 'image/png'));
    c.width = c.height = 1;
    return { bytes: new Uint8Array(await blob.arrayBuffer()), x: x / RES, y: y / RES, w: w / RES, h: h / RES };
  }

  /* ---------- lines, filled boxes, drawings and pictures on the page ---------- */
  async function readGraphics(page, vp) {
    const O = pdfjsLib.OPS, U = pdfjsLib.Util, list = await page.getOperatorList();
    const hl = [], vl = [], fills = [], draws = [], imgs = [], stack = [];
    let s = { m: vp.transform.slice(), fill: '000000', stroke: '000000', lw: 1 }, path = [];
    const pt = (x, y) => U.applyTransform([x, y], s.m);
    const box = pts => ({ x1: Math.min(...pts.map(p => p[0])), y1: Math.min(...pts.map(p => p[1])), x2: Math.max(...pts.map(p => p[0])), y2: Math.max(...pts.map(p => p[1])) });
    const unit = () => box([pt(0, 0), pt(1, 0), pt(0, 1), pt(1, 1)]);
    const addLine = (a, b, color, w) => {
      if (Math.abs(a[1] - b[1]) < 0.7) hl.push({ p: (a[1] + b[1]) / 2, a: Math.min(a[0], b[0]), b: Math.max(a[0], b[0]), color, w });
      else if (Math.abs(a[0] - b[0]) < 0.7) vl.push({ p: (a[0] + b[0]) / 2, a: Math.min(a[1], b[1]), b: Math.max(a[1], b[1]), color, w });
      else draws.push(box([a, b]));
    };
    const paint = (doFill, doStroke) => {
      for (const sp of path) {
        if (sp.pts.length < 2) continue;
        const b = box(sp.pts), w = b.x2 - b.x1, h = b.y2 - b.y1;
        if (doFill && s.fill !== 'FFFFFF') {
          const rect = !sp.curve && sp.pts.every(p => (Math.abs(p[0] - b.x1) < 0.7 || Math.abs(p[0] - b.x2) < 0.7) && (Math.abs(p[1] - b.y1) < 0.7 || Math.abs(p[1] - b.y2) < 0.7));
          if (h <= 2.6 && w > 5) hl.push({ p: (b.y1 + b.y2) / 2, a: b.x1, b: b.x2, color: s.fill, w: Math.max(h, 0.5) });
          else if (w <= 2.6 && h > 5) vl.push({ p: (b.x1 + b.x2) / 2, a: b.y1, b: b.y2, color: s.fill, w: Math.max(w, 0.5) });
          else if (rect) fills.push(Object.assign(b, { color: s.fill }));
          else draws.push(Object.assign(b, { color: s.fill }));
        }
        if (doStroke && s.stroke !== 'FFFFFF') {
          if (sp.curve) { draws.push(Object.assign(b, { hollow: !doFill, color: s.stroke })); continue; }
          const lw = s.lw * Math.hypot(s.m[0], s.m[1]);
          for (let i = 1; i < sp.pts.length; i++) addLine(sp.pts[i - 1], sp.pts[i], s.stroke, lw || 0.5);
        }
      }
    };
    for (let i = 0; i < list.fnArray.length; i++) {
      const fn = list.fnArray[i], a = list.argsArray[i];
      if (fn === O.save) stack.push(Object.assign({}, s, { m: s.m.slice() }));
      else if (fn === O.restore) s = stack.pop() || s;
      else if (fn === O.transform) s.m = U.transform(s.m, a);
      else if (fn === O.paintFormXObjectBegin) { stack.push(Object.assign({}, s, { m: s.m.slice() })); if (a && a[0]) s.m = U.transform(s.m, a[0]); }
      else if (fn === O.paintFormXObjectEnd) s = stack.pop() || s;
      else if (fn === O.setLineWidth) s.lw = a[0];
      else if (fn === O.setFillRGBColor) s.fill = rgb(a);
      else if (fn === O.setStrokeRGBColor) s.stroke = rgb(a);
      else if (fn === O.constructPath) {
        const ops = a[0], v = a[1]; let k = 0, cur = null;
        const start = (x, y) => { cur = { pts: [pt(x, y)], curve: false }; path.push(cur); };
        for (const op of ops) {
          if (op === O.rectangle) { const x = v[k++], y = v[k++], w = v[k++], h = v[k++]; path.push({ pts: [pt(x, y), pt(x + w, y), pt(x + w, y + h), pt(x, y + h), pt(x, y)], curve: false }); cur = null; }
          else if (op === O.moveTo) start(v[k++], v[k++]);
          else if (op === O.lineTo) { const x = v[k++], y = v[k++]; if (cur) cur.pts.push(pt(x, y)); else start(x, y); }
          else if (op === O.curveTo || op === O.curveTo2 || op === O.curveTo3) { const n = op === O.curveTo ? 6 : 4; for (let j = 0; j < n; j += 2) { const p = pt(v[k++], v[k++]); if (cur) { cur.pts.push(p); cur.curve = true; } } }
          else if (op === O.closePath && cur) cur.pts.push(cur.pts[0]);
        }
      }
      else if (fn === O.fill || fn === O.eoFill) { paint(true, false); path = []; }
      else if (fn === O.stroke || fn === O.closeStroke) { paint(false, true); path = []; }
      else if (fn === O.fillStroke || fn === O.eoFillStroke || fn === O.closeFillStroke || fn === O.closeEOFillStroke) { paint(true, true); path = []; }
      else if (fn === O.endPath) path = [];
      else if (fn === O.paintImageXObject || fn === O.paintInlineImageXObject || fn === O.paintImageMaskXObject || fn === O.paintImageXObjectRepeat) imgs.push(unit());
    }
    return { hl: joinLines(hl), vl: joinLines(vl), fills, draws, imgs };
  }
  function joinLines(list) {
    list.sort((a, b) => a.p - b.p || a.a - b.a);
    const out = [];
    for (const l of list) {
      const m = out.find(o => Math.abs(o.p - l.p) < 1.3 && l.a <= o.b + 2 && l.b >= o.a - 2 && o.color === l.color);
      if (m) { m.a = Math.min(m.a, l.a); m.b = Math.max(m.b, l.b); m.w = Math.max(m.w, l.w); } else out.push(Object.assign({}, l));
    }
    return out;
  }

  /* ---------- tables from crossing lines ---------- */
  const uniq = vals => vals.sort((a, b) => a - b).reduce((o, v) => { if (!o.length || v - o[o.length - 1] > 2.5) o.push(v); return o; }, []);
  function findTables(g) {
    const all = g.hl.map(l => ({ l, h: true })).concat(g.vl.map(l => ({ l, h: false })));
    const up = all.map((_, i) => i), root = i => up[i] === i ? i : (up[i] = root(up[i]));
    for (let i = 0; i < all.length; i++) for (let j = 0; j < all.length; j++) {
      const H = all[i], V = all[j];
      if (H.h && !V.h && V.l.p >= H.l.a - 2.5 && V.l.p <= H.l.b + 2.5 && H.l.p >= V.l.a - 2.5 && H.l.p <= V.l.b + 2.5) up[root(i)] = root(j);
    }
    const groups = {}; all.forEach((e, i) => (groups[root(i)] || (groups[root(i)] = [])).push(e));
    const tables = [];
    Object.values(groups).forEach(gr => {
      const H = gr.filter(e => e.h).map(e => e.l), V = gr.filter(e => !e.h).map(e => e.l);
      const xs = uniq(V.map(l => l.p)), ys = uniq(H.map(l => l.p));
      if (xs.length < 2 || ys.length < 2) return;
      gr.forEach(e => e.l.used = true);
      tables.push(makeTable(xs, ys, H, V, g.fills));
    });
    return tables;
  }
  function makeTable(xs, ys, H, V, fills) {
    const R = ys.length - 1, C = xs.length - 1;
    const hAt = (y, x) => H.find(l => Math.abs(l.p - y) <= 2.5 && x >= l.a - 1 && x <= l.b + 1);
    const vAt = (x, y) => V.find(l => Math.abs(l.p - x) <= 2.5 && y >= l.a - 1 && y <= l.b + 1);
    const taken = ys.slice(1).map(() => new Array(C).fill(false)), rows = [];
    for (let r = 0; r < R; r++) {
      const cells = [];
      for (let c = 0; c < C; c++) {
        if (taken[r][c]) continue;
        const my = (ys[r] + ys[r + 1]) / 2;
        let cs = 1; while (c + cs < C && !taken[r][c + cs] && !vAt(xs[c + cs], my)) cs++;
        let rs = 1;
        while (r + rs < R) { let open = true; for (let k = c; k < c + cs; k++) if (hAt(ys[r + rs], (xs[k] + xs[k + 1]) / 2) || taken[r + rs][k]) open = false; if (!open) break; rs++; }
        for (let i = r; i < r + rs; i++) for (let j = c; j < c + cs; j++) taken[i][j] = true;
        const cell = { x1: xs[c], x2: xs[c + cs], y1: ys[r], y2: ys[r + rs], cs, rs, segs: [] };
        const cx = (cell.x1 + cell.x2) / 2, cy = (cell.y1 + cell.y2) / 2;
        const f = fills.filter(f => cx >= f.x1 && cx <= f.x2 && cy >= f.y1 && cy <= f.y2).pop();
        if (f) { cell.color = f.color; f.used = true; }
        cell.top = hAt(cell.y1, cx); cell.bottom = hAt(cell.y2, cx); cell.left = vAt(cell.x1, cy); cell.right = vAt(cell.x2, cy);
        cells.push(cell);
      }
      rows.push(cells);
    }
    return { xs, ys, rows, x1: xs[0], x2: xs[C], y1: ys[0], y2: ys[R] };
  }

  /* ---------- text pieces ---------- */
  function textSegments(page, tc, rec, vp, iconBoxes) {
    const grid = new Map();
    rec.forEach(r => { const k = Math.round(r.x / 12) + ',' + Math.round(r.y / 12); (grid.get(k) || grid.set(k, []).get(k)).push(r); });
    const colorAt = (x, y, size) => {
      const cx = Math.round(x / 12), cy = Math.round(y / 12); let best = null, bd = Infinity;
      for (let i = -1; i <= 1; i++) for (let j = -1; j <= 1; j++) for (const r of grid.get((cx + i) + ',' + (cy + j)) || []) { const d = Math.hypot(r.x - x, (r.y - y) * 1.6); if (d < bd) { bd = d; best = r; } }
      return best && bd < Math.max(6, size * 0.9) ? hex(best.fill) : '000000';
    };
    const fcache = {}, its = [];
    tc.items.forEach(t => {
      if (t.str === undefined || t.str === '') return;
      const tr = pdfjsLib.Util.transform(vp.transform, t.transform);
      const size = Math.hypot(tr[2], tr[3]) || t.height || 10;
      if (!(size > 1)) return;
      if (ICONY.test(t.str) && !/[\uF000-\uF0FF]/.test(t.str)) { if (t.width > 0) iconBoxes.push({ x1: tr[4], y1: tr[5] - size * 0.95, x2: tr[4] + t.width, y2: tr[5] + size * 0.2 }); return; }
      if (!t.str.trim() && t.width > size * 0.8) return;
      const f = fcache[t.fontName] || (fcache[t.fontName] = fontInfo(page, tc, t.fontName));
      its.push({ s: t.str, x: tr[4], y: tr[5], w: t.width, size, f, color: colorAt(tr[4], tr[5], size) });
    });
    its.sort((a, b) => a.y - b.y || a.x - b.x);
    const lines = [];
    for (const t of its) {
      let L = lines.find(l => Math.abs(l.y - t.y) <= Math.max(1.5, l.size * 0.3));
      if (!L) { L = { y: t.y, size: t.size, parts: [] }; lines.push(L); }
      L.parts.push(t); L.size = Math.max(L.size, t.size);
    }
    return lines;
  }
  /* cut each line into pieces: a new piece after a wide gap or when it crosses into another table cell */
  function cutLines(lines, cellOf, links) {
    const segs = [];
    lines.forEach(L => {
      L.parts.sort((a, b) => a.x - b.x);
      let seg = null, end = 0;
      for (const p of L.parts) {
        const cell = cellOf(p.x + Math.min(p.w / 2, 3), p.y - p.size * 0.3);
        const link = links.find(k => p.x + p.w / 2 >= k.x1 && p.x + p.w / 2 <= k.x2 && p.y - p.size * 0.3 >= k.y1 && p.y - p.size * 0.3 <= k.y2);
        const url = link ? link.url : null;
        const gap = seg ? p.x - end : 0;
        if (!seg || cell !== seg.cell || gap > p.size * 1.0 || gap < -p.size * 2) { if (!p.s.trim()) continue; seg = { x: p.x, y: L.y, size: p.size, runs: [], cell, end: p.x }; segs.push(seg); }
        else if (gap > p.size * 0.12 && !/\s$/.test(seg.runs[seg.runs.length - 1].text) && !/^\s/.test(p.s)) seg.runs[seg.runs.length - 1].text += ' ';
        const last = seg.runs[seg.runs.length - 1];
        if (last && last.fam === p.f.fam && last.bold === p.f.bold && last.italic === p.f.italic && last.color === p.color && last.url === url && Math.abs(last.size - p.size) < 0.4) last.text += p.s;
        else seg.runs.push({ text: p.s, fam: p.f.fam, bold: p.f.bold, italic: p.f.italic, color: p.color, size: p.size, url, x: p.x });
        seg.size = Math.max(seg.size, p.size);
        if (p.s.trim()) seg.end = p.x + p.w;
        end = p.x + p.w;
      }
    });
    segs.forEach(g => {
      while (g.runs.length && !g.runs[g.runs.length - 1].text.trim()) g.runs.pop();
      if (g.runs.length) { const l = g.runs[g.runs.length - 1]; l.text = l.text.replace(/\s+$/, ''); }
    });
    return segs.filter(g => g.runs.some(r => r.text.trim()));
  }

  /* ---------- paragraphs inside one area (the page body or one table cell) ---------- */
  function paragraphs(segs, area) {
    const rows = [];
    segs.sort((a, b) => a.y - b.y || a.x - b.x).forEach(g => {
      let r = rows.find(r => Math.abs(r.y - g.y) <= Math.max(1.5, r.size * 0.3));
      if (!r) { r = { y: g.y, size: g.size, segs: [] }; rows.push(r); }
      r.segs.push(g); r.size = Math.max(r.size, g.size);
    });
    rows.forEach(r => {
      r.segs.sort((a, b) => a.x - b.x); r.x = r.segs[0].x; r.end = r.segs[r.segs.length - 1].end;
      const lg = r.x - area.x1, rg = area.x2 - r.end;
      r.align = 'left';
      if (r.segs[0].bullet) r.x = r.segs[0].bullet.x;
      else if (r.segs.length === 1) {
        if (Math.abs(lg - rg) < (area.cell ? 3 : 6) && lg > (area.cell ? 6 : 30)) r.align = 'center';
        else if (rg < (area.cell ? 16 : 3) && lg > rg * 2 + 12) r.align = 'right';
      }
    });
    const paras = [];
    rows.forEach((r, i) => {
      const P = paras[paras.length - 1], prev = rows[i - 1];
      const bullet = !!r.segs[0].bullet || /^\s*([•●▪■◦]|[-–*]\s|\d+[.)]\s|[a-zA-Z][.)]\s)/.test(r.segs[0].runs[0].text);
      let join = P && !bullet && r.segs.length === 1 && prev.segs.length === 1 && r.align === prev.align &&
        Math.abs(r.size - prev.size) < 0.6 && r.y - prev.y <= r.size * 2.3 && (!P.pitch || Math.abs(r.y - prev.y - P.pitch) < 1.5);
      if (join) join = r.align === 'left' ? Math.abs(r.x - (prev.segs[0].bullet ? prev.segs[0].x : prev.x)) < 2 : r.align === 'center' ? Math.abs((r.x + r.end) - (prev.x + prev.end)) < 6 : Math.abs(r.end - prev.end) < 4;
      if (join) { P.pitch = r.y - prev.y; P.rows.push(r); } else paras.push({ rows: [r], pitch: 0 });
    });
    paras.forEach((p, i) => {
      const f = p.rows[0], next = paras[i + 1];
      let L = p.pitch || f.size * 1.34;
      if (!p.pitch && next) L = Math.max(f.size * 1.05, Math.min(L, next.rows[0].y - f.y));
      p.line = L; p.top = f.y - L * 0.8; p.height = L * p.rows.length;
    });
    return paras;
  }

  function buildRuns(D, g) {
    const out = [];
    let link = null;
    g.runs.forEach(r => {
      const sym = /[\uF000-\uF0FF]/.test(r.text);
      const half = Math.max(2, Math.round(r.size * 2));
      const squeeze = half / 2 > r.size ? -Math.round((half / 2 - r.size) * 0.5 * 20) : 0;   // keep the same width after size rounding
      const run = new D.TextRun({ text: clean(symFix(r.text)), font: sym ? 'Arial' : r.fam, size: half, bold: r.bold, italics: r.italic, color: r.color,
        characterSpacing: squeeze || undefined, underline: r.underline ? { type: D.UnderlineType.SINGLE } : undefined });
      if (!r.url) { link = null; out.push(run); return; }
      if (!link || link.url !== r.url) { link = { url: r.url, runs: [], at: out.length }; out.push(link); }
      link.runs.push(run);
    });
    return out.map(o => o && o.runs ? new D.ExternalHyperlink({ link: o.url, children: o.runs }) : o);
  }

  function wordParagraph(D, p, area, before, extra) {
    const first = p.rows[0], children = [], tabStops = [];
    if (extra) children.push(...extra);
    p.rows.forEach((r, i) => {
      if (i) children.push(new D.TextRun({ break: 1 }));
      r.segs.forEach((g, j) => {
        if (!j && g.bullet) {
          const h = g.runs[0];
          children.push(new D.TextRun({ text: g.bullet.ch, font: 'Arial', size: Math.round(h.size * 2), color: g.bullet.color }), new D.TextRun({ children: [new D.Tab()], size: Math.round(h.size * 2) }));
          tabStops.push({ type: D.TabStopType.LEFT, position: tw(Math.max(0, g.x - area.x1)) });
        }
        if (j) { children.push(new D.TextRun({ children: [new D.Tab()] })); tabStops.push({ type: D.TabStopType.LEFT, position: tw(Math.max(0, g.x - area.x1)) }); }
        children.push(...buildRuns(D, g));
      });
    });
    const align = first.align;
    let indent;
    const lead = first.segs[0].bullet;
    if (lead) indent = { left: tw(Math.max(0, first.segs[0].x - area.x1)), hanging: tw(first.segs[0].x - lead.x), right: -tw(12) };
    else if (align === 'left') indent = { left: tw(Math.max(0, Math.min(...p.rows.map(r => r.x)) - area.x1)), right: -tw(area.cell ? 30 : 30) };
    else if (align === 'right') indent = { right: tw(Math.max(0, area.x2 - first.end)) };
    return new D.Paragraph({
      alignment: align === 'center' ? D.AlignmentType.CENTER : align === 'right' ? D.AlignmentType.RIGHT : D.AlignmentType.LEFT,
      indent, tabStops: tabStops.length ? tabStops : undefined,
      spacing: { before: tw(Math.max(0, before)), after: 0, line: tw(p.line), lineRule: D.LineRuleType.EXACT },
      children
    });
  }
  const spacer = (D, h, extra) => new D.Paragraph({ spacing: { before: 0, after: 0, line: Math.max(20, tw(h)), lineRule: D.LineRuleType.EXACT }, run: { size: 2 }, children: extra || [] });

  function wordTable(D, t, left) {
    const none = { style: D.BorderStyle.NONE, size: 0, color: 'auto' };
    const edge = l => l ? { style: D.BorderStyle.SINGLE, size: Math.max(2, Math.min(48, Math.round(l.w * 8))), color: l.color } : none;
    const rows = t.rows.map((cells, r) => new D.TableRow({
      height: { value: tw(Math.max(1, t.ys[r + 1] - t.ys[r] - 0.75)), rule: D.HeightRule.ATLEAST },
      cantSplit: true,
      children: cells.map(c => {
        const area = { x1: c.x1, x2: c.x2, cell: true }, kids = [];
        let y = c.y1;
        paragraphs(c.segs, area).forEach(p => { const before = Math.max(0, p.top - y); kids.push(wordParagraph(D, p, area, before)); y += before + p.height; });
        if (!kids.length) kids.push(spacer(D, 1));
        return new D.TableCell({
          children: kids, columnSpan: c.cs, rowSpan: c.rs, verticalAlign: D.VerticalAlign.TOP,
          width: { size: tw(c.x2 - c.x1), type: D.WidthType.DXA },
          margins: { marginUnitType: D.WidthType.DXA, top: 0, bottom: 0, left: 0, right: 0 },
          shading: c.color ? { fill: c.color, type: D.ShadingType.CLEAR, color: 'auto' } : undefined,
          borders: { top: edge(c.top), bottom: edge(c.bottom), left: edge(c.left), right: edge(c.right) }
        });
      })
    }));
    return new D.Table({
      rows, layout: D.TableLayoutType.FIXED,
      columnWidths: t.xs.slice(1).map((x, i) => tw(x - t.xs[i])),
      width: { size: tw(t.x2 - t.x1), type: D.WidthType.DXA },
      indent: { size: tw(t.x1 - left), type: D.WidthType.DXA },
      margins: { marginUnitType: D.WidthType.DXA, top: 0, bottom: 0, left: 0, right: 0 },
      borders: { top: none, bottom: none, left: none, right: none, insideHorizontal: none, insideVertical: none }
    });
  }

  const picture = (D, im, behind) => new D.ImageRun({
    type: 'png', data: im.bytes, transformation: { width: im.w * 96 / 72, height: im.h * 96 / 72 },
    floating: { horizontalPosition: { relative: D.HorizontalPositionRelativeFrom.PAGE, offset: emu(im.x) }, verticalPosition: { relative: D.VerticalPositionRelativeFrom.PAGE, offset: emu(im.y) },
      behindDocument: behind, allowOverlap: true, lockAnchor: true, layoutInCell: false, wrap: { type: D.TextWrappingType.NONE } }
  });

  function mergeBoxes(boxes) {
    const out = boxes.map(b => Object.assign({}, b));
    for (let again = true; again;) {
      again = false;
      for (let i = 0; i < out.length && !again; i++) for (let j = i + 1; j < out.length; j++) {
        const a = out[i], b = out[j];
        if (a.x1 <= b.x2 + 1 && b.x1 <= a.x2 + 1 && a.y1 <= b.y2 + 1 && b.y1 <= a.y2 + 1) {
          out[i] = { x1: Math.min(a.x1, b.x1), y1: Math.min(a.y1, b.y1), x2: Math.max(a.x2, b.x2), y2: Math.max(a.y2, b.y2) };
          out.splice(j, 1); again = true; break;
        }
      }
    }
    return out;
  }

  /* ---------- one page ---------- */
  async function buildPage(D, page, tc) {
    const vp = page.getViewport({ scale: 1 }), W = vp.width, Ht = vp.height;
    const okF = new Set(), icoF = new Set();
    tc.items.forEach(t => { if (!t.str || !t.str.trim()) return; (ICONY.test(t.str) ? icoF : okF).add(t.fontName); });
    okF.forEach(f => icoF.delete(f));
    const bg = await renderPage(page, RES, icoF);
    const g = await readGraphics(page, vp);
    const links = (await page.getAnnotations()).filter(a => a.subtype === 'Link' && a.url).map(a => {
      const [p, q] = [pdfjsLib.Util.applyTransform([a.rect[0], a.rect[1]], vp.transform), pdfjsLib.Util.applyTransform([a.rect[2], a.rect[3]], vp.transform)];
      return { url: a.url, x1: Math.min(p[0], q[0]), y1: Math.min(p[1], q[1]), x2: Math.max(p[0], q[0]), y2: Math.max(p[1], q[1]) };
    });
    const tables = findTables(g);
    const inside = (b, x, y) => x >= b.x1 && x <= b.x2 && y >= b.y1 && y <= b.y2;
    const iconBoxes = [];
    const lines = textSegments(page, tc, bg.rec, vp, iconBoxes);
    const cellAt = (x, y) => { for (const t of tables) if (inside(t, x, y)) for (const r of t.rows) for (const c of r) if (inside(c, x, y)) return c; return null; };
    /* a coloured box with text but no border lines becomes a one-cell table */
    g.fills.forEach(f => {
      if (f.used || f.x2 - f.x1 > W * 0.98 && f.y2 - f.y1 > Ht * 0.9 || f.y2 - f.y1 < 8 || f.x2 - f.x1 < 20) return;
      if (tables.some(t => f.x1 < t.x2 && f.x2 > t.x1 && f.y1 < t.y2 && f.y2 > t.y1)) return;
      if (!lines.some(l => l.parts.some(p => p.s.trim() && inside(f, p.x + 1, p.y - p.size * 0.3)))) return;
      f.used = true;
      tables.push({ xs: [f.x1, f.x2], ys: [f.y1, f.y2], x1: f.x1, x2: f.x2, y1: f.y1, y2: f.y2, rows: [[{ x1: f.x1, x2: f.x2, y1: f.y1, y2: f.y2, cs: 1, rs: 1, segs: [], color: f.color }]] });
    });
    const segs = cutLines(lines, cellAt, links);
    /* thin lines right under text = underline */
    g.hl.forEach(l => {
      if (l.used) return;
      segs.forEach(s => {
        if (l.p > s.y - 0.5 && l.p < s.y + s.size * 0.35 && l.a < s.end - 2 && l.b > s.x + 2 && l.b - l.a < s.end - s.x + 8) {
          s.runs.forEach(r => { if (r.x >= l.a - 3 && r.x < l.b - 1) { r.underline = true; l.used = true; } });
        }
      });
    });
    /* small round or square marks just left of a line are list bullets: make them real text */
    const marks = mergeBoxes(g.draws.filter(d => d.x2 - d.x1 <= 7 && d.y2 - d.y1 <= 7));
    const bulleted = new Set();
    marks.forEach(m => {
      const cy = (m.y1 + m.y2) / 2;
      const sg = segs.find(s => !bulleted.has(s) && s.x > m.x2 && s.x - m.x2 < 22 && cy < s.y && cy > s.y - s.size * 0.8);
      if (!sg) return;
      const src = g.draws.filter(d => d.x1 >= m.x1 - 1 && d.x2 <= m.x2 + 1 && d.y1 >= m.y1 - 1 && d.y2 <= m.y2 + 1);
      const hollow = src.every(d => d.hollow);
      sg.bullet = { x: m.x1, ch: hollow ? '\u25E6' : '\u2022', color: (src[0] && src[0].color) || '000000' };
      bulleted.add(sg); src.forEach(d => d.used = true);
    });
    const body = [];
    segs.forEach(s => { if (s.cell) s.cell.segs.push(s); else body.push(s); });

    /* everything that is not text or a table stays as a picture at the same place */
    const lineBox = (l, h) => h ? { x1: l.a, x2: l.b, y1: l.p - l.w / 2 - 0.3, y2: l.p + l.w / 2 + 0.3 } : { y1: l.a, y2: l.b, x1: l.p - l.w / 2 - 0.3, x2: l.p + l.w / 2 + 0.3 };
    const loose = g.draws.filter(d => !d.used).concat(g.fills.filter(f => !f.used && !(f.x2 - f.x1 > W * 0.98 && f.y2 - f.y1 > Ht * 0.9) && !tables.some(t => inside(t, (f.x1 + f.x2) / 2, (f.y1 + f.y2) / 2))),
      g.hl.filter(l => !l.used).map(l => lineBox(l, true)), g.vl.filter(l => !l.used).map(l => lineBox(l, false)));
    const boxes = g.imgs.concat(mergeBoxes(loose), iconBoxes);
    const pics = [];
    for (const b of boxes) {
      const im = await crop(bg.canvas, b); if (!im) continue;
      const big = im.w * im.h > W * Ht * 0.6;
      const underText = segs.some(s => inside(b, (s.x + s.end) / 2, s.y - s.size * 0.3));
      pics.push(picture(D, im, big || underText));
    }
    bg.canvas.width = bg.canvas.height = 1;

    /* put the body together from top to bottom */
    const xsAll = body.map(s => s.x).concat(tables.map(t => t.x1)), xeAll = body.map(s => s.end).concat(tables.map(t => t.x2));
    const left = xsAll.length ? Math.max(0, Math.min(...xsAll)) : 36, right = xeAll.length ? Math.min(W, Math.max(...xeAll)) : W - 36;
    const area = { x1: left, x2: right };
    const blocks = paragraphs(body, area).map(p => ({ top: p.top, p })).concat(tables.map(t => ({ top: t.y1, t }))).sort((a, b) => a.top - b.top);
    const marginTop = Math.max(0, Math.min(blocks.length ? blocks[0].top : 36, Ht - 36));
    const children = [];
    let y = marginTop, anchor = pics.splice(0), lastTable = false;
    blocks.forEach(b => {
      const gap = b.top - y;
      if (b.p) { const before = Math.max(0, gap); children.push(wordParagraph(D, b.p, area, before, anchor.length ? anchor.splice(0) : null)); y += before + b.p.height; lastTable = false; }
      else {
        if (gap >= 1 || lastTable || anchor.length) { const h = Math.max(1, gap); children.push(spacer(D, h, anchor.splice(0))); y += h; }
        children.push(wordTable(D, b.t, left)); y += b.t.y2 - b.t.y1; lastTable = true;
      }
    });
    if (lastTable || anchor.length || !children.length) children.push(spacer(D, 1, anchor.splice(0)));
    return {
      properties: { page: { size: { width: tw(W), height: tw(Ht) }, margin: { top: tw(marginTop), bottom: 0, left: tw(left), right: tw(Math.max(0, W - right - 14)), header: 0, footer: 0 } } },
      children
    };
  }

  /* a page with no usable text (scan, photo) is kept as one picture */
  async function picturePage(D, page) {
    const vp = page.getViewport({ scale: 1 }), r = page.getViewport({ scale: 2.5 });
    const c = document.createElement('canvas'); c.width = Math.ceil(r.width); c.height = Math.ceil(r.height);
    const ctx = c.getContext('2d'); ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, c.width, c.height);
    await page.render({ canvasContext: ctx, viewport: r }).promise;
    const blob = await new Promise(res => c.toBlob(res, 'image/png'));
    c.width = c.height = 1;
    const im = { bytes: new Uint8Array(await blob.arrayBuffer()), x: 0, y: 0, w: vp.width, h: vp.height };
    return { properties: { page: { size: { width: tw(vp.width), height: tw(vp.height) }, margin: { top: 0, bottom: 0, left: 0, right: 0, header: 0, footer: 0 } } }, children: [spacer(D, 1, [picture(D, im, true)])] };
  }

  const badText = items => {
    let all = 0, bad = 0;
    items.forEach(t => { if (!t.str) return; for (const ch of t.str) { all++; if (/[\uE000-\uF8FF\uFFFD\u0000-\u0008]/.test(ch)) bad++; } });
    return all > 0 && bad / all > 0.04;
  };

  async function convert(pdf, file, onPage, tick) {
    const D = window.docx, sections = [];
    let textPages = 0, pictures = 0;
    for (let n = 1; n <= pdf.numPages; n++) {
      const page = await pdf.getPage(n);
      const tc = await page.getTextContent();
      if (tc.items.some(t => t.str && t.str.trim()) && !badText(tc.items)) { sections.push(await buildPage(D, page, tc)); textPages++; }
      else { sections.push(await picturePage(D, page)); pictures++; }
      onPage && onPage(n, pdf.numPages);
      page.cleanup(); await tick();
    }
    const doc = new D.Document({ creator: 'PDF Foundry by Kanishka Web Studio', title: file.name.replace(/\.pdf$/i, ''), sections });
    return { blob: await D.Packer.toBlob(doc), pictures, textPages };
  }
  return { convert };
})();
