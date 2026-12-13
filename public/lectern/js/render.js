/* Lectern — slide renderer.
 * Builds DOM for a slide in a 1pt = 1px coordinate space; callers scale it
 * with CSS transforms (editor zoom, thumbnails, slide show).
 */
(function () {
  'use strict';
  const L = window.L;
  const { h, s } = L;
  const R = (L.render = {});
  let gid = 0;
  const nid = (p) => (p || 'g') + (++gid);

  /* ---------- patterns (8×8 bitmaps, OOXML prst names; common/geometry.js) ---------- */
  const PATT = L.geom.PATTERNS;
  R.PATTERNS = PATT;
  const pattPath = L.geom.patternPath;
  R.patternSVG = (prst, fg, bg, tile) => {
    tile = tile || 6;
    const bits = PATT[prst] || PATT.pct50;
    return `<svg xmlns="http://www.w3.org/2000/svg" width="${tile}" height="${tile}" viewBox="0 0 8 8" shape-rendering="crispEdges"><rect width="8" height="8" fill="${bg}"/><path d="${pattPath(bits)}" fill="${fg}"/></svg>`;
  };
  R.patternURL = (prst, fg, bg, tile) => 'url("data:image/svg+xml;utf8,' + encodeURIComponent(R.patternSVG(prst, fg, bg, tile)) + '")';

  /* ---------- colours & fills ---------- */
  R.col = (c, design, fb) => L.model.resolveColor(c, design, fb);
  /** CSS background declaration for a Fill (backgrounds, table cells, pane swatches) */
  /** tile geometry of a tiled picture fill inside a box {w, h}: the picture at its own size (pixels at its
   *  resolution) scaled by sx/sy, placed from the alignment corner plus the tx/ty offset */
  R.tileGeom = function (fill, box) {
    const o = fill.tileOpts || { sx: 1, sy: 1, tx: 0, ty: 0, algn: 'tl', flip: 'none' };
    const m = L.media.get(fill.media), z = m && m.size;
    const iw = z ? (z.w * 72) / (z.dpiX || 96) : 64, ih = z ? (z.h * 72) / (z.dpiY || 96) : 64;
    const w = Math.max(0.5, iw * (o.sx || 1)), h = Math.max(0.5, ih * (o.sy || 1));
    const a = o.algn || 'tl', bw = (box && box.w) || 0, bh = (box && box.h) || 0;
    let x = o.tx || 0, y = o.ty || 0;
    if (/r$/.test(a)) x += bw - w; else if (!/l$/.test(a)) x += (bw - w) / 2;
    if (/^b/.test(a)) y += bh - h; else if (!/^t/.test(a)) y += (bh - h) / 2;
    return { x, y, w, h, flip: o.flip || 'none' };
  };
  /** a gradient's stops in order, in their colours, blended as Office blends them (L.color.lightStops) */
  const gradStops = (fill, design) => L.color.lightStops((fill.stops || []).slice().sort((a, b) => a.p - b.p).map((st) => ({ p: st.p, c: R.col(st.c, design), a: st.a })));
  /** a linear gradient's angle in a box as CSS. Office runs it from corner to corner, as CSS does; a scaled one is
      drawn in the unit square and stretched with it to the box, so its colours change across the box's diagonal at
      45° (PowerPoint 2016's PDFs: LibreOffice's tdf105739 on a wide slide) */
  const cssAngle = (fill, box) => {
    const a = ((fill.ang || 0) * Math.PI) / 180;
    if (fill.scaled === false || !box || !box.w || !box.h) return (fill.ang || 0) + 90;
    return (Math.atan2(box.h * Math.cos(a), -box.w * Math.sin(a)) * 180) / Math.PI;
  };
  R.fillCSS = function (fill, design, box) {
    if (fill && fill.t === 'bg') fill = R.curBg || { t: 'solid', c: 'bg1' };
    if (!fill || fill.t === 'none') return 'transparent';
    if (fill.t === 'solid') return L.color.rgba(R.col(fill.c, design), fill.a);
    if (fill.t === 'grad') {
      const stops = gradStops(fill, design).map((st) => `${L.color.rgba(st.c, st.a)} ${L.round(st.p * 100, 2)}%`).join(', ');
      const at = fill.focus ? `${L.round(fill.focus[0] * 100, 2)}% ${L.round(fill.focus[1] * 100, 2)}%` : '50% 50%';
      if (fill.path === 'circle' || fill.path === 'shape') return `radial-gradient(circle farthest-side at ${at}, ${stops})`;
      if (fill.path === 'rect') return `radial-gradient(ellipse farthest-corner at ${at}, ${stops})`;
      return `linear-gradient(${L.round(cssAngle(fill, box), 2)}deg, ${stops})`;
    }
    if (fill.t === 'img') {
      const u = L.media.url(fill.media);
      if (fill.tile) { const g = R.tileGeom(fill, box); return `url("${u}") ${L.round(g.x, 2)}px ${L.round(g.y, 2)}px / ${L.round(g.w, 2)}px ${L.round(g.h, 2)}px repeat`; }
      if (fill.crop) { const c = fill.crop, kw = 1 - c.l - c.r || 1, kh = 1 - c.t - c.b || 1; return `url("${u}") ${L.round((c.l / (c.l + c.r || 1)) * 100, 3)}% ${L.round((c.t / (c.t + c.b || 1)) * 100, 3)}% / ${L.round(100 / kw, 3)}% ${L.round(100 / kh, 3)}% no-repeat`; }
      if (fill.fillRect) { const c = fill.fillRect, kw = 1 - c.l - c.r || 1, kh = 1 - c.t - c.b || 1; return `url("${u}") ${L.round(c.l + c.r ? (c.l / (c.l + c.r)) * 100 : 0, 3)}% ${L.round(c.t + c.b ? (c.t / (c.t + c.b)) * 100 : 0, 3)}% / ${L.round(kw * 100, 3)}% ${L.round(kh * 100, 3)}% no-repeat`; }
      return `url("${u}") center / 100% 100% no-repeat`;
    }
    if (fill.t === 'patt') return R.patternURL(fill.prst, R.col(fill.fg, design, '#000000'), R.col(fill.bg, design, '#FFFFFF'));
    return 'transparent';
  };
  /** SVG paint for a Fill; adds defs to the given <defs>. Returns {paint, opacity} */
  R.svgPaint = function (fill, design, defs, box) {
    if (fill && fill.t === 'bg') fill = R.curBg || { t: 'solid', c: 'bg1' };
    if (!fill || fill.t === 'none') return { paint: 'none', opacity: 1 };
    if (fill.t === 'solid') return { paint: R.col(fill.c, design), opacity: fill.a == null ? 1 : fill.a };
    if (fill.t === 'grad') {
      const id = nid('gr');
      let g;
      if (fill.path === 'circle' || fill.path === 'rect' || fill.path === 'shape') {
        const [fx, fy] = fill.focus || [0.5, 0.5];
        const far = Math.max(fx, 1 - fx, fy, 1 - fy);
        g = s('radialGradient', { id, cx: L.round(fx * 100, 2) + '%', cy: L.round(fy * 100, 2) + '%', r: L.round((fill.path === 'rect' ? Math.hypot(Math.max(fx, 1 - fx), Math.max(fy, 1 - fy)) : far) * 100, 2) + '%' });
      }
      else if (fill.scaled === false && box && box.w && box.h) {
        /* the angle in the shape's own space, the vector long enough to reach its corners */
        const a = ((fill.ang || 0) * Math.PI) / 180, c = Math.cos(a), si = Math.sin(a);
        const len = Math.abs(box.w * c) + Math.abs(box.h * si);
        g = s('linearGradient', { id, gradientUnits: 'userSpaceOnUse', x1: L.round(box.w / 2 - (c * len) / 2, 3), y1: L.round(box.h / 2 - (si * len) / 2, 3), x2: L.round(box.w / 2 + (c * len) / 2, 3), y2: L.round(box.h / 2 + (si * len) / 2, 3) });
      } else {
        /* scaled: drawn in the unit square of the box, from corner to corner (cssAngle) */
        const a = ((fill.ang || 0) * Math.PI) / 180, c = Math.cos(a), si = Math.sin(a), k = Math.abs(c) + Math.abs(si), dx = c * k, dy = si * k;
        g = s('linearGradient', { id, gradientUnits: 'objectBoundingBox', x1: L.round(0.5 - dx / 2, 4), y1: L.round(0.5 - dy / 2, 4), x2: L.round(0.5 + dx / 2, 4), y2: L.round(0.5 + dy / 2, 4) });
      }
      for (const st of gradStops(fill, design)) g.appendChild(s('stop', { offset: L.round(st.p, 4), 'stop-color': st.c, 'stop-opacity': st.a == null ? 1 : L.round(st.a, 3) }));
      defs.appendChild(g);
      return { paint: `url(#${id})`, opacity: 1 };
    }
    if (fill.t === 'img') {
      const id = nid('im');
      const href = L.media.url(fill.media);
      let p;
      if (fill.tile) {
        const g = R.tileGeom(fill, box);
        const fx = /x/.test(g.flip), fy = /y/.test(g.flip);
        const pw = g.w * (fx ? 2 : 1), ph = g.h * (fy ? 2 : 1);
        p = s('pattern', { id, patternUnits: 'userSpaceOnUse', x: L.round(g.x, 3), y: L.round(g.y, 3), width: L.round(pw, 3), height: L.round(ph, 3) });
        for (const [mx, my] of [[0, 0], [1, 0], [0, 1], [1, 1]]) {
          if ((mx && !fx) || (my && !fy)) continue;
          /* flipped tiles mirror their neighbours */
          const tr = `translate(${mx ? 2 * g.w : 0} ${my ? 2 * g.h : 0}) scale(${mx ? -1 : 1} ${my ? -1 : 1})`;
          p.appendChild(s('image', { href, width: L.round(g.w, 3), height: L.round(g.h, 3), preserveAspectRatio: 'none', transform: tr }));
        }
      } else if (fill.crop) {
        const c = fill.crop, kw = 1 - c.l - c.r || 1, kh = 1 - c.t - c.b || 1;
        p = s('pattern', { id, patternContentUnits: 'objectBoundingBox', width: 1, height: 1 }, s('image', { href, x: L.round(-c.l / kw, 5), y: L.round(-c.t / kh, 5), width: L.round(1 / kw, 5), height: L.round(1 / kh, 5), preserveAspectRatio: 'none' }));
      } else if (fill.fillRect) {
        const c = fill.fillRect;
        p = s('pattern', { id, patternContentUnits: 'objectBoundingBox', width: 1, height: 1 }, s('image', { href, x: L.round(c.l, 5), y: L.round(c.t, 5), width: L.round(1 - c.l - c.r || 1, 5), height: L.round(1 - c.t - c.b || 1, 5), preserveAspectRatio: 'none' }));
      } else p = s('pattern', { id, patternContentUnits: 'objectBoundingBox', width: 1, height: 1 }, s('image', { href, width: 1, height: 1, preserveAspectRatio: 'none' }));
      defs.appendChild(p);
      return { paint: `url(#${id})`, opacity: fill.a == null ? 1 : fill.a };
    }
    if (fill.t === 'patt') {
      const id = nid('pt');
      const p = s('pattern', { id, patternUnits: 'userSpaceOnUse', width: 6, height: 6 },
        s('rect', { width: 6, height: 6, fill: R.col(fill.bg, design, '#FFFFFF') }),
        s('path', { d: pattPath(PATT[fill.prst] || PATT.pct50), fill: R.col(fill.fg, design, '#000000'), transform: 'scale(0.75)', 'shape-rendering': 'crispEdges' }));
      defs.appendChild(p);
      return { paint: `url(#${id})`, opacity: 1 };
    }
    return { paint: 'none', opacity: 1 };
  };
  R.DASH = L.table({
    solid: null, sysDot: [1, 1], sysDash: [3, 1], dot: [1, 2], dash: [4, 3], dashDot: [4, 3, 1, 3], lgDash: [8, 3], lgDashDot: [8, 3, 1, 3], lgDashDotDot: [8, 3, 1, 3, 1, 3], sysDashDot: [3, 1, 1, 1], sysDashDotDot: [3, 1, 1, 1, 1, 1],
  });
  R.dashArray = (dash, w) => { const d = R.DASH[dash]; return d ? d.map((v) => L.round(v * Math.max(w, 0.75), 2)).join(' ') : null; };
  const marker = (defs, end, color, lw, isHead) => L.geom.marker(defs, end, color, lw, isHead);   // common/geometry.js
  R.shadowCSS = (sh, design) => {
    if (!sh) return '';
    const c = L.color.rgba(R.col(sh.c || '#000000', design), sh.a == null ? 0.5 : sh.a);
    return `drop-shadow(${L.round(sh.dx == null ? 3 : sh.dx, 2)}px ${L.round(sh.dy == null ? 3 : sh.dy, 2)}px ${L.round(sh.blur || 0, 2)}px ${c})`;
  };

  /* ---------- background ---------- */
  R.background = function (fill, design, W, H) {
    const el = h('div', { class: 'sl-bg', style: `position:absolute;left:0;top:0;width:${W}px;height:${H}px` });
    el.style.background = R.fillCSS(fill || { t: 'solid', c: 'bg1' }, design, { w: W, h: H });
    if (fill && fill.t === 'patt') el.style.backgroundRepeat = 'repeat';
    return el;
  };

  /* ---------- text ---------- */
  const ALIGN = L.table({ l: 'left', ctr: 'center', r: 'right', just: 'justify', dist: 'justify', justLow: 'justify', thaiDist: 'justify' });
  R.ALIGN = ALIGN;
  function numberText(scheme, n) {
    switch (scheme) {
      case 'arabicParenR': return n + ')';
      case 'arabicParenBoth': return '(' + n + ')';
      case 'arabicPlain': return String(n);
      case 'romanUcPeriod': return L.romanize(n) + '.';
      case 'romanLcPeriod': return L.romanize(n).toLowerCase() + '.';
      case 'romanUcParenR': return L.romanize(n) + ')';
      case 'romanLcParenR': return L.romanize(n).toLowerCase() + ')';
      case 'alphaUcPeriod': return L.alpha(n) + '.';
      case 'alphaLcPeriod': return L.alpha(n).toLowerCase() + '.';
      case 'alphaUcParenR': return L.alpha(n) + ')';
      case 'alphaLcParenR': return L.alpha(n).toLowerCase() + ')';
      case 'alphaLcParenBoth': return '(' + L.alpha(n).toLowerCase() + ')';
      case 'circleNumDbPlain': return String.fromCharCode(0x245F + Math.min(n, 20));
      default: return n + '.';
    }
  }
  R.numberText = numberText;
  /* reduce: Shrink text on overflow's line spacing reduction, which PowerPoint takes off the percentage (90% less
     20% is 70%, not 72%) */
  function lineHeight(ps, scale, reduce) {
    const ls = ps.lnSpc || { pct: 100 };
    if (ls.pts != null) return { css: `${L.round(ls.pts * scale, 2)}px`, factor: null };
    const f = Math.max(0.3, ((ls.pct == null ? 100 : ls.pct) / 100 - (reduce || 0)) * 1.2);
    return { css: String(L.round(f, 3)), factor: f };
  }
  function spacing(sp, sz) {
    if (!sp) return 0;
    if (sp.pts != null) return sp.pts;
    return ((sp.pct || 0) / 100) * sz * 1.2;
  }
  /** Apply run formatting to a span; returns effective size */
  R.runStyle = function (span, rp, design, ctx, scale) {
    const sz = (rp.sz || 18) * scale;
    const st = span.style;
    st.fontFamily = L.fontStack(L.style.font(rp.font, design), L.style.fontEA(rp.fontEA, design));
    st.fontSize = L.round(sz, 2) + 'px';
    st.fontWeight = rp.b ? '700' : '400';
    st.fontStyle = rp.i ? 'italic' : 'normal';
    const deco = [];
    if (rp.u && rp.u !== 'none') deco.push('underline');
    if (rp.strike && rp.strike !== 'noStrike') deco.push('line-through');
    let color = R.col(rp.color || 'tx1', design);
    if (rp.link) { color = R.col('hlink', design); if (!deco.includes('underline')) deco.push('underline'); }
    st.color = color;
    if (deco.length) { st.textDecoration = deco.join(' '); if (rp.u === 'dbl') st.textDecorationStyle = 'double'; else if (rp.u === 'dotted' || rp.u === 'dottedHeavy') st.textDecorationStyle = 'dotted'; else if (rp.u === 'dash' || rp.u === 'dashHeavy') st.textDecorationStyle = 'dashed'; else if (rp.u === 'wavy') st.textDecorationStyle = 'wavy'; }
    if (rp.base) { st.verticalAlign = rp.base > 0 ? 'super' : 'sub'; st.fontSize = L.round(sz * 0.7, 2) + 'px'; }
    if (rp.spc) st.letterSpacing = L.round(rp.spc * scale, 2) + 'px';
    if (rp.cap === 'all') st.textTransform = 'uppercase';
    else if (rp.cap === 'small') st.fontVariant = 'small-caps';
    const shadows = [];
    if (rp.shd) {
      /* the file's own shadow when there is one; a shadow fades with semi-transparent text, as in PowerPoint */
      const x = rp.shdX, ta = rp.fill && rp.fill.t === 'solid' && rp.fill.a != null ? rp.fill.a : 1;
      if (x) shadows.push(`${L.round((x.dx || 0) * scale, 2)}px ${L.round((x.dy || 0) * scale, 2)}px ${L.round((x.blur || 0) * scale * 0.5, 2)}px ${L.color.rgba(R.col(x.c || '#000000', design), (x.a == null ? 0.5 : x.a) * ta)}`);
      else shadows.push(`${L.round(sz * 0.06, 2)}px ${L.round(sz * 0.06, 2)}px 0 rgba(0,0,0,${L.round(0.35 * ta, 3)})`);
    }
    if (rp.emb) shadows.push(`-1px -1px 0 rgba(255,255,255,0.7), 1px 1px 0 rgba(0,0,0,0.4)`);
    if (shadows.length) st.textShadow = shadows.join(',');
    if (rp.hl) st.backgroundColor = R.col(rp.hl, design);
    if (rp.fill && (rp.fill.t === 'grad' || rp.fill.t === 'img')) {
      st.background = R.fillCSS(rp.fill, design);
      st.webkitBackgroundClip = 'text'; st.backgroundClip = 'text'; st.color = 'transparent';
    } else if (rp.fill && rp.fill.t === 'solid') st.color = L.color.rgba(R.col(rp.fill.c, design), rp.fill.a);
    else if (rp.fill && rp.fill.t === 'none') st.color = 'transparent';
    if (rp.ln && rp.ln.t !== 'none' && rp.ln.c) st.webkitTextStroke = `${L.round(Math.max(0.5, (rp.ln.w || 0.75) * scale), 2)}px ${R.col(rp.ln.c, design)}`;
    return sz;
  };
  function fieldText(r, ctx) {
    if (r.fld === 'slidenum') return String(ctx.num != null ? ctx.num : '‹#›');
    /* the standard date formats update; a custom one (think-cell writes datetime'2''0''2''1' to pin literal
       text) keeps the text saved with the file */
    if (r.fld && /^datetime([1-9]|1[0-3])?$/.test(r.fld)) return L.fmtDate(new Date(), r.fld === 'datetime' ? 'datetime1' : r.fld);
    return r.t || '';
  }
  function appendText(el, text) {
    const parts = String(text).split('\n');
    parts.forEach((t, i) => { if (i) el.appendChild(h('br')); if (t) el.appendChild(document.createTextNode(t)); });
  }
  const mathTrees = new WeakMap();
  function appendMath(el, fragment) {
    let root = mathTrees.get(fragment);
    if (!root) { root = L.opc.parse(fragment.xml); mathTrees.set(fragment, root); }
    const mathNS = 'http://schemas.openxmlformats.org/officeDocument/2006/math';
    const add = (node, parent) => {
      if (node.namespaceURI === mathNS && node.localName === 't') { appendText(parent, node.textContent); return; }
      if (node.namespaceURI === mathNS && ['sup', 'sub'].includes(node.localName)) { const child = h(node.localName); parent.appendChild(child); parent = child; }
      for (const child of node.children) add(child, parent);
    };
    add(root, el);
  }
  R.textSize = (sz, fit) => fit < 1 ? Math.max(1, Math.round(sz * fit)) : sz;
  /**
   * Render paragraphs into a container. Returns the container.
   * opts: {scale, prompt(string), editMode}
   */
  R.paragraphs = function (sh, tx, design, ctx, container, opts) {
    opts = opts || {};
    /* Shrink text on overflow (normAutofit) scales the font sizes, which PowerPoint rounds to whole points (36 pt at
       92.5% is drawn at 33 pt, 18 pt at 92.5% at 17), and reduces the line spacing; indents and spacing given in
       points stay as they are (PowerPoint 2016, TextFittingComparisonWithMSO_3) */
    const fit = tx.fontScale || 1, zoom = opts.scale || 1, scale = fit * zoom;
    const size = sz => R.textSize(sz, fit) * zoom;
    const space = (sp, fsz) => (sp && sp.pts != null ? sp.pts * zoom : spacing(sp, fsz));
    const lnRed = tx.lnSpcRed || 0;
    const counters = [];
    const prevNum = [];
    const paras = opts.promptParas || tx.ps;
    let before = 0;   // the space after the paragraph before
    paras.forEach((p, pi) => {
      const ps = L.style.para(sh, p, design);
      const el = h('p', { class: 'pa' });
      el.dataset.lvl = p.lvl || 0;
      el.dataset.pi = pi;
      if (p.pp && Object.keys(p.pp).length) el.dataset.pp = JSON.stringify(p.pp);
      const text = L.txt.paraText(p);
      const firstRun = p.rs[0] ? L.style.run(ps, p.rs[0]) : L.style.run(ps, p.end || {});
      const fsz = size(firstRun.sz || 18);
      el.style.textAlign = ALIGN[ps.algn] || 'left';
      el.style.paddingLeft = L.round((ps.marL || 0) * zoom, 2) + 'px';
      el.style.textIndent = L.round((ps.indent || 0) * zoom, 2) + 'px';
      el.style.fontSize = L.round(fsz, 2) + 'px';
      el.style.fontFamily = L.fontStack(L.style.font(firstRun.font, design), L.style.fontEA(firstRun.fontEA, design));
      el.style.lineHeight = lineHeight(ps, scale, lnRed).css;
      /* space after a paragraph and before the next add up, as PowerPoint spaces them (margins of blocks would
         collapse to the larger): the next paragraph takes both */
      const gap = (pi > 0 ? space(ps.spcBef, fsz) : 0) + before;
      if (gap) el.style.marginTop = L.round(gap, 2) + 'px';
      before = space(ps.spcAft, fsz);
      if (before && pi === paras.length - 1) el.style.marginBottom = L.round(before, 2) + 'px';
      /* bullets & numbering */
      const lvl = p.lvl || 0;
      counters.length = Math.max(counters.length, lvl + 1);
      for (let k = lvl + 1; k < counters.length; k++) { counters[k] = 0; prevNum[k] = null; }
      const bu = ps.bu || { t: 'none' };
      let bullet = null;
      if (bu.t === 'char' && bu.ch) bullet = L.mapSymbolChar(bu.ch, bu.font);
      if (bu.t === 'blip') { const u = bu.media && L.media.url(bu.media); bullet = u ? '\u00a0' : '\u25a0'; if (u) { el.classList.add('bu-img'); el.style.setProperty('--bu-img', 'url("' + u + '")'); } }
      if (bu.t === 'num') {
        const sch = bu.scheme || 'arabicPeriod';
        counters[lvl] = prevNum[lvl] === sch && counters[lvl] ? counters[lvl] + 1 : bu.start || 1;
        prevNum[lvl] = sch;
        bullet = numberText(sch, counters[lvl]);
      } else if (text.length || opts.promptParas) { counters[lvl] = 0; prevNum[lvl] = null; }
      if (bullet) {
        el.dataset.bu = bullet;
        const bc = bu.c ? R.col(bu.c, design) : R.col(firstRun.color || 'tx1', design);
        el.style.setProperty('--bu-c', bc);
        el.style.setProperty('--bu-s', L.round(fsz * (bu.sz || 1), 2) + 'px');
        el.style.setProperty('--bu-w', L.round(Math.max(-(ps.indent || 0) * zoom, fsz * 0.55), 2) + 'px');
        if (bu.font && !/wingdings|symbol/i.test(bu.font)) el.style.setProperty('--bu-f', L.fontStack(bu.font));
      }
      if (!text.length) el.classList.add('empty');
      /* runs */
      if (!p.rs.length) {
        // The caret and the first typed characters use the paragraph mark's
        // full formatting, including bold and colour, before any run exists.
        const sp = h('span', { class: 'r' });
        if (p.end && Object.keys(p.end).length) sp.dataset.r = JSON.stringify(p.end);
        R.runStyle(sp, firstRun, design, ctx, fsz / (firstRun.sz || 18));
        sp.appendChild(h('br'));
        el.appendChild(sp);
      } else {
        for (const r of p.rs) {
          const rp = L.style.run(ps, r);
          const sp = h('span', { class: 'r' });
          const own = L.txt.runProps(r);
          if (r.fld === 'math') own.keep = r.keep;
          if (Object.keys(own).length) sp.dataset.r = JSON.stringify(own);
          if (r.fld) { sp.dataset.fld = r.fld; sp.contentEditable = 'false'; }
          R.runStyle(sp, rp, design, ctx, size(rp.sz || 18) / (rp.sz || 18));
          if (r.link) sp.dataset.link = JSON.stringify(r.link);
          if (r.fld === 'math' && r.keep?.math) appendMath(sp, r.keep.math);
          else appendText(sp, r.fld ? fieldText(r, ctx) : r.t);
          el.appendChild(sp);
        }
        if (/\n$/.test(L.txt.paraText(p))) el.appendChild(h('br'));
      }
      container.appendChild(el);
    });
    return container;
  };

  /** Text body positioned inside the shape's text rectangle */
  R.textBody = function (sh, tx, design, ctx, rect, opts) {
    opts = opts || {};
    const ins = tx.ins || [7.2, 3.6, 7.2, 3.6];
    let [x0, y0, x1, y1] = rect || [0, 0, sh.w, sh.h];
    let bw = Math.max(0, x1 - x0 - ins[0] - ins[2]), bh = Math.max(0, y1 - y0 - ins[1] - ins[3]);
    const outer = h('div', { class: 'tx' });
    const st = outer.style;
    st.left = L.round(x0 + ins[0], 2) + 'px';
    st.top = L.round(y0 + ins[1], 2) + 'px';
    st.width = L.round(bw, 2) + 'px';
    st.height = L.round(bh, 2) + 'px';
    st.justifyContent = tx.anchor === 'ctr' ? 'center' : tx.anchor === 'b' ? 'flex-end' : 'flex-start';
    if (tx.vert === 'vert' || tx.vert === 'vert270' || tx.vert === 'eaVert') {
      /* rotate the whole text frame like PowerPoint's rotated text */
      st.left = L.round(x0 + ins[0] + (bw - bh) / 2, 2) + 'px';
      st.top = L.round(y0 + ins[1] + (bh - bw) / 2, 2) + 'px';
      st.width = L.round(bh, 2) + 'px';
      st.height = L.round(bw, 2) + 'px';
      st.transform = `rotate(${tx.vert === 'vert270' ? -90 : 90}deg)`;
    }
    if (tx.rot) st.transform = (st.transform || '') + ` rotate(${tx.rot}deg)`;
    const inner = h('div', { class: 'txi' });
    if (tx.wrap === false) inner.classList.add('nowrap');
    if (tx.anchorCtr) inner.style.alignSelf = 'center';
    if (tx.cols > 1) { inner.style.columnCount = tx.cols; inner.style.columnGap = L.round(tx.colGap || 0, 2) + 'px'; }
    R.paragraphs(sh, tx, design, ctx, inner, opts);
    outer.appendChild(inner);
    return outer;
  };

  /** a text body bent by its warp (bodyPr's prstTxWarp, L.geom.warp), as SVG glyphs over the whole shape; null for a
      warp we don't know. The text body itself stays under it, hidden, for editing. Drawn again once fonts it waits
      for have loaded. */
  R.warpedText = function (sh, tx, design, ctx) {
    const size = sz => R.textSize(sz, tx.fontScale || 1);
    /* lines: each paragraph's runs, split where a line break is */
    const lines = [];
    for (const p of tx.ps) {
      const ps = L.style.para(sh, p, design), end = L.style.run(ps, p.end || {}), lh = lineHeight(ps, 1, tx.lnSpcRed);
      let cur = [];
      const flush = () => { const sz = Math.max(size(end.sz || 18), ...cur.map((r) => r.size)); lines.push({ runs: cur, algn: ps.algn || 'l', size: sz, pitch: lh.factor ? sz * lh.factor : parseFloat(lh.css) }); cur = []; };
      for (const r of p.rs) {
        const rp = L.style.run(ps, r), run = { size: size(rp.sz || 18), family: L.fontStack(L.style.font(rp.font, design), L.style.fontEA(rp.fontEA, design)), bold: !!rp.b, italic: !!rp.i, rp };
        run.paint = { fill: rp.fill && rp.fill.t !== 'solid' ? rp.fill : { t: 'solid', c: rp.fill ? rp.fill.c : rp.link ? 'hlink' : rp.color || 'tx1', a: rp.fill ? rp.fill.a : undefined }, ln: rp.ln && rp.ln.t !== 'none' && rp.ln.c ? rp.ln : null };
        String(r.fld ? fieldText(r, ctx) : r.t || '').split('\n').forEach((t, i) => { if (i) flush(); if (t) cur.push(Object.assign({}, run, { text: rp.cap === 'all' ? t.toUpperCase() : t })); });
      }
      flush();
    }
    const w = Math.max(sh.w, 1), hh = Math.max(sh.h, 1);
    const svg = L.geom.warpSVG(tx.warp, tx.warpAdj, w, hh, lines, ({ fill, ln }, defs) => {
      const out = { fill: null, stroke: null };
      if (fill.t === 'solid') Object.assign(out, { fill: R.col(fill.c, design), fillOpacity: fill.a });
      else if (fill.t !== 'none') { const p = R.svgPaint(fill, design, defs, { w, h: hh }); Object.assign(out, { fill: p.paint, fillOpacity: p.opacity }); }
      if (ln) Object.assign(out, { stroke: R.col(ln.c, design), strokeWidth: Math.max(0.25, ln.w == null ? 0.75 : ln.w), strokeOpacity: ln.a });
      return out;
    });
    if (!svg) return null;
    const r0 = lines.find((ln) => ln.runs.length), rp0 = r0 && r0.runs[0].rp;
    if (rp0 && rp0.shd) svg.style.filter = R.shadowCSS(rp0.shdX || { dx: 2, dy: 2, blur: 2, c: '#000000', a: 0.35 }, design);
    return svg;
  };

  /* ---------- shapes ---------- */
  function geomSVG(sh, design, ctx, opts) {
    const w = Math.max(sh.w, 0.01), hh = Math.max(sh.h, 0.01);
    /* a zero-height box is never painted, so the SVG viewport is at least 1pt (unscaled; content overflows visibly) */
    const vw = L.round(Math.max(w, 1), 3), vh = L.round(Math.max(hh, 1), 3);
    const svg = s('svg', { class: 'geo', width: vw, height: vh, viewBox: `0 0 ${vw} ${vh}`, overflow: 'visible' });
    const defs = s('defs');
    svg.appendChild(defs);
    const parts = L.geom.parts(sh, w, hh);
    const paint = R.svgPaint(sh.fill, design, defs, { w, h: hh });
    const ln = sh.line && sh.line.t !== 'none' && sh.line.c ? sh.line : null;
    const lc = ln ? L.color.rgba(R.col(ln.c, design), ln.a) : 'none';
    const lw = ln ? Math.max(ln.w == null ? 0.75 : ln.w, 0.1) : 0;
    const g = s('g');
    if (sh.flipH || sh.flipV) g.setAttribute('transform', `translate(${sh.flipH ? w : 0},${sh.flipV ? hh : 0}) scale(${sh.flipH ? -1 : 1},${sh.flipV ? -1 : 1})`);
    const hasFill = paint.paint !== 'none';
    for (const part of parts) {
      const filled = part.fill !== 'none';
      const p = s('path', { d: part.d });
      if (part.rule) p.setAttribute('fill-rule', part.rule);
      p.setAttribute('fill', filled ? paint.paint : 'none');
      if (filled && paint.opacity < 1) p.setAttribute('fill-opacity', paint.opacity);
      if (part.stroke && ln) {
        p.setAttribute('stroke', lc);
        p.setAttribute('stroke-width', lw);
        const da = R.dashArray(ln.dash, lw);
        if (da) p.setAttribute('stroke-dasharray', da);
        p.setAttribute('stroke-linejoin', ln.join === 'round' ? 'round' : ln.join === 'bevel' ? 'bevel' : 'miter');
        if (ln.cap === 'rnd' || ln.dash === 'sysDot' || ln.dash === 'dot') p.setAttribute('stroke-linecap', 'round');
        if (part.open) {
          const mh = marker(defs, ln.head, lc, lw, true), mt = marker(defs, ln.tail, lc, lw, false);
          if (mh) p.setAttribute('marker-start', mh);
          if (mt) p.setAttribute('marker-end', mt);
        }
      } else p.setAttribute('stroke', 'none');
      if (opts.interactive) p.setAttribute('pointer-events', filled && (hasFill || sh.tx) ? 'visiblePainted' : 'stroke');
      g.appendChild(p);
      if (filled && hasFill && part.fill !== 'norm') {
        const o = { __proto__: null, darken: ['#000', 0.4], darkenLess: ['#000', 0.2], lighten: ['#fff', 0.4], lightenLess: ['#fff', 0.2] }[part.fill];
        if (o) g.appendChild(s('path', { d: part.d, fill: o[0], 'fill-opacity': o[1] * (paint.opacity || 1), stroke: 'none', 'pointer-events': 'none' }));
      }
      if (opts.interactive && part.stroke && (!filled || !hasFill)) {
        g.appendChild(s('path', { d: part.d, fill: 'none', stroke: 'transparent', 'stroke-width': Math.max(8, lw + 6), class: 'hitpath', 'pointer-events': 'stroke' }));
      }
    }
    svg.appendChild(g);
    if (sh.shadow) svg.style.filter = R.shadowCSS(sh.shadow, design);
    return svg;
  }

  function lineSVG(sh, design, ctx, opts) {
    const w = Math.max(sh.w, 0.01), hh = Math.max(sh.h, 0.01);
    /* a zero-height box is never painted, so the SVG viewport is at least 1pt (unscaled; content overflows visibly) */
    const vw = L.round(Math.max(w, 1), 3), vh = L.round(Math.max(hh, 1), 3);
    const svg = s('svg', { class: 'geo', width: vw, height: vh, viewBox: `0 0 ${vw} ${vh}`, overflow: 'visible' });
    const defs = s('defs');
    svg.appendChild(defs);
    const ln = sh.line && sh.line.t !== 'none' ? sh.line : { c: 'tx1', w: 0.75 };
    const lc = L.color.rgba(R.col(ln.c || 'tx1', design), ln.a);
    const lw = Math.max(ln.w == null ? 0.75 : ln.w, 0.1);
    const d = L.geom.linePath(sh);
    const p = s('path', { d, fill: 'none', stroke: sh.line && sh.line.t === 'none' ? 'none' : lc, 'stroke-width': lw });
    const da = R.dashArray(ln.dash, lw);
    if (da) p.setAttribute('stroke-dasharray', da);
    if (ln.cap === 'rnd') p.setAttribute('stroke-linecap', 'round');
    const mh = marker(defs, ln.head, lc, lw, true), mt = marker(defs, ln.tail, lc, lw, false);
    if (mh) p.setAttribute('marker-start', mh);
    if (mt) p.setAttribute('marker-end', mt);
    p.setAttribute('pointer-events', 'none');
    svg.appendChild(p);
    if (opts.interactive) svg.appendChild(s('path', { d, fill: 'none', stroke: 'transparent', 'stroke-width': Math.max(9, lw + 6), 'pointer-events': 'stroke', class: 'hitpath' }));
    if (sh.shadow) svg.style.filter = R.shadowCSS(sh.shadow, design);
    return svg;
  }

  function pictureEl(sh, design, opts) {
    const wrap = h('div', { class: 'pic' });
    const c = sh.crop || { l: 0, t: 0, r: 0, b: 0 };
    const iw = sh.w / Math.max(0.01, 1 - c.l - c.r), ih = sh.h / Math.max(0.01, 1 - c.t - c.b);
    const img = h('img', { src: L.media.url(sh.img && sh.img.view && L.media.has(sh.img.view) ? sh.img.view : sh.media), alt: sh.alt || '', draggable: 'false' });
    img.style.cssText = `position:absolute;left:${L.round(-c.l * iw, 2)}px;top:${L.round(-c.t * ih, 2)}px;width:${L.round(iw, 2)}px;height:${L.round(ih, 2)}px;max-width:none`;
    const f = [];
    const im = sh.img || {};
    if (im.mode === 'gray') f.push('grayscale(1)');
    if (im.mode === 'bw') f.push('grayscale(1) contrast(12)');
    // brightness and contrast as PowerPoint draws them; Washout is bright 70%, contrast -70%
    const lum = im.mode === 'wash' ? L.lumFilter(0.7, -0.7) : L.lumFilter(im.bright, im.contrast);
    if (lum) f.push(lum.css);
    if (f.length) img.style.filter = f.join(' ');
    if (im.alpha != null && im.alpha < 1) img.style.opacity = im.alpha;
    if (sh.flipH || sh.flipV) img.style.transform = `scale(${sh.flipH ? -1 : 1},${sh.flipV ? -1 : 1})`;
    if (!L.media.has(sh.media)) {
      wrap.classList.add('missing');
      wrap.appendChild(h('div', { class: 'pic-missing', text: missingText(sh.missingLabel) }));
    } else {
      /* formats browsers can't decode (TIFF, HD Photo, …) degrade to a labelled frame; the original bytes still save */
      img.addEventListener('error', () => {
        if (!wrap.isConnected && !wrap.parentNode) return;
        const m = L.media.get(sh.media);
        const ext = m ? L.mimeToExt(m.type) : '';
        img.remove();
        wrap.classList.add('missing');
        wrap.appendChild(h('div', { class: 'pic-missing', text: ext && ext !== 'png' ? L.t('Picture (.{0})', ext) : L.t('Picture') }));
      }, { once: true });
      wrap.appendChild(img);
      if (lum) wrap.appendChild(lum.defs);
    }
    if (sh.geom && sh.geom !== 'rect') {
      const parts = L.geom.parts(sh, sh.w, sh.h).filter((p) => p.fill !== 'none');
      if (parts.length) wrap.style.clipPath = `path('${parts.map((p) => p.d).join(' ')}')`;
    }
    void design; void opts;
    return wrap;
  }

  /* table */
  function tableEl(sh, design, ctx, opts) {
    const t = sh.tbl;
    const tbl = h('table', { class: 'tbl' });
    if (t.rtl) tbl.style.direction = 'rtl';
    tbl.style.width = L.round(t.cols.reduce((a, b) => a + b, 0), 2) + 'px';
    const cg = h('colgroup');
    for (const w of t.cols) cg.appendChild(h('col', { style: `width:${L.round(w, 2)}px` }));
    tbl.appendChild(cg);
    const bdCSS = (b) => {
      if (!b || b.t === 'none' || !b.c) return 'none';
      const w = Math.max(0.5, b.w == null ? 1 : b.w);
      const style = b.dash && b.dash !== 'solid' ? (/dot/i.test(b.dash) && !/dash/i.test(b.dash) ? 'dotted' : 'dashed') : 'solid';
      return `${L.round(w, 2)}px ${style} ${L.color.rgba(R.col(b.c, design), b.a)}`;
    };
    t.rows.forEach((row, ri) => {
      const tr = h('tr');
      tr.style.height = L.round(row.h, 2) + 'px';
      row.cells.forEach((cell, ci) => {
        if (cell.hm || cell.vm) return;
        const td = h('td');
        // Column order is independent of the text direction of each paragraph.
        if (t.rtl) td.style.direction = 'ltr';
        td.dataset.r = ri; td.dataset.c = ci;
        if (cell.gs > 1) td.colSpan = cell.gs;
        if (cell.rs > 1) td.rowSpan = cell.rs;
        const ins = (cell.tx && cell.tx.ins) || [7.2, 3.6, 7.2, 3.6];
        td.style.padding = `${L.round(ins[1], 2)}px ${L.round(ins[2], 2)}px ${L.round(ins[3], 2)}px ${L.round(ins[0], 2)}px`;
        td.style.verticalAlign = cell.tx && cell.tx.anchor === 'ctr' ? 'middle' : cell.tx && cell.tx.anchor === 'b' ? 'bottom' : 'top';
        const paint = L.properties.cellPaint(cell, design);
        td.style.background = R.fillCSS(paint.fill, design);
        const bd = paint.bd;
        td.style.borderLeft = bdCSS(bd.l); td.style.borderRight = bdCSS(bd.r); td.style.borderTop = bdCSS(bd.t); td.style.borderBottom = bdCSS(bd.b);
        const tx = cell.tx || L.txt.body();
        if (tx.vert && tx.vert !== 'horz') {
          const w = t.cols.slice(ci, ci + (cell.gs || 1)).reduce((a, b) => a + b, 0);
          const ch = t.rows.slice(ri, ri + (cell.rs || 1)).reduce((a, r) => a + r.h, 0);
          td.style.padding = '0';
          td.style.position = 'relative';
          const body = R.textBody(sh, tx, design, ctx, [0, 0, w, ch], {});
          /* the text runs along the cell as tall as its rows grew (a file's row heights are often less than that), so
             the frame takes the cell's own size: a box filling the cell, measured in its container units */
          const box = h('div', { class: 'tc-vert' });
          box.style.cssText = 'position:absolute;inset:0;container-type:size';
          const across = `(100cqw - ${L.round(ins[0] + ins[2], 2)}px)`, along = `(100cqh - ${L.round(ins[1] + ins[3], 2)}px)`;
          if (tx.vert === 'vert' || tx.vert === 'vert270') {
            Object.assign(body.style, { left: `calc(${L.round(ins[0], 2)}px + (${across} - ${along}) / 2)`, top: `calc(${L.round(ins[1], 2)}px + (${along} - ${across}) / 2)`, width: `calc${along}`, height: `calc${across}` });
          } else {
            // Browser vertical writing approximates Office's stacked/East Asian modes.
            Object.assign(body.style, { transform: '', left: ins[0] + 'px', top: ins[1] + 'px', width: `calc${across}`, height: `calc${along}`, writingMode: tx.vert === 'mongolianVert' ? 'vertical-lr' : 'vertical-rl' });
            if (/^wordArtVert/.test(tx.vert)) body.style.textOrientation = 'upright';
          }
          box.appendChild(body);
          td.appendChild(box);
        } else {
          const inner = h('div', { class: 'txi' });
          R.paragraphs(sh, tx, design, ctx, inner, {});
          td.appendChild(inner);
        }
        tr.appendChild(td);
      });
      tbl.appendChild(tr);
    });
    void opts;
    return tbl;
  }

  /* WordArt (2003-style stretched text, optional warp) */
  R.WARPS = [
    ['textPlain', 'Plain Text'], ['textArchUp', 'Arch Up'], ['textArchDown', 'Arch Down'], ['textCircle', L.N('Circle')], ['textWave1', L.N('Wave')],
    ['textSlantUp', 'Slant Up'], ['textSlantDown', 'Slant Down'], ['textTriangle', 'Triangle Up'], ['textChevron', 'Chevron Up'], ['textCanUp', 'Can Up'],
  ];
  /** Lectern's own LettersArt: its text set in lines at the size it is saved with (pptx-write.js), bent by its warp
      as a text body's is (R.warpedText) */
  R.wordart = function (sh, design, ctx) {
    const wa = sh.wa || { text: 'LettersArt' };
    const lines = String(wa.text || '').split('\n');
    const rp = { sz: Math.max(8, Math.round((sh.h / Math.max(lines.length, 1)) * 0.75 * 2) / 2), font: wa.font || 'Arial Black', b: !!wa.b, i: !!wa.i, fill: wa.fill || { t: 'solid', c: 'accent1' },
      ln: wa.line && wa.line.t !== 'none' ? wa.line : undefined, spc: wa.spc, cap: wa.cap, shd: !!wa.shadow, shdX: wa.shadow || undefined };
    const tx = { warp: wa.warp || 'textPlain', ps: lines.map((t) => ({ lvl: 0, pp: { algn: wa.algn || 'ctr' }, rs: t ? [Object.assign({ t }, rp)] : [], end: rp })) };
    const svg = R.warpedText(sh, tx, design, ctx) || s('svg', { class: 'warp', width: 1, height: 1 });
    svg.classList.add('wa');
    return svg;
  };

  /* content-placeholder icon palette (2003) */
  /* what a picture that can't be shown is (pptx-read.js, frames.js), in the UI's language */
  const MISSING = L.table({ Picture: L.N('Picture'), 'Embedded object': L.N('Embedded object'), Ink: L.N('Ink'), '3-D model': L.N('3-D model'), 'New chart': L.N('New chart'), IntelliArt: L.N('IntelliArt'), Diagram: L.N('Diagram') });
  const missingText = (label) => (/^Linked picture: /.test(label || '') ? L.t('Linked picture: {0}', label.slice(16)) : L.t(MISSING[label] || label || 'Picture'));
  const CONTENT_ICONS = [['table', 'Insert Table'], ['chart', 'Insert Chart'], ['clipart', 'Insert Clip Art'], ['picture', 'Insert Picture'], ['diagram', 'Insert Diagram or Organization Chart'], ['media', 'Insert Media Clip']];

  /**
   * Render a shape. ctx = {pres, slide, design, mode, num}
   * opts = {deco, interactive, inGroup}
   */
  R.shape = function (sh, ctx, opts) {
    opts = opts || {};
    const design = ctx.design;
    const interactive = ctx.mode === 'edit' && !opts.deco;
    const el = h('div', { class: 'shp t-' + sh.type });
    el.dataset.sid = sh.id;
    const st = el.style;
    const ox = opts.ox || 0, oy = opts.oy || 0;
    st.left = L.round(sh.x - ox, 3) + 'px';
    st.top = L.round(sh.y - oy, 3) + 'px';
    st.width = L.round(Math.max(sh.w, 0), 3) + 'px';
    st.height = L.round(Math.max(sh.h, 0), 3) + 'px';
    if (sh.rot) st.transform = `rotate(${L.round(sh.rot, 3)}deg)`;
    if (sh.hidden) st.visibility = 'hidden';
    if (opts.deco) el.classList.add('deco');
    if (interactive) el.classList.add('ia');
    if (sh.link && ctx.mode === 'show') { el.dataset.link = JSON.stringify(sh.link); el.classList.add('has-link'); }

    switch (sh.type) {
      case 'line':
        el.appendChild(lineSVG(sh, design, ctx, { interactive }));
        break;
      case 'image':
        el.appendChild(pictureEl(sh, design, opts));
        if (sh.line && sh.line.t !== 'none' && sh.line.c) el.appendChild(geomSVG(Object.assign({}, sh, { fill: { t: 'none' } }), design, ctx, {}));
        if (sh.shadow) el.style.filter = R.shadowCSS(sh.shadow, design);
        break;
      case 'table':
        el.appendChild(tableEl(sh, design, ctx, opts));
        break;
      case 'chart':
        if (L.chart) el.appendChild(L.chart.render(sh.chart, sh.w, sh.h, design));
        break;
      case 'wordart':
        el.appendChild(R.wordart(sh, design, ctx));
        break;
      case 'group': {
        for (const k of sh.kids || []) el.appendChild(R.shape(k, ctx, { ox: sh.x, oy: sh.y, inGroup: true, deco: opts.deco }));
        break;
      }
      default: {
        const hasGeom = (sh.fill && sh.fill.t !== 'none') || (sh.line && sh.line.t !== 'none' && sh.line.c) || (sh.geom && sh.geom !== 'rect' && sh.type === 'shape');
        /* an empty placeholder shows its fill and outline everywhere, as PowerPoint 2016 prints a title bar left
           empty (LibreOffice's empty-title-placeholder); only its prompt is an editing aid */
        if (hasGeom) el.appendChild(geomSVG(sh, design, ctx, { interactive }));
        if (sh.tx) {
          const empty = L.txt.isEmpty(sh.tx);
          const rect = L.geom.textRect(sh);
          if (!(empty && sh.ph && ctx.mode !== 'edit')) {
            const tb = R.textBody(sh, sh.tx, design, ctx, rect, {});
            if (sh.shadow && !hasGeom) tb.style.filter = R.shadowCSS(sh.shadow, design);
            el.appendChild(tb);
            /* text bent by a warp: drawn bent, its text body kept under it for editing */
            const bent = !empty && sh.tx.warp && R.warpedText(sh, sh.tx, design, ctx);
            if (bent) { el.classList.add('warped'); el.appendChild(bent); }
          }
          if (empty && (sh.ph || (sh.sa && sh.sa.role === 'node')) && ctx.mode === 'edit' && ctx.prompts !== false) {
            const ptype = sh.ph ? sh.ph.type : null;
            /* the prompt in the UI's language (the file keeps the English one, pptx-write.js) */
            const prompt = L.t(!sh.ph ? '[Text]' : L.model.PROMPTS[ptype] != null ? L.model.PROMPTS[ptype] : 'Click to add text');
            if (prompt) {
              const ptx = Object.assign({}, sh.tx, { ps: [L.txt.para(prompt, sh.tx.ps[0] && sh.tx.ps[0].pp, sh.tx.ps[0] && (sh.tx.ps[0].end || (sh.tx.ps[0].rs[0] && L.txt.runProps(sh.tx.ps[0].rs[0]))), sh.tx.ps[0] ? sh.tx.ps[0].lvl : 0)] });
              const pe = R.textBody(sh, ptx, design, ctx, rect, {});
              pe.classList.add('prompt');
              el.appendChild(pe);
            }
            if (ptype === 'obj' || ptype === 'tbl' || ptype === 'chart') {
              const pal = h('div', { class: 'ph-content' });
              const icons = ptype === 'obj' ? CONTENT_ICONS : CONTENT_ICONS.filter((c) => c[0] === (ptype === 'tbl' ? 'table' : 'chart'));
              for (const [k, tip] of icons) pal.appendChild(h('button', { class: 'ph-ico', 'data-content-act': k, 'data-tip': tip, html: L.icons ? L.icons.get('ct_' + k) : '' }));
              el.appendChild(pal);
            }
            if (sh.ph) el.classList.add('ph-empty');
          }
        }
      }
    }
    if (sh.ph && ctx.mode === 'edit' && !opts.deco) el.classList.add('is-ph');
    return el;
  };

  /* header / footer (from pres.hf, overridable per slide) */
  function footers(ctx, root) {
    const { pres, slide, design } = ctx;
    const hf = Object.assign({}, pres.hf || {}, slide.hf || {});
    if (!hf.dt && !hf.num && !hf.ftr) return;
    if (hf.notOnTitle && slide.layout === 'title') return;
    const has = (t) => slide.shapes.some((x) => x.ph && x.ph.type === t);
    const mk = (type, run) => {
      const r = design.ph[type];
      if (!r) return;
      const sh = { id: 'hf-' + type, type: 'text', ph: { type }, x: r.x, y: r.y, w: r.w, h: r.h, tx: L.txt.body([{ lvl: 0, pp: {}, rs: [run] }], { anchor: 't' }) };
      const el = R.shape(sh, Object.assign({}, ctx, { mode: ctx.mode === 'edit' ? 'thumb' : ctx.mode }), { deco: true });
      el.classList.add('hf');
      root.appendChild(el);
    };
    if (hf.dt && !has('dt')) mk('dt', hf.dtAuto ? { t: '', fld: hf.dtFmt || 'datetime1' } : { t: hf.dtText || '' });
    if (hf.ftr && !has('ftr') && hf.ftrText) mk('ftr', { t: hf.ftrText });
    if (hf.num && !has('sldNum')) mk('sldNum', { t: '', fld: 'slidenum' });
  }

  /** Render a complete slide. opts: {mode:'edit'|'thumb'|'show'|'print', index} */
  R.slide = function (pres, slide, opts) {
    opts = opts || {};
    const mode = opts.mode || 'thumb';
    const design = L.model.design(pres, slide);
    const W = pres.W, H = pres.H;
    const root = h('div', { class: 'sl sl-' + mode });
    root.style.width = W + 'px';
    root.style.height = H + 'px';
    root.dataset.slide = slide.id;
    const index = opts.index != null ? opts.index : pres.slides.indexOf(slide);
    const ctx = { pres, slide, design, mode, num: index + (pres.firstNum || 1), prompts: opts.prompts };
    const isTitle = slide.layout === 'title';
    const lkDeco = slide.lkey && design.layoutDecos ? design.layoutDecos[slide.lkey] : null;
    const lkBg = slide.lkey && design.layoutBgs ? design.layoutBgs[slide.lkey] : null;
    const bgFill = slide.bg || lkBg || (isTitle && design.titleBg) || design.bg;
    /* shapes filled with "Background" take this slide's background */
    R.curBg = bgFill && bgFill.t !== 'bg' ? bgFill : null;
    root.appendChild(R.background(bgFill, design, W, H));
    if (!slide.hideMaster) {
      const layer = h('div', { class: 'sl-master' });
      const deco = isTitle && design.titleDeco ? design.titleDeco : lkDeco ? (design.layoutShowMaster?.[slide.lkey] ? (design.deco || []).concat(lkDeco) : lkDeco) : design.deco || [];
      for (const d of deco) layer.appendChild(R.shape(d, ctx, { deco: true }));
      root.appendChild(layer);
    }
    footers(ctx, root);
    for (const sh of slide.shapes) {
      const el = R.shape(sh, ctx, {});
      if (mode === 'show') {
        const aw = h('div', { class: 'aw' });
        aw.dataset.sid = sh.id;
        aw.appendChild(el);
        root.appendChild(aw);
      } else root.appendChild(el);
    }
    return root;
  };

  /** Scaled thumbnail element of fixed pixel width */
  R.thumb = function (pres, slide, width, opts) {
    const k = width / pres.W;
    const box = h('div', { class: 'thumb-box' });
    box.style.width = Math.round(width) + 'px';
    box.style.height = Math.round(pres.H * k) + 'px';
    const el = R.slide(pres, slide, Object.assign({ mode: 'thumb' }, opts || {}));
    el.style.transform = `scale(${k})`;
    el.style.transformOrigin = '0 0';
    box.appendChild(el);
    return box;
  };

  /* small swatch background for a fill (UI) */
  R.swatch = (fill, design) => R.fillCSS(fill, design);
})();
