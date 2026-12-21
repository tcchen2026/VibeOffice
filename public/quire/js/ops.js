/* Quire — model editing operations. All functions assume they run inside D.tx(). */
(function () {
  'use strict';
  const L = window.L, D = L.D;
  const O = (L.O = {});
  const doc = () => D.doc;

  /* ---------- revision marks ---------- */
  O.author = () => L.store.get('userName', 'Quire User');
  O.initials = () => L.store.get('userInitials', (O.author().match(/\b\w/g) || ['Q']).join('').slice(0, 3).toUpperCase());
  O.revStamp = () => ({ author: O.author(), date: new Date().toISOString().replace(/\.\d+Z$/, 'Z'), id: D.nid() });
  O.tracking = () => !!doc().settings.track;

  /* ---------- inserting text ---------- */
  const insertIndex = pos => D.insertIndex(pos.p, pos.o, pos.edge);
  // Keep typing inside the same end marker until the user moves the caret.
  function afterInsert(pos, p, o) {
    const next = D.pos(p, o);
    if (pos.edge?.before) next.edge = { before: pos.edge.before };
    return next;
  }
  /** formatting new text should get at pos when no explicit pending format exists */
  O.inheritRPr = function (pos) {
    const p = pos.p;
    let src = D.itemBefore(p, pos.o);
    let fromBefore = !!src;
    if (src && (src.t === 'fn' || src.t === 'en' || src.t === 'img' || src.t === 'shape' || src.t === 'group' || src.t === 'chart')) src = null;
    if (!src) { src = D.itemAfter(p, pos.o); fromBefore = false; }
    if (src && (src.t === 'img' || src.t === 'shape' || src.t === 'group' || src.t === 'fn' || src.t === 'en' || src.t === 'chart')) src = null;
    const r = L.clone(src ? src.rPr : p.rPr) || {};
    delete r.ins; delete r.del; delete r.chg;
    /* typing after a footnote/endnote reference or hyperlink end should not continue the reference style */
    if (D.isStyle(doc(), r.style, 'footnote reference', 'endnote reference', 'annotation reference', 'CommentReference')) { delete r.style; delete r.vert; }
    if (fromBefore && r.link) {
      /* only stay inside the link when there is more link text after the caret */
      const nx = D.itemAfter(p, pos.o);
      if (!nx || !nx.rPr || nx.rPr.link !== src.rPr.link && JSON.stringify(nx.rPr.link) !== JSON.stringify(src.rPr.link)) { delete r.link; if (D.isStyle(doc(), r.style, 'Hyperlink', 'FollowedHyperlink')) delete r.style; }
    }
    return r;
  };
  O.insertText = function (pos, text, rPr) {
    if (!text) return pos;
    const p = D.touch(pos.p);
    const r = rPr ? L.clone(rPr) : O.inheritRPr(pos);
    if (O.tracking()) r.ins = O.revStamp(); else delete r.ins;
    delete r.del;
    const i = insertIndex(pos);
    /* append into the previous text run when formatting matches (keeps runs compact) */
    const prev = p.runs[i - 1];
    if (prev && prev.t === 'text' && D.sameRPr(prev.rPr, r)) prev.text += text;
    else {
      const next = p.runs[i];
      if (next && next.t === 'text' && D.sameRPr(next.rPr, r)) next.text = text + next.text;
      else p.runs.splice(i, 0, D.text(text, r));
    }
    return afterInsert(pos, p, pos.o + text.length);
  };
  /** Use the cut's insertion point, including which side of a field marker it is on. */
  O.replaceText = function (p, a, b, text, rPr) {
    return O.insertText(O.deleteRange(D.pos(p, a), D.pos(p, b)), text, rPr);
  };
  /** insert an inline item (tab, break, image, field markers...) */
  O.insertItem = function (pos, item) {
    const p = D.touch(pos.p);
    if (!item.rPr) item.rPr = O.inheritRPr(pos);
    if (O.tracking() && D.ilen(item)) item.rPr.ins = O.revStamp();
    let i;
    if (D.isMarker(item)) { i = D.splitAt(p, pos.o); while (i < p.runs.length && D.isMarker(p.runs[i])) i++; /* keep marker order when several land on one offset */ }
    else i = insertIndex(pos);
    p.runs.splice(i, 0, item);
    return afterInsert(pos, p, pos.o + D.ilen(item));
  };
  /** insert text that may contain \n (new paragraph), \t, \v (line break), \f (page break) */
  O.insertPlain = function (pos, str, rPr) {
    const parts = String(str).replace(/\r\n?/g, '\n').split('\n');
    parts.forEach((part, k) => {
      if (k > 0) pos = O.splitPara(pos);
      let buf = '';
      const flush = () => { if (buf) { pos = O.insertText(pos, buf, rPr); buf = ''; } };
      for (const ch of part) {
        if (ch === '\t') { flush(); pos = O.insertItem(pos, D.item('tab', null, rPr ? L.clone(rPr) : null)); }
        else if (ch === '\v' || ch === ' ') { flush(); pos = O.insertItem(pos, D.item('br', { type: 'line' }, rPr ? L.clone(rPr) : null)); }
        else if (ch === '\f') { flush(); pos = O.insertItem(pos, D.item('br', { type: 'page' }, rPr ? L.clone(rPr) : null)); }
        else buf += ch;
      }
      flush();
    });
    return pos;
  };

  /* ---------- paragraphs ---------- */
  O.containerOf = (p) => { const r = D.info(doc(), p); return r ? r.cont : null; };
  /** Split paragraph at pos; returns position at the start of the new (second) paragraph. */
  O.splitPara = function (pos, opts) {
    const d = doc();
    const p = D.touch(pos.p);
    const info = D.info(d, p);
    const cont = D.touchList(info.cont);
    const n = D.plen(p);
    /* end markers at the split point (field, comment, bookmark ends) stay with the first half */
    const i = insertIndex(pos);
    const tail = p.runs.splice(i);
    const np = D.para(tail, L.clone(p.pPr), L.clone(p.rPr));
    /* the paragraph mark (and with it a section break) belongs to the second half */
    if (p.sect) { np.sect = p.sect; delete p.sect; }
    if (p.mark) { np.mark = p.mark; delete p.mark; }
    const st = d.styles[p.pPr.style || 'Normal'];
    if (pos.o >= n && st && st.next && st.next !== st.id && !(opts && opts.keepStyle)) {
      np.pPr = { style: st.next };
      if (st.next === 'Normal') delete np.pPr.style;
      /* the new mark takes the mark formatting minus style-specific direct formatting */
      np.rPr = {};
    }
    if (pos.o === 0 && n > 0) {
      /* splitting at the start: the empty first part keeps the formatting, but page-break-before moves along */
      if (p.pPr.pageBreakBefore) { np.pPr.pageBreakBefore = true; delete p.pPr.pageBreakBefore; }
    }
    delete np.pPr.dropCap;
    L.preserve?.splitControls(d, p, np);
    if (O.tracking()) p.mark = { ins: O.revStamp() };
    cont.blocks.splice(cont.blocks.indexOf(p) + 1, 0, np);
    d._idxDirty = true;
    return afterInsert(pos, np, 0);
  };
  /** Join paragraph p with the paragraph that follows it in the same container. Returns the join position. */
  O.joinNext = function (p) {
    const d = doc();
    const info = D.info(d, p);
    const cont = info.cont;
    const idx = cont.blocks.indexOf(p);
    const q = cont.blocks[idx + 1];
    if (!q || q.t !== 'p') return null;
    D.touch(p); D.touch(q); D.touchList(cont);
    L.preserve?.joinControls(d, p, q);
    const o = D.plen(p);
    const pEmpty = o === 0 && !p.runs.length;
    if (pEmpty) { p.pPr = L.clone(q.pPr); p.rPr = L.clone(q.rPr); }
    p.runs = p.runs.concat(q.runs);
    if (q.sect) p.sect = q.sect; else delete p.sect;
    if (q.mark) p.mark = q.mark; else delete p.mark;
    q.runs = [];
    cont.blocks.splice(idx + 1, 1);
    D.normalize(p);
    d._idxDirty = true;
    return D.pos(p, o);
  };

  /* ---------- deleting ---------- */
  // Markers at a precede the replacement and those at b follow it. In
  // between, close ranges that started on the left and open any surviving
  // ranges on the right. Bookmark and comment ranges can overlap.
  O.markersInCut = function (a, b, paras = D.parasBetween(doc(), a.p, b.p)) {
    const left = [], right = [], remove = new Set(), open = [], ranges = new Map();
    for (const p of paras) {
      let o = 0;
      const middle = p !== a.p && p !== b.p;
      for (const it of p.runs) {
        if (p === b.p && o > b.o) break;
        const n = D.ilen(it);
        if (n || (p === a.p && o < a.o)) { o += n; continue; }
        const first = p === a.p && o === a.o, last = p === b.p && o === b.o;
        let onLeft = first;
        if (it.t === 'bs' || it.t === 'cs') {
          ranges.set(it.t[0] + it.id, { it, first, middle });
        } else if (it.t === 'be' || it.t === 'ce') {
          const start = ranges.get(it.t[0] + it.id);
          onLeft = !last && (!start || start.first);
          if (middle && start?.middle) { remove.add(start.it); remove.add(it); }
        } else if (it.t === 'fb') open.push({ begin: it, last });
        else if (it.t === 'fs' && open.at(-1)?.begin.fid === it.fid) open.at(-1).sep = it;
        else if (it.t === 'fe') {
          if (open.at(-1)?.begin.fid === it.fid) {
            // Remove whole results, except empty entries (XE, TC) exactly
            // at either boundary. A partial result keeps all its markers.
            const f = open.pop();
            if (!first && !f.last) {
              remove.add(f.begin);
              if (f.sep) remove.add(f.sep);
              remove.add(it);
            }
          } else onLeft = !last;
        } else if (middle) continue;
        (onLeft ? left : right).push(it);
      }
    }
    return { left: left.filter(it => !remove.has(it)), right: right.filter(it => !remove.has(it)), remove };
  };
  function replaceRuns(p, from, to, left, right, replacement = []) {
    const start = D.splitAt(p, from);
    let end = D.splitAt(p, to);
    while (end < p.runs.length && D.isMarker(p.runs[end])) end++;
    p.runs = p.runs.slice(0, start).concat(left, replacement, right, p.runs.slice(end));
    D.normalize(p);
  }
  /** remove items in [a,b) of one paragraph (no tracking) */
  function cutRange(p, a, b, markers) {
    D.touch(p);
    if (p === a.p || p === b.p) {
      replaceRuns(p, p === a.p ? a.o : 0, p === b.p ? b.o : D.plen(p),
        p === a.p ? markers.left : [], p === b.p ? markers.right : []);
    } else {
      // A cell that survives the cut keeps its own non-range markers.
      p.runs = p.runs.filter(it => D.isMarker(it) && !it.fid && !['bs', 'be', 'cs', 'ce'].includes(it.t));
    }
  }
  /** mark [a,b) as deleted (tracked). Inserted text by anyone is removed outright when deleted (as Word does for your own insertions). */
  function trackDelete(p, a, b, remove) {
    if (a >= b && !remove.size) return;
    D.touch(p);
    const i0 = D.splitAt(p, a);
    let i1 = D.splitAt(p, b);
    while (i1 < p.runs.length && D.isMarker(p.runs[i1])) i1++;
    const stamp = O.revStamp();
    const out = [];
    for (let i = i0; i < i1; i++) {
      const it = p.runs[i];
      // A whole deleted field includes its code and all its delimiters.
      // The end often sits exactly at b, beside other untouched markers.
      if (D.isMarker(it) && !(it.fid && remove.has(it))) { out.push(it); continue; }
      if (it.rPr && it.rPr.ins && it.rPr.ins.author === stamp.author) continue; /* deleting own insertion */
      if (it.rPr && it.rPr.del) { out.push(it); continue; }
      const c = Object.assign({}, it, { rPr: Object.assign({}, it.rPr, { del: stamp }) });
      out.push(c);
    }
    p.runs.splice(i0, i1 - i0, ...out);
    D.normalize(p);
  }
  /**
   * Delete the range [a,b) (positions in one story). Returns the resulting caret position.
   * Paragraph marks inside the range are removed (paragraphs merge), whole tables inside are removed,
   * partially covered tables only have their covered cell contents cleared.
   */
  O.deleteRange = function (a, b) {
    const d = doc();
    [a, b] = D.order(d, a, b);
    if (D.eqPos(a, b)) return a;
    L.preserve?.deleteControls(d, a, b);
    const paras = a.p === b.p ? [a.p] : D.parasBetween(d, a.p, b.p);
    const markers = O.markersInCut(a, b, paras);
    const tracking = O.tracking();
    const pos = tracking ? trackDeleteRange(a, b, paras, markers.remove) : D.pos(a.p, a.o);
    if (markers.left.length || markers.right.length) pos.edge = { after: markers.left.at(-1), before: markers.right[0] };
    if (tracking) return pos;
    if (a.p === b.p) { cutRange(a.p, a, b, markers); return pos; }
    const ia = D.info(d, a.p), ib = D.info(d, b.p);
    if (ia.cont === ib.cont) {
      const cont = D.touchList(ia.cont);
      const i0 = cont.blocks.indexOf(a.p), i1 = cont.blocks.indexOf(b.p);
      cutRange(a.p, a, b, markers);
      cutRange(b.p, a, b, markers);
      /* Removing the intervening paragraphs also removes their section breaks. */
      cont.blocks.splice(i0 + 1, i1 - i0 - 1);
      d._idxDirty = true;
      O.joinNext(a.p);
      return pos;
    }
    /* cross-container (tables involved) */
    const top = D.topBlock(d, a.p).cont;
    const firstTop = D.topBlock(d, a.p), lastTop = D.topBlock(d, b.p);
    /* whole tables strictly inside the range at the story's top level are removed */
    const removeTbls = [];
    if (firstTop.cont === lastTop.cont) {
      for (let i = firstTop.i + 1; i < lastTop.i; i++) if (top.blocks[i].t === 'tbl') removeTbls.push(top.blocks[i]);
    }
    for (const p of paras) {
      const inRemoved = removeTbls.some((t) => D.info(d, p).parents.some((x) => x.tbl === t));
      if (inRemoved) continue;
      cutRange(p, a, b, markers);
    }
    /* paragraphs fully inside the range at the top level are removed, except the endpoints */
    if (firstTop.cont === lastTop.cont) {
      D.touchList(top);
      const keep = new Set([firstTop.block, lastTop.block]);
      top.blocks = top.blocks.filter((bl, i) => i <= firstTop.i || i >= lastTop.i || keep.has(bl) || (bl.t === 'tbl' && !removeTbls.includes(bl)));
      d._idxDirty = true;
      /* if both ends are paragraphs in the top container and became adjacent, join them */
      if (firstTop.block === a.p && lastTop.block === b.p) {
        if (O.joinNext(a.p)) return pos;
      }
    }
    d._idxDirty = true;
    return pos;
  };
  function trackDeleteRange(a, b, paras, remove) {
    const d = doc();
    for (const p of paras) {
      const s = p === a.p ? a.o : 0, e = p === b.p ? b.o : D.plen(p);
      trackDelete(p, s, e, remove);
      if (p !== b.p) {
        /* deleting the paragraph mark: tracked as a deleted mark unless it was inserted by the author */
        D.touch(p);
        if (p.mark && p.mark.ins && p.mark.ins.author === O.author()) { const q = D.nextPara(d, p); if (q && O.containerOf(q) === O.containerOf(p)) { delete p.mark; O.joinNext(p); } }
        else p.mark = { del: O.revStamp() };
      }
    }
    /* caret goes to the start (Word leaves it before the struck-through text when deleting forward, after when backspacing) */
    return D.pos(a.p, Math.min(a.o, D.plen(a.p)));
  }

  /* ---------- formatting ---------- */
  /** apply fn(rPr) → rPr to every item in [a,b) */
  O.formatRange = function (a, b, fn) {
    const d = doc();
    [a, b] = D.order(d, a, b);
    const paras = D.parasBetween(d, a.p, b.p);
    for (const p of paras) {
      const s = p === a.p ? a.o : 0, e = p === b.p ? b.o : D.plen(p);
      D.touch(p);
      if (s < e) {
        const i0 = D.splitAt(p, s), i1 = D.splitAt(p, e);
        for (let i = i0; i < i1; i++) {
          const it = p.runs[i];
          if (D.isMarker(it)) continue;
          const old = it.rPr || {};
          const nr = fn(Object.assign({}, old), it) || {};
          if (O.tracking() && !old.chg && !old.ins && !D.sameRPr(old, nr)) nr.chg = Object.assign(O.revStamp(), { old: L.clone(old) });
          it.rPr = nr;
        }
        D.normalize(p);
      }
      /* when a whole paragraph is covered (or the selection crosses its mark), the paragraph mark gets the formatting too */
      if ((p !== b.p) || (s === 0 && e === D.plen(p) && e > 0)) p.rPr = fn(Object.assign({}, p.rPr), null) || {};
    }
  };
  /** set or clear run properties. props: {key: value|undefined} */
  O.setRunProps = (a, b, props) => O.formatRange(a, b, (r) => { for (const k in props) { if (props[k] === undefined || props[k] === null) delete r[k]; else r[k] = props[k]; } return r; });
  O.setParaProps = function (paras, fn) {
    for (const p of paras) {
      D.touch(p);
      const before = L.clone(p.pPr);
      const r = fn(p.pPr, p);
      if (r) p.pPr = r;
      if (O.tracking() && !p.pPr.chg && JSON.stringify(before) !== JSON.stringify(p.pPr)) p.pPr.chg = Object.assign(O.revStamp(), { old: before });
    }
  };
  /** current resolved run formatting at a position (what the toolbar shows) */
  O.rPrAt = function (pos) {
    const d = doc();
    const it = D.itemBefore(pos.p, pos.o) || D.itemAfter(pos.p, pos.o);
    const ctx = L.layout && L.layout.tblCtx ? L.layout.tblCtx(pos.p) : null;
    return D.rProps(d, pos.p, it && !D.isMarker(it) ? it : null, ctx);
  };

  /* ---------- copy / structure ---------- */
  /** deep copy of the range as blocks (first/last paragraph partial) */
  O.copyRange = function (a, b, opts) {
    return D.prepareCopiedFields(copyBlocks(a, b, opts));
  };
  function copyBlocks(a, b, opts) {
    const d = doc();
    [a, b] = D.order(d, a, b);
    const copyP = (p, from, to) => D.para(D.sliceRuns(p, from, to), L.preserve ? L.preserve.copyParagraphProperties(p, from, to) : L.clone(p.pPr), L.clone(p.rPr));
    if (opts?.clipTables) {
      const selected = new Set(D.parasBetween(d, a.p, b.p));
      const clip = blk => {
        if (blk.t === 'p') {
          if (!selected.has(blk)) return null;
          const p = copyP(blk, blk === a.p ? a.o : 0, blk === b.p ? b.o : D.plen(blk));
          if (blk.mark) p.mark = L.clone(blk.mark);
          if (blk.sect && blk !== b.p) p.sect = L.clone(blk.sect);
          return p;
        }
        if (blk.t !== 'tbl') return null;
        const rows = [];
        for (const row of blk.rows) {
          const cells = row.cells.map(c => ({ ...c, blocks: c.blocks.map(clip).filter(Boolean) }));
          if (cells.every(c => !c.blocks.length)) continue;
          for (const c of cells) if (!c.blocks.length) c.blocks = [D.para()];
          rows.push({ ...row, cells });
        }
        return rows.length ? L.clone({ ...blk, rows }) : null;
      };
      const first = D.topBlock(d, a.p), last = D.topBlock(d, b.p);
      if (first?.i >= 0 && last?.i >= 0 && first.cont === last.cont)
        return first.cont.blocks.slice(first.i, last.i + 1).map(clip).filter(Boolean);
    }
    if (a.p === b.p) {
      const p = copyP(a.p, a.o, b.o);
      p.partial = true;
      return [p];
    }
    const ia = D.info(d, a.p), ib = D.info(d, b.p);
    const out = [];
    if (ia.cont === ib.cont) {
      const bl = ia.cont.blocks;
      const i0 = bl.indexOf(a.p), i1 = bl.indexOf(b.p);
      for (let i = i0; i <= i1; i++) {
        const blk = bl[i];
        if (blk === a.p) out.push(copyP(blk, a.o, D.plen(blk)));
        else if (blk === b.p) { const q = copyP(blk, 0, b.o); q.partial = true; out.push(q); }
        else out.push(L.clone(blk));
        if (blk.t === 'p' && blk.sect && blk !== b.p) out[out.length - 1].sect = L.clone(blk.sect);
      }
      return out.map((x) => { if (x.t === 'p') x.id = D.nid(); return x; });
    }
    /* across containers: copy top-level blocks spanning the selection */
    const fa = D.topBlock(d, a.p), fb = D.topBlock(d, b.p);
    if (fa.cont === fb.cont) {
      for (let i = fa.i; i <= fb.i; i++) {
        const blk = fa.cont.blocks[i];
        if (blk === a.p) out.push(copyP(blk, a.o, D.plen(blk)));
        else if (blk === b.p) { const q = copyP(blk, 0, b.o); q.partial = true; out.push(q); }
        else out.push(L.clone(blk));
      }
      return out;
    }
    for (const p of D.parasBetween(d, a.p, b.p)) out.push(copyP(p, p === a.p ? a.o : 0, p === b.p ? b.o : D.plen(p)));
    return out;
  }
  const noteStore = it => it.t === 'fn' || it.t === 'en' ? it.t : it.t === 'cs' || it.t === 'ce' ? 'comments' : null;
  // Only referenced stories travel with the selection. Exclude the paragraph index,
  // which repeats paragraphs already present in blocks.
  O.copyBodies = function (blocks, source) {
    const bodies = { fn: L.dict(), en: L.dict(), comments: L.dict() };
    function collect(list) {
      D.walk({ blocks: list }, p => {
        if (p.t !== 'p') return;
        for (const it of p.runs) {
          const kind = noteStore(it);
          if (!kind || it.self || Object.hasOwn(bodies[kind], it.id) || !Object.hasOwn(source[kind], it.id)) continue;
          const { paras, ...body } = source[kind][it.id];
          bodies[kind][it.id] = L.clone(body);
          collect(body.blocks);
        }
      });
    }
    collect(blocks);
    return bodies;
  };
  // Called after cloning the pasted blocks and inside the insertion's transaction.
  // Each footnote reference owns a separate body. A comment range's two ends share an ID.
  function pasteBodies(blocks, bodies, d, moving) {
    const comments = new Map(), active = new Set(), missing = new Set(), next = {};
    function copyBody(kind, old) {
      if (moving && (kind !== 'comments' || moving.has('c' + old)) && d[kind][old]) return old;
      if (kind === 'comments' && comments.has(old)) return comments.get(old);
      const src = bodies?.[kind] && Object.hasOwn(bodies[kind], old) && bodies[kind][old], key = kind + ':' + old;
      if (!src?.blocks || active.has(key)) { missing.add(kind); return null; }
      next[kind] ??= D.nextNoteId(d, kind);
      const id = String(next[kind]++);
      const body = D.cloneStory(src, id);
      D.touchKey(d, kind); d[kind][id] = body;
      if (kind === 'comments') comments.set(old, id);
      active.add(key);
      remap(body.blocks, body);
      active.delete(key);
      return id;
    }
    function remap(list, owner) {
      const anchors = new Map();
      D.walk({ blocks: list }, (p, cont, i, story) => {
        if (p.t !== 'p') return;
        p.runs = p.runs.filter(it => {
          const kind = noteStore(it);
          if (!kind) return true;
          if (it.self) {
            if (owner?.kind !== kind) return false;
            it.id = owner.id;
          } else {
            const id = copyBody(kind, String(it.id));
            if (id == null) return false;
            it.id = id;
            if (kind === 'comments') {
              if (!anchors.has(id)) anchors.set(id, { story });
              anchors.get(id)[it.t] = true;
            }
          }
          return true;
        });
      });
      // Clip a comment that starts or ends outside the selection to the pasted text.
      for (const [id, range] of anchors) {
        if (!range.cs) D.firstPara(range.story.blocks).runs.unshift(D.item('cs', { id }));
        if (!range.ce) D.lastPara(range.story.blocks).runs.push(D.item('ce', { id }));
      }
    }
    remap(blocks);
    for (const id of comments.values()) {
      const body = d.comments[id];
      if (body.parent != null) body.parent = comments.get(String(body.parent));
    }
    if (missing.has('fn')) L.ui.toast(L.t('A footnote marker was removed because its note was missing from the clipboard.'));
    if (missing.has('en')) L.ui.toast(L.t('An endnote marker was removed because its note was missing from the clipboard.'));
    if (missing.has('comments')) L.ui.toast(L.t('A comment marker was removed because its comment was missing from the clipboard.'));
    d._idxDirty = true;
  }
  /** plain text of a range (paragraphs separated by \r\n for clipboard) */
  O.textRange = function (a, b, sep) {
    const d = doc();
    [a, b] = D.order(d, a, b);
    const paras = D.parasBetween(d, a.p, b.p);
    const out = [];
    for (const p of paras) {
      const s = p === a.p ? a.o : 0, e = p === b.p ? b.o : D.plen(p);
      let t = '';
      let pos = 0;
      for (const it of p.runs) {
        const n = D.ilen(it);
        const s0 = pos, e0 = pos + n;
        pos = e0;
        if (!n || e0 <= s || s0 >= e) continue;
        if (it.rPr && it.rPr.del) continue;
        if (it.t === 'text') t += it.text.slice(Math.max(0, s - s0), Math.min(n, e - s0));
        else if (it.t === 'tab') t += '\t';
        else if (it.t === 'br') t += it.type === 'page' ? '\f' : '\v';
        else if (it.t === 'sym') t += it.char || '';
        else if (it.t === 'fn' || it.t === 'en') t += it.mark || '';
      }
      out.push(t.replace(/\v/g, sep === '\n' ? '\n' : '\v'));
    }
    return out.join(sep == null ? '\r\n' : sep);
  };
  // A cut leaves bookmarks and comments at the deletion point until the
  // text is pasted. Transfer complete pairs only. An intervening edit can
  // give the old range new text, in which case it must stay where it is.
  function moveRanges(blocks, source, dragging) {
    const first = new Map(), moving = new Set();
    const key = it => it.t === 'bs' || it.t === 'be' ? 'b' + it.id : it.t === 'cs' || it.t === 'ce' ? 'c' + it.id : null;
    const fragment = { blocks };
    D.walk(fragment, (p, cont, i, story) => {
      if (story !== fragment || p.t !== 'p') return;
      for (const it of p.runs) {
        if (it.t === 'bs' || it.t === 'cs') first.set(key(it), it);
        if ((it.t === 'be' || it.t === 'ce') && first.has(key(it))) moving.add(key(it));
      }
    });
    if (!moving.size) return moving;
    const anchors = new Map(), affected = new Set();
    D.walk(source, (p, cont, i, story) => {
      if (story !== source || p.t !== 'p') return;
      let o = 0;
      for (const it of p.runs) {
        const id = key(it);
        if (id && moving.has(id)) {
          const start = anchors.get(id);
          if (it.t === 'bs' && first.get(id).name !== it.name) moving.delete(id);
          else if (start && !dragging && (start.p !== p || start.o !== o)) moving.delete(id);
          else { anchors.set(id, { p, o }); affected.add(p); }
        }
        o += D.ilen(it);
      }
    });
    for (const p of affected) {
      const runs = p.runs.filter(it => !moving.has(key(it)));
      if (runs.length !== p.runs.length) { D.touch(p).runs = runs; D.normalize(p); }
    }
    return moving;
  }
  // Prepare a whole paste once, even when its contents go into separate cells.
  O.preparePaste = function (blocks, opts) {
    const d = doc();
    if (opts?.cutId) D.hist.cur.pasteId = opts.cutId;
    const moving = opts?.moveFrom ? moveRanges(blocks, opts.moveFrom, !opts.cutId) : null;
    blocks = D.cloneBlocks(blocks, moving);
    if (opts && 'bodies' in opts) pasteBodies(blocks, opts.bodies, d, moving);
    if (L.preserve?.controls({ main: { blocks }, hf: {}, fn: {}, en: {}, comments: {} }).records.size) { D.touchKey(d, 'keep'); d.keep = d.keep || {}; d.keep.controls = true; }
    if (O.tracking()) {
      const st = O.revStamp();
      const mark = (bl) => { for (const b of bl) { if (b.t === 'p') { for (const it of b.runs) if (D.ilen(it) || it.fid) it.rPr = Object.assign({}, it.rPr, { ins: st }); } else if (b.t === 'tbl') for (const r of b.rows) for (const c of r.cells) mark(c.blocks); } };
      mark(blocks);
    }
    return blocks;
  };
  /**
   * Insert blocks at pos. The first block (if a paragraph) merges into the paragraph at pos;
   * the last one (if paragraph and "partial") merges with the remainder. Returns the end position.
   */
  O.insertBlocks = function (pos, blocks, opts) {
    if (!blocks.length) return pos;
    return O.insertPrepared(pos, O.preparePaste(blocks, opts), opts);
  };
  O.insertPrepared = function (pos, blocks, opts) {
    const d = doc();
    const keepSrcFmt = !opts || opts.keepFormat !== false;
    if (blocks.length === 1 && blocks[0].t === 'p') {
      const src = blocks[0];
      L.preserve?.inlineControls(src);
      const p = D.touch(pos.p);
      const i = insertIndex(pos);
      const items = src.runs.map((it) => Object.assign({}, it));
      if (!keepSrcFmt) for (const it of items) it.rPr = Object.assign(O.inheritRPr(pos), it.rPr && it.rPr.ins ? { ins: it.rPr.ins } : {});
      p.runs.splice(i, 0, ...items);
      const n = items.reduce((s, it) => s + D.ilen(it), 0);
      D.normalize(p);
      /* a complete pasted paragraph (not partial) brings its formatting when the target is empty */
      if (!src.partial && !D.plen(p) - n && keepSrcFmt) p.pPr = Object.assign({}, src.pPr);
      return afterInsert(pos, p, pos.o + n);
    }
    /* multi-block: split target, insert between */
    const startP = pos.p;
    const wasEmpty = D.plen(startP) === 0;
    const after = O.splitPara(pos, { keepStyle: true });
    const info = D.info(d, startP);
    const cont = D.touchList(info.cont);
    let insertAt = cont.blocks.indexOf(startP) + 1;
    let first = 0;
    if (blocks[0].t === 'p' && !blocks[0].pPr.sdts?.length && !blocks[0].pPr.sdte?.length) {
      const p = D.touch(startP);
      p.runs = p.runs.concat(blocks[0].runs);
      if (wasEmpty || pos.o === 0) { p.pPr = L.clone(blocks[0].pPr); p.rPr = L.clone(blocks[0].rPr); }
      if (blocks[0].sect) p.sect = blocks[0].sect;
      D.normalize(p);
      first = 1;
    }
    let lastIdx = blocks.length;
    let endPos = null;
    const last = blocks[blocks.length - 1];
    if (blocks.length > 1 && last.t === 'p' && last.partial && !last.pPr.sdts?.length && !last.pPr.sdte?.length) {
      const q = D.touch(after.p);
      const n = last.runs.reduce((s, it) => s + D.ilen(it), 0);
      q.runs = last.runs.concat(q.runs);
      if (!D.plen(q) - n) { /* keep target paragraph's formatting otherwise */ }
      D.normalize(q);
      endPos = D.pos(q, n);
      lastIdx = blocks.length - 1;
    }
    const mid = blocks.slice(first, lastIdx);
    for (const b of mid) delete b.partial;
    cont.blocks.splice(insertAt, 0, ...mid);
    d._idxDirty = true;
    if (!endPos) endPos = D.pos(after.p, 0);
    /* an empty trailing paragraph created by the split is removed when the paste ended with a full paragraph */
    if (!endPos.o && !D.plen(after.p) && mid.length && mid[mid.length - 1].t === 'p' && after.p !== startP && !after.p.sect) {
      const ai = cont.blocks.indexOf(after.p);
      const prevB = cont.blocks[ai - 1];
      if (ai > 0 && prevB.t === 'p' && cont.blocks.length > 1 && cont.blocks[ai + 1]) {
        cont.blocks.splice(ai, 1);
        d._idxDirty = true;
        return D.pos(prevB, D.plen(prevB));
      }
    }
    return endPos;
  };
  /** insert a block (table, etc.) at pos: splits the paragraph if needed. Returns first paragraph inside the inserted block. */
  O.insertBlockAt = function (pos, block) {
    const d = doc();
    const p = pos.p;
    const n = D.plen(p);
    const info = D.info(d, p);
    const cont = D.touchList(info.cont);
    let idx;
    if (pos.o === 0 && n > 0) idx = cont.blocks.indexOf(p);
    else if (pos.o === 0 && n === 0) idx = cont.blocks.indexOf(p);
    else if (pos.o >= n) idx = cont.blocks.indexOf(p) + 1;
    else { const np = O.splitPara(pos, { keepStyle: true }); idx = cont.blocks.indexOf(np.p); }
    cont.blocks.splice(idx, 0, block);
    /* a table must be followed by a paragraph */
    if (!cont.blocks[idx + 1]) cont.blocks.push(D.para([], {}, {}));
    d._idxDirty = true;
    return block;
  };
  /** remove a block from its container, keeping at least one paragraph */
  O.removeBlock = function (block) {
    const d = doc();
    let cont = null;
    if (block.t === 'p') cont = D.info(d, block).cont;
    else { const ti = D.tblInfo(d, block); cont = ti && ti.cont; }
    if (!cont) return null;
    D.touchList(cont);
    const i = cont.blocks.indexOf(block);
    cont.blocks.splice(i, 1);
    if (!cont.blocks.length) cont.blocks.push(D.para());
    d._idxDirty = true;
    const nb = cont.blocks[Math.min(i, cont.blocks.length - 1)];
    const p = nb.t === 'p' ? nb : D.firstPara([nb]);
    return D.pos(p, 0);
  };

  /* ---------- fields ---------- */
  /** insert a field: begin marker, result text, end marker */
  O.insertField = function (pos, instr, resultText, rPr) {
    const fid = D.newFid();
    const base = rPr ? L.clone(rPr) : O.inheritRPr(pos);
    delete base.ins; delete base.del;
    if (O.tracking()) base.ins = O.revStamp();
    const p = D.touch(pos.p);
    const mk = (t, extra) => D.item(t, Object.assign({ fid }, extra || {}), L.clone(base));
    const items = [mk('fb', { instr: ' ' + String(instr).trim() + ' ' }), mk('fs')];
    if (resultText) items.push(D.text(String(resultText), L.clone(base)));
    items.push(mk('fe'));
    /* the markers go in as one ordered run (inserting them one by one at the same offset would reverse them) */
    p.runs.splice(insertIndex(pos), 0, ...items);
    return afterInsert(pos, p, pos.o + (resultText ? String(resultText).length : 0));
  };
  /** Start at the known begin paragraph when possible. An earlier update
      may have moved the field, so verify that the run is still there. */
  O.findField = function (story, fid, begin, paragraph) {
    const out = {}, paras = story.paras || [];
    const start = paragraph && begin && paras[paragraph._o] === paragraph && paragraph.runs.includes(begin) ? paragraph._o : 0;
    for (let k = start; k < paras.length; k++) {
      const p = paras[k];
      let o = 0;
      for (let i = 0; i < p.runs.length; i++) {
        const it = p.runs[i], n = D.ilen(it);
        if (it.fid === fid) {
          if (it.t === 'fb' && (!begin || begin === it)) out.begin = { p, i, o, it };
          else if (out.begin && it.t === 'fs') out.sep = { p, i, o, it };
          else if (out.begin && it.t === 'fe') out.end = { p, i, o, it };
        } else if (out.sep) {
          if (it.t === 'fb') (out.nested ||= []).push(it);
          else if (it.t === 'sdts' || it.t === 'sdte' || (n && !['text', 'tab', 'br', 'sym'].includes(it.t))) out.hasObjects = true;
        }
        /* Rebuilding the result must not silently accept a pending revision. */
        if (out.begin && (it.rPr?.ins || it.rPr?.del || it.rPr?.chg || it.move)) out.revised = true;
        if (out.end) return out;
        o += n;
      }
      if (out.sep && (p.mark || p.pPr.chg)) out.revised = true;
    }
    return out;
  };
  /* Keep bookmark, comment and permission boundaries at their entry offsets.
     A shorter title can bring a mark up to the page field, never inside it. */
  function keepResultMarks(old, rows, start, end, destinations) {
    for (let i = 0; i < old.length; i++) {
      const p = old[i], row = rows[destinations[i]], marks = [];
      const stop = p === end.p ? end.i : p.runs.length;
      let offset = 0;
      for (let j = i ? 0 : start; j < stop; j++) {
        const it = p.runs[j];
        if (it.t === 'bs' || it.t === 'be' || it.t === 'cs' || it.t === 'ce' || it.t === 'perm') {
          if (row) marks.push({ it, offset });
          else rows.at(-1).runs.push(it);
        }
        offset += D.ilen(it);
      }
      if (!marks.length) continue;
      let limit = 0;
      for (const it of row.runs) { if (it.t === 'fb') break; limit += D.ilen(it); }
      for (const mark of marks.reverse()) row.runs.splice(D.splitAt(row, Math.min(mark.offset, limit)), 0, mark.it);
    }
  }
  // Work only inside the delimiters. Preserving the common prefix and suffix
  // lets bookmarks, comments and formatting follow the text they belong to.
  function updateInlineResult(p, start, end, result, base, separator, selection) {
    const part = { runs: p.runs.slice(start, end.i) };
    const old = D.ptext(part);
    if (old === result && !separator.length) return false;
    let a = 0, b = old.length, c = result.length;
    while (a < b && a < c && old[a] === result[a]) a++;
    if (a && /[\uD800-\uDBFF]/.test(old[a - 1])) a--;
    while (b > a && c > a && old[b - 1] === result[c - 1]) { b--; c--; }
    if (b < old.length && /[\uDC00-\uDFFF]/.test(old[b])) { b++; c++; }
    const { left, right } = O.markersInCut(D.pos(part, a), D.pos(part, b), [part]);
    const style = D.itemAfter(part, a)?.rPr || D.itemBefore(part, a)?.rPr || base;
    const insert = a < c ? [D.text(result.slice(a, c), L.clone(style))] : [];
    replaceRuns(part, a, b, left, right, insert);
    D.touch(p).runs.splice(start, end.i - start, ...separator, ...part.runs);
    if (selection && c !== b) for (const key of ['a', 'f']) {
      const pos = selection[key], offset = end.o - old.length;
      if (pos.p !== p || pos.o < offset + a) continue;
      selection[key] = D.pos(p, pos.o >= offset + b ? pos.o + c - b : Math.min(pos.o, offset + c));
    }
    return true;
  }
  /** Field markers have zero width. Replace exactly the runs between the separator and
      the end, even when the begin, separator and first result have the same offset. */
  O.setFieldResult = function (story, fid, result, opts = {}) {
    const { begin, sep, end } = opts.field || O.findField(story, fid);
    if (!begin || !end) return false;
    const first = (sep || end).p, start = sep ? sep.i + 1 : end.i;
    const separator = sep ? [] : [D.item('fs', { fid }, L.clone(end.it.rPr))];
    if (first === end.p && start > end.i) return false;
    if (typeof result === 'string' && first === end.p) {
      if (updateInlineResult(first, start, end, result, begin.it.rPr, separator, opts.selection)) opts.onChange?.(first);
      return true;
    }

    /* Word often puts the end marker on the following paragraph, alongside a section
       break, a bookmark or the next field. Leave that paragraph completely alone. */
    const d = doc(), a = D.info(d, first), b = D.info(d, end.p);
    if (!a || !b || a.cont !== b.cont || a.i > b.i) return false;
    const separateEnd = first !== end.p && end.i === 0;
    const old = a.cont.blocks.slice(a.i, b.i + (separateEnd ? 0 : 1));
    const last = old.at(-1);
    if (old.some(p => p.t !== 'p' || (p !== last && (p.sect || p.pPr.sdte)) || (p !== first && p.pPr.sdts))) return false;
    const prefix = first.runs.slice(0, start).concat(separator);
    const suffix = separateEnd ? [] : end.p.runs.slice(end.i);
    const rows = typeof result === 'string' ? [D.para(result ? [D.text(result, L.clone(begin.it.rPr))] : [])] : result;
    if (!rows.length || rows.some(p => p.t !== 'p')) return false;
    /* Entries can move when headings are added or removed. Follow the target
       bookmark for the caret and range markers, falling back to the row index. */
    const byKey = new Map();
    if (opts.rowKey) rows.forEach((p, i) => {
      const key = opts.rowKey(p);
      if (key) byKey.set(key, byKey.has(key) ? null : i);
    });
    const destinations = old.map((p, i) => byKey.get(opts.rowKey?.(p)) ?? i);
    keepResultMarks(old, rows, start, end, destinations);

    /* Reuse paragraph identities and direct formatting. Only a change in the number
       of entries changes the block list. Keep the last paragraph mark with the end. */
    const out = rows.map((row, i) => {
      const p = old[i];
      /* A preliminary pagination resolves page numbers. Include new entries in
         the dirty range too, so their final numbers are painted on every page. */
      if (!p) return D.touch(row);
      D.touch(p);
      p.runs = row.runs;
      if (row.pPr.style && p.pPr.style !== row.pPr.style && !(i === 0 && sep?.o)) {
        p.pPr = { ...p.pPr, ...row.pPr };
      }
      return p;
    });
    out[0].runs = prefix.concat(out[0].runs);
    const tail = out.at(-1), resultEnd = D.plen(tail);
    tail.runs = tail.runs.concat(suffix);
    if (old.length !== out.length) {
      for (const key of ['sect', 'mark']) if (last[key]) {
        tail[key] = last[key];
        if (out.length > old.length) delete last[key];
      }
      if (last.pPr.sdte) {
        tail.pPr.sdte = last.pPr.sdte;
        if (out.length > old.length) delete last.pPr.sdte;
      }
      D.touchList(a.cont).blocks.splice(a.i, old.length, ...out);
    }
    const sel = opts.selection;
    opts.onChange?.();
    if (sel) for (const key of ['a', 'f']) {
      const pos = sel[key], i = old.indexOf(pos.p);
      if (i < 0 || (pos.p === first && pos.o < sep?.o)) continue;
      if (pos.p === end.p && pos.o > end.o) {
        sel[key] = D.pos(tail, resultEnd + pos.o - end.o);
      } else {
        const p = out[Math.min(destinations[i], out.length - 1)];
        sel[key] = D.pos(p, Math.min(D.plen(p), pos.o));
      }
    }
    return true;
  };
  /** remove field markers whose partners are missing (after deletions) */
  O.repairFields = function (story) {
    const parts = new Map();
    for (const p of story.paras || []) for (const it of p.runs) if (it.fid && (it.t === 'fb' || it.t === 'fs' || it.t === 'fe')) { const s = parts.get(it.fid) || {}; s[it.t] = true; parts.set(it.fid, s); }
    const bad = new Set();
    for (const [fid, s] of parts) if (!s.fb || !s.fe) bad.add(fid);
    if (!bad.size) return;
    for (const p of story.paras || []) if (p.runs.some((it) => bad.has(it.fid))) { D.touch(p); p.runs = p.runs.filter((it) => !bad.has(it.fid)); }
  };

  /* ---------- case ---------- */
  O.changeCase = function (a, b, mode) {
    const d = doc();
    [a, b] = D.order(d, a, b);
    const all = O.textRange(a, b, '\n');
    let atSentence = true;
    void all;
    for (const p of D.parasBetween(d, a.p, b.p)) {
      const s = p === a.p ? a.o : 0, e = p === b.p ? b.o : D.plen(p);
      if (s >= e) continue;
      D.touch(p);
      const i0 = D.splitAt(p, s), i1 = D.splitAt(p, e);
      let prevCh = s > 0 ? D.ptext(p, s - 1, s) : ' ';
      for (let i = i0; i < i1; i++) {
        const it = p.runs[i];
        if (it.t !== 'text') { prevCh = ' '; continue; }
        let out = '';
        for (const ch of it.text) {
          let c = ch;
          if (mode === 'lower') c = ch.toLowerCase();
          else if (mode === 'upper') c = ch.toUpperCase();
          else if (mode === 'toggle') c = ch === ch.toUpperCase() ? ch.toLowerCase() : ch.toUpperCase();
          else if (mode === 'title') c = /[\s\-("“'‘\/]/.test(prevCh) || prevCh === '' ? ch.toUpperCase() : ch.toLowerCase();
          else if (mode === 'sentence') { c = atSentence && /\p{L}/u.test(ch) ? ch.toUpperCase() : ch.toLowerCase(); if (/\p{L}/u.test(ch)) atSentence = false; if (/[.!?]/.test(ch)) atSentence = true; }
          out += c;
          prevCh = ch;
        }
        it.text = out;
      }
      if (mode === 'sentence') atSentence = true;
    }
  };

  /* ---------- styles ---------- */
  O.applyStyle = function (a, b, styleId) {
    const d = doc();
    const st = d.styles[styleId];
    if (!st) return;
    [a, b] = D.order(d, a, b);
    if (st.type === 'character') {
      if (D.eqPos(a, b)) {
        /* whole word under caret */
        const w = O.wordAt(a);
        if (w) { a = w[0]; b = w[1]; } else return;
      }
      O.formatRange(a, b, (r) => { if (styleId === 'DefaultParagraphFont') delete r.style; else r.style = styleId; return r; });
      return;
    }
    if (st.type === 'paragraph') {
      const paras = D.parasBetween(d, a.p, b.p);
      O.setParaProps(paras, (pPr) => {
        const keep = {};
        /* applying a paragraph style clears direct numbering if the style defines its own */
        for (const k of ['sect', 'frame']) if (pPr[k]) keep[k] = pPr[k];
        const np = Object.assign({}, keep);
        if (styleId !== 'Normal') np.style = styleId;
        /* direct list membership survives unless the new style defines numbering or is a heading */
        if (pPr.num && !(D.styleProps(d, styleId).pPr.num)) np.num = pPr.num;
        return np;
      });
      /* Word removes direct character formatting that covers the whole paragraph when applying a style */
      for (const p of paras) {
        D.touch(p);
        const items = p.runs.filter((it) => D.ilen(it));
        if (items.length) {
          for (const k of ['b', 'i', 'font', 'sz', 'color', 'u', 'caps', 'smallCaps']) {
            const v0 = items[0].rPr ? JSON.stringify(items[0].rPr[k]) : undefined;
            if (v0 !== undefined && items.every((it) => it.rPr && JSON.stringify(it.rPr[k]) === v0)) for (const it of items) delete it.rPr[k];
          }
          D.normalize(p);
        }
      }
    }
  };
  /** word boundaries around pos: [start,end] positions or null */
  O.wordAt = function (pos) {
    const t = D.ptext(pos.p);
    const isW = (c) => /[\p{L}\p{N}_'’]/u.test(c);
    let s = pos.o, e = pos.o;
    while (s > 0 && isW(t[s - 1])) s--;
    while (e < t.length && isW(t[e])) e++;
    if (s === e) return null;
    return [D.pos(pos.p, s), D.pos(pos.p, e)];
  };
  /** word selection extent as Word does on double-click (includes trailing spaces) */
  O.wordExtent = function (pos) {
    const t = D.ptext(pos.p);
    if (!t.length) return [pos, pos];
    const cls = (c) => (c == null ? -1 : /[\p{L}\p{N}_'’]/u.test(c) ? 1 : /\s/.test(c) ? 0 : 2);
    let o = Math.min(pos.o, t.length - 1);
    if (o > 0 && cls(t[o]) === 0 && cls(t[o - 1]) === 1) o--;
    const k = cls(t[o]);
    let s = o, e = o + 1;
    while (s > 0 && cls(t[s - 1]) === k && k !== 2) s--;
    while (e < t.length && cls(t[e]) === k && k !== 2) e++;
    while (e < t.length && t[e] === ' ') e++;
    return [D.pos(pos.p, s), D.pos(pos.p, e)];
  };
  O.sentenceExtent = function (pos) {
    const t = D.ptext(pos.p);
    let s = pos.o, e = pos.o;
    while (s > 0 && !/[.!?]\s/.test(t.slice(s - 2, s))) s--;
    while (e < t.length && !/[.!?]/.test(t[e])) e++;
    if (e < t.length) e++;
    while (e < t.length && /\s/.test(t[e])) e++;
    return [D.pos(pos.p, s), D.pos(pos.p, e)];
  };
})();
