import { after, before, test } from 'node:test';
import assert from 'node:assert/strict';
import { ensureServer, openPage } from '../../tools/ooxml/cdp.mjs';
let page, stop;
before(async () => { stop = await ensureServer(); page = await openPage('lectern', { persistence: false, automated: true }); });
after(async () => { try { await page?.close(); } finally { stop?.(); } });
const run = async fn => {
  const result = await page.evaluate('(' + fn.toString() + ')()');
  assert.deepEqual(page.errors, []);
  return result;
};

test('Review: duplicate and paste keep inherited list formatting without duplicate placeholders', async () => {
  const result = await run(async () => {
    const M = L.model, T = L.txt, p = M.newPresentation(), s = M.newSlide(p, 'text'), next = M.newSlide(p, 'blank');
    p.slides = [s, next];
    const box = s.shapes[1];
    box.tx.ps = [T.para('Root'), T.para('Detail', {}, { b: true }, 1)];
    box.tx.lst = { 1: { rPr: { sz: 23 } } };
    L.app.loadPres(p, 'Copies'); L.ed.select([box.id]);
    const copy = L.app.copyShapes(false);
    L.app.duplicateSel(); L.ed.goto(1); L.app.pasteItem(copy);
    const saved = await L.pptx.read(new Uint8Array(await (await L.pptx.write(p)).arrayBuffer()));
    return [p,saved].flatMap(p => p.slides.map(slide => {
      const sh = slide.shapes.at(-1);
      return [!!sh.ph, ...sh.tx.ps.map(para => {
        const style = L.style.para(sh, para, M.design(p, slide)), r = L.style.run(style, para.rs[0]);
        return [para.lvl, style.bu.t, style.marL, r.sz, !!r.b];
      })];
    }));
  });
  assert.deepEqual(result, Array(4).fill([false, [0,'char',27,32,false], [1,'char',58.5,23,true]]));
});

test('Review: a pasted placeholder fills a matching empty slot once and a second paste leaves it intact', async () => {
  const result = await run(async () => {
    const M = L.model, T = L.txt, p = M.newPresentation();
    p.slides = [M.newSlide(p, 'text'), M.newSlide(p, 'text')];
    const [src,dst] = p.slides, id = dst.shapes[1].id;
    T.setPlain(src.shapes[1].tx, 'Summary');
    L.app.loadPres(p, 'Placeholders'); L.ed.select([src.shapes[1].id]);
    const item = L.app.copyShapes(false);
    L.ed.goto(1); L.app.pasteItem(item);
    const first = [dst.shapes.length, L.ed.primary().id === id, T.plain(dst.shapes[1].tx)];
    L.app.pasteItem(item);
    const saved = await L.pptx.read(new Uint8Array(await (await L.pptx.write(p)).arrayBuffer()));
    const copies = saved.slides[1].shapes.slice(1).map(sh => [!!sh.ph, T.plain(sh.tx)]);
    L.app.undo(); L.app.undo();
    return [first, copies, T.isEmpty(L.ed.shape(id).tx)];
  });
  assert.deepEqual(result, [[2,true,'Summary'], [[true,'Summary'],[false,'Summary']],true]);
});

test('Review: a two-column layout round trip keeps both populated slots across save and reopen', async () => {
  const result = await run(async () => {
    const M = L.model, T = L.txt, p = M.newPresentation(), s = M.newSlide(p, 'twoText');
    p.slides = [s];
    s.shapes[1].tx.ps = [T.para('Left')];
    s.shapes[2].tx.ps = [T.para('Right'), T.para('Detail', {}, { i: true }, 1)];
    const info = p => {
      const s = p.slides[0];
      return s.shapes.slice(1).map(sh => [T.plain(sh.tx), ...sh.tx.ps.map(para => {
        const st = L.style.para(sh, para, M.design(p, s)); return [st.rPr.sz, st.bu.t];
      })]);
    };
    const ids = s.shapes.map(sh => sh.id);
    M.applyLayout(p, s, 'text');
    const one = info(p), saved = await L.pptx.read(new Uint8Array(await (await L.pptx.write(p)).arrayBuffer()));
    M.applyLayout(p, s, 'twoText'); M.applyLayout(saved, saved.slides[0], 'twoText');
    return [one, info(p), info(saved), s.shapes.every((sh,i) => sh.id === ids[i])];
  });
  const expected = [['Left',[32,'char']], ['Right\nDetail',[32,'char'],[28,'char']]];
  assert.deepEqual(result, [expected,expected,expected,true]);
});

test('Review: an empty left column cannot take the right column slot on reapply', async () => {
  const result = await run(async () => {
    const M = L.model, p = M.newPresentation(), s = M.newSlide(p, 'twoText');
    p.slides = [s];
    L.txt.setPlain(s.shapes[2].tx, 'Right');
    M.applyLayout(p, s, 'text');
    const saved = await L.pptx.read(new Uint8Array(await (await L.pptx.write(p)).arrayBuffer()));
    M.applyLayout(saved, saved.slides[0], 'twoText');
    return saved.slides[0].shapes.slice(1).map(sh => [sh.ph?.idx, L.txt.plain(sh.tx)]);
  });
  assert.deepEqual(result, [[1,''], [2,'Right']]);
});

test('List levels follow local sizes on an imported slide and keep explicit emphasis through save and reopen', async () => {
  const result = await run(async () => {
    const M = L.model, T = L.txt, pres = M.newPresentation(), slide = M.newSlide(pres, 'text');
    pres.slides = [slide];
    // The slide uses 28/24 throughout even though the master specifies 32/28.
    slide.shapes[1].tx.ps = [T.para('Root', {}, { sz: 28 }), T.para('Parent', {}, { sz: 28 }),
      T.para('One', {}, { sz: 24 }, 1), T.para('Two', {}, { sz: 24 }, 1), T.para('Three', {}, { sz: 28 })];
    slide.shapes[1].tx.ps[4].rs.push({ t: '!', b: true, sz: 36 });
    const reopen = async p => L.pptx.read(new Uint8Array(await (await L.pptx.write(p)).arrayBuffer()));
    const p = await reopen(pres), sh = p.slides[0].shapes[1];
    L.app.loadPres(p, 'List');
    L.te.begin(sh.id, { sel: { p0: 1, o0: 6, p1: 1, o1: 6 } });
    L.te.newParagraph(); L.app.indent(1);
    const sizes = [L.fmt.state().sz];
    L.te.insertText('Next');
    for (const d of [-1, 1]) { L.app.indent(d); sizes.push(L.fmt.state().sz); }
    L.te.setSel({ p0: 5, o0: 0, p1: 5, o1: 0 }); L.app.indent(1);
    L.te.end();
    const saved = await reopen(p);
    return [sizes, saved.slides[0].shapes[1].tx.ps.map(p => [p.lvl, ...p.rs.map(r => [r.t, r.sz, !!r.b])])];
  });
  assert.deepEqual(result, [[24, 28, 24], [[0, ['Root', 28, false]], [0, ['Parent', 28, false]], [1, ['Next', 24, false]],
    [1, ['One', 24, false]], [1, ['Two', 24, false]], [1, ['Three', 24, false], ['!', 36, true]]]]);
});

test('List levels never erase manual sizes that coincide with another level or occur twice', async () => {
  const result = await run(() => {
    const M = L.model, T = L.txt, p = M.newPresentation(), slide = M.newSlide(p, 'text'), sh = slide.shapes[1];
    p.slides = [slide]; L.app.loadPres(p, 'List');
    sh.tx.ps = [T.para('Same size as level two', {}, { sz: 28 }), T.para('Normal')];
    L.ed.select([sh.id]); L.app.indent(1); L.app.indent(-1);
    const sizes = [sh.tx.ps[0].rs[0].sz];
    sh.tx.ps = [T.para('One'), T.para('Two')]; L.app.setFontSize(36); L.app.indent(1);
    return sizes.concat(sh.tx.ps.map(p => p.rs[0].sz));
  });
  assert.deepEqual(result, [28, 36, 36]);
});

test('List editing fits wrapped paragraphs before saving and never resizes them on a visit', async () => {
  const result = await run(async () => {
    const M = L.model, p = M.newPresentation(), slide = M.newSlide(p, 'twoText'), sh = slide.shapes[2];
    p.slides = [slide]; L.app.loadPres(p, 'Owners');
    await document.fonts.ready;
    const measure = () => {
      const inner = L.te.state.root;
      return [sh.tx.fontScale || 1, inner.offsetHeight, inner.parentElement.offsetHeight,
        parseFloat(inner.firstElementChild.style.fontSize), L.fmt.state().sz];
    };
    L.te.begin(sh.id);
    L.hist.push('Paste');
    L.te.insertText(['Confirm coverage for both regions by Thursday', 'Schedule training with regional supervisors',
      'Publish the revised support playbook', 'Validate customer migration and account access',
      'Agree who is on call over the weekend', 'Review outstanding escalations with Finance',
      'Share the revised rollout timeline on Friday'].join('\n'));
    const first = measure(), caret = L.te.getSel();
    const saved = await L.pptx.read(new Uint8Array(await (await L.pptx.write(p)).arrayBuffer()));
    L.te.end();
    const visits = [];
    for (let i = 0; i < 4; i++) { L.te.begin(sh.id); visits.push(measure()); L.te.end(); }
    L.te.begin(sh.id, { selectAll: true }); L.te.insertText('Two owners');
    const short = measure(); L.te.end();
    return { first, caret, saved: saved.slides[0].shapes[2].tx.fontScale, visits, short };
  });
  const [scale, height, available, displayed, toolbar] = result.first;
  assert.ok(scale < 1 && height <= available + 1);
  assert.equal(displayed, toolbar);
  assert.equal(result.caret.p0, 6);
  assert.equal(result.saved, scale);
  for (const visit of result.visits) assert.deepEqual(visit, result.first);
  assert.equal(result.short[0], 1);
});

test('Undo after saving a presentation marks changes unsaved and Redo returns to the saved state', async () => {
  const result = await run(async () => {
    const p = L.model.newPresentation();
    L.app.loadPres(p, 'History', { saved: true });
    const save = L.saveFile, H = L.hist;
    try {
      L.saveFile = async () => 'saved';
      H.push('Typing', 'type'); p.slides[0].notes = 'Saved';
      await L.app.exportAs('pptx', 'History');
      const states = [], record = () => states.push([p.slides[0].notes || '', H.dirty]);
      record(); L.app.undo(); record(); L.app.redo(); record();
      H.push('Typing', 'type'); p.slides[0].notes = 'More'; record(); L.app.undo(); record();
      L.saveFile = async () => { H.push('Typing', 'type'); p.slides[0].notes = 'During save'; return 'saved'; };
      await L.app.exportAs('pptx', 'History'); record(); L.app.undo(); record();
      return states;
    } finally { L.saveFile = save; }
  });
  assert.deepEqual(result, [['Saved', false], ['', true], ['Saved', false], ['More', true], ['Saved', false],
    ['During save', true], ['Saved', false]]);
});

test('F5, Rehearse Timings and a slide-show file start at the first visible slide; Shift+F5 can show a hidden slide', async () => {
  const result = await run(async () => {
    const p = L.model.newPresentation(); p.slides[0].hidden = true;
    p.slides.push(L.model.newSlide(p, 'blank'));
    L.app.loadPres(p, 'Show', { saved: true }); L.ed.goto(0);
    const calls = [], start = L.show.start;
    L.show.start = opts => { calls.push(opts?.from == null ? 'visible' : opts.from); };
    try {
      for (const cmd of ['showFromStart', 'rehearse', 'showFromCurrent']) L.ui.exec(cmd);
      const blob = await L.pptx.write(p); await __corpusHooks.open(new File([blob], 'Show.ppsx'));
    } finally { L.show.start = start; }
    return calls;
  });
  assert.deepEqual(result, ['visible', 'visible', 0, 'visible']);
});
test('Find and Replace All match across runs, preserve the first run link, and respect field and word boundaries', async () => {
  const result = await run(() => {
    const p = L.model.newPresentation(), slide = p.slides[0], sh = L.model.newTextBox(p, slide, 1, 1, 200, 100);
    slide.shapes = [sh];
    sh.tx.ps = [
      { rs: [{ t: 'Project ', b: true, link: { url: 'https://example.org/demo' } }, { t: 'Cedar' }, { t: ' by Project ' }, { t: 'Cedar' }] },
      { rs: [{ t: 'Project ' }, { t: 'Cedar', fld: 'customField' }] },
      { rs: [{ t: 'New' }, { t: 'Project ' }, { t: 'Cedar' }] },
    ].map(p => ({ lvl: 0, pp: {}, ...p }));
    L.app.loadPres(p, 'Project'); L.dlg.find(true);
    const dlg = document.querySelector('.dlg'), click = label => [...dlg.querySelectorAll('button')].find(b => b.textContent === label).click();
    dlg.querySelector('#fd-what').value = 'Project Cedar'; dlg.querySelector('#fd-with').value = 'Maple';
    dlg.querySelectorAll('input[type=checkbox]')[1].checked = true;
    click('Find Next'); const found = L.te.selectedText(); click('Replace All');
    [...document.querySelectorAll('.dlg button')].findLast(b => b.textContent === 'OK')?.click(); click('Close');
    const runs = sh.tx.ps[0].rs;
    return [found, sh.tx.ps.map(L.txt.paraText), runs[0].t, runs[0].b, runs[0].link?.url];
  });
  assert.deepEqual(result, ['Project Cedar', ['Maple by Maple', 'Project Cedar', 'NewProject Cedar'], 'Maple', true, 'https://example.org/demo']);
});
test('Delete and insert rows and columns project merged owners, text, formatting and continuations onto the surviving grid', async () => {
  const result = await run(() => {
    const results = [];
    for (const [op, r, c] of [['deleteCols', 2, 0], ['deleteCols', 2, 1], ['deleteRows', 0, 2], ['deleteRows', 1, 2], ['colLeft', 2, 1], ['rowAbove', 1, 2]]) {
      const p = L.model.newPresentation(), sl = p.slides[0], sh = L.model.newTable(p, sl, 3, 3, 20, 20, 540);
      sl.shapes = [sh];
      const vertical = /row/i.test(op), cell = sh.tbl.rows[0].cells[0];
      cell.tx.ps = [L.txt.para('Heading', {}, { b: true })]; cell.tx.vert = 'vert270';
      if (vertical) { cell.rs = 3; sh.tbl.rows[1].cells[0].vm = sh.tbl.rows[2].cells[0].vm = true; }
      else { cell.gs = 3; sh.tbl.rows[0].cells[1].hm = sh.tbl.rows[0].cells[2].hm = true; }
      L.app.loadPres(p, 'Table'); L.ed.select([sh.id]); L.ed.cellSel = { r0: r, c0: c, r1: r, c1: c }; L.app.tableCmd(op);
      const cells = vertical ? sh.tbl.rows.map(row => row.cells[0]) : sh.tbl.rows[0].cells;
      results.push([L.txt.plain(cells[0].tx), cells[0].tx.vert, vertical ? cells[0].rs : cells[0].gs, cells.slice(1).every(c => vertical ? c.vm : c.hm)]);
    }
    return results;
  });
  assert.deepEqual(result, [2, 2, 2, 2, 4, 4].map(n => ['Heading', 'vert270', n, true]));
});
test('Order preserves selected stacking order and moves each adjacent group by one unselected shape', async () => {
  const result = await run(() => {
    const out = [];
    for (const op of ['front', 'back', 'forward', 'backward']) {
      const p = L.model.newPresentation(), s = p.slides[0];
      s.shapes = Array.from('ABCDEF', name => ({ ...L.model.newShape(p, s, 'rect', 2, 2, 50, 50), name }));
      L.app.loadPres(p, 'Order'); L.ed.select([s.shapes[4], s.shapes[1], s.shapes[2]].map(sh => sh.id)); L.app.order(op);
      out.push(s.shapes.map(sh => sh.name).join(''));
    }
    return out;
  });
  assert.deepEqual(result, ['ADFBCE', 'BCEADF', 'ADBCFE', 'BCAEDF']);
});
test('Speaker note edits, undo and draft save retain links and rIds, paragraph levels, soft breaks, fields and page furniture', async () => {
  const result = await run(async () => {
    const p = L.model.newPresentation(); p.slides[0].notes = 'seed';
    const zip = await L.zip.read(new Uint8Array(await (await L.pptx.write(p)).arrayBuffer()));
    const entries = [], note = 'ppt/notesSlides/notesSlide1.xml', rel = L.opc.relsPath(note);
    for (const item of new Set(zip.values())) {
      let data = await item.bytes();
      if (item.name === note) data = (await item.text()).replace(/<a:p><a:r><a:rPr[^>]*\/><a:t>seed<\/a:t><\/a:r><\/a:p>/,
        '<a:p><a:pPr lvl="2"/><a:r><a:rPr b="1"><a:hlinkClick r:id="rId77"/></a:rPr><a:t>Demo</a:t></a:r><a:br/><a:fld id="{401DEDA2-F6D2-4848-9008-C1D63A4EF129}" type="datetime1"><a:t>Friday</a:t></a:fld></a:p>').replace('Slide Image Placeholder 1', 'Original page artwork');
      if (item.name === rel) data = (await item.text()).replace('</Relationships>', '<Relationship Id="rId77" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.org/demo" TargetMode="External"/></Relationships>');
      entries.push({ name: item.name, data });
    }
    const before = await L.pptx.read(new Uint8Array(await (await L.zip.write(entries)).arrayBuffer()));
    L.app.loadPres(before, 'Demo', { saved: true }); L.hist.clear();
    const box = document.querySelector('.notes-in'), original = before.slides[0].notes;
    box.focus();
    if (box.setSelectionRange) box.setSelectionRange(box.value.length, box.value.length);
    else { const r = document.createRange(); r.selectNodeContents(box); r.collapse(false); getSelection().removeAllRanges(); getSelection().addRange(r); }
    document.execCommand('insertText', false, ' reminder');
    L.hist.doUndo(); const undo = L.pres.slides[0].notes; L.hist.doRedo();
    const bytes = new Uint8Array(await (await __corpusHooks.snapshot(L.pres)).arrayBuffer()), pkg = await L.opc.open(bytes);
    const node = pkg.xml(note), by = name => [...node.getElementsByTagNameNS('*', name)];
    const again = await L.pptx.read(bytes);
    return [original, undo, again.slides[0].notes, by('hlinkClick')[0]?.getAttribute('r:id'), pkg.rels(note).find(r => r.id === 'rId77')?.target,
      by('pPr').some(x => x.getAttribute('lvl') === '2'), by('br').length, by('fld').some(x => x.getAttribute('id') === '{401DEDA2-F6D2-4848-9008-C1D63A4EF129}'),
      by('cNvPr').some(x => x.getAttribute('name') === 'Original page artwork')];
  });
  assert.deepEqual(result, ['Demo\u2028Friday', 'Demo\u2028Friday', 'Demo\u2028Friday reminder', 'rId77', 'https://example.org/demo', true, 1, true, true]);
});

test('speaker notes draw soft breaks as separate lines and retain their DrawingML kind through each editor', async () => {
  const result = await run(async () => {
    const pres = L.model.newPresentation(), slide = pres.slides[0], original = 'First\u2028Second\nThird';
    slide.notes = original; L.app.loadPres(pres, 'Notes');
    const render = el => {
      const copy = el.cloneNode(true); copy.className = ''; copy.style.cssText = 'display:block;position:absolute;height:1px;width:300px;min-height:0;padding:0;border:0;font:12px/20px Arial;white-space:pre-wrap;';
      if ('value' in el) copy.value = el.value;
      document.body.append(copy); const lines = Math.round(copy.scrollHeight / 20); copy.remove(); return lines;
    };
    const pane = document.querySelector('.notes-in'), lines = [render(pane)];
    L.panes.notesView.render(); lines.push(render(document.querySelector('.np-notes')));
    L.app.speakerNotesDlg(); const ta = document.querySelector('#sn-text'); lines.push(render(ta));
    ta.focus(); ta.setSelectionRange(0, 0); document.execCommand('insertText', false, 'New ');
    [...ta.closest('.dlg').querySelectorAll('button')].find(b => b.textContent === 'Close').click();
    const afterDialog = slide.notes;
    if (!pane.setSelectionRange) return [lines, afterDialog];
    pane.focus(); pane.setSelectionRange(pane.value.length, pane.value.length);
    pane.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', shiftKey: true, bubbles: true }));
    document.execCommand('insertText', false, '\n');
    document.execCommand('insertText', false, 'Fourth');
    L.app.printOpts.what = 'notes'; L.panes.preview.render();
    const preview = document.querySelector('.pv-text'); lines.push(render(preview));
    const html = await (await L.app.buildWebPage()).text();
    return [lines, afterDialog, slide.notes, html.includes(JSON.stringify([slide.notes.replace(/\u2028/g, '\n')]))];
  });
  assert.deepEqual(result, [[3,3,3,4], 'New First\u2028Second\nThird', 'New First\u2028Second\nThird\u2028Fourth', true]);
});

test('applying a design to an opened deck keeps separate master and layout parts', async () => {
  const result = await run(async () => {
    const M = L.model, bytes = async p => new Uint8Array(await (await L.pptx.write(p)).arrayBuffer());
    const data = await bytes(M.newPresentation()), original = await L.opc.open(data);
    const p = await L.pptx.read(data);
    M.applyDesign(p, 'ocean');
    const saved = await L.opc.open(await bytes(p));
    const related = (pkg, part, kind) => pkg.rels(part).filter(r => r.type.endsWith('/' + kind)).map(r => r.part);
    const masters = related(saved, saved.main, 'slideMaster'), preserved = related(original, original.main, 'slideMaster')[0];
    const owners = masters.every(m => related(saved, m, 'slideLayout').every(l => {
      const parents = related(saved, l, 'slideMaster');
      return parents.length === 1 && parents[0] === m;
    }));
    const slide = related(saved, saved.main, 'slide')[0], layout = related(saved, slide, 'slideLayout')[0];
    const unchanged = [preserved, ...related(original, preserved, 'slideLayout')].every(part => original.text(part) === saved.text(part));
    return { masters: masters.length, owners, unchanged, applied: related(saved, layout, 'slideMaster')[0] !== preserved };
  });
  assert.deepEqual(result, { masters: 2, owners: true, unchanged: true, applied: true });
});

test('applying a design places text inherited from a custom placeholder missing in the new layout', async () => {
  const { text, frame, expected } = await run(async () => {
    const M = L.model, p = M.newPresentation(), s = p.slides[0];
    s.layout = 'blank';
    const sh = M.newTextBox(p, s, 52, 68, 245, 43);
    sh.ph = { type: 'body', idx: 13 };
    L.txt.setPlain(sh.tx, 'Delivery schedule');
    s.shapes = [sh];
    const p0 = await L.opc.open(await (await L.pptx.write(p)).arrayBuffer());
    const slide = p0.rels(p0.main).find(r => r.type.endsWith('/slide')).part;
    const layout = p0.rels(slide).find(r => r.type.endsWith('/slideLayout')).part;
    const doc = p0.xml(slide), lay = p0.xml(layout);
    const first = (root, name) => root.getElementsByTagNameNS('*', name)[0];
    const sp = first(doc, 'sp'), layoutShape = sp.cloneNode(true);
    first(layoutShape, 'cNvPr').setAttribute('id', '99');
    first(lay, 'spTree').appendChild(layoutShape);
    const xywh = xfrm => xfrm && ['x', 'y', 'cx', 'cy'].map((key, i) => xfrm.children[i < 2 ? 0 : 1].getAttribute(key));
    const inherited = first(first(sp, 'spPr'), 'xfrm'), expected = xywh(inherited);
    inherited.remove(); // the imported slide inherits its box only from layout placeholder 13
    const entries = p0.names.map(name => ({ name, data: name === slide ? L.opc.serialize(doc) : name === layout ? L.opc.serialize(lay) : p0.bytes(name) }));
    const deck = await L.pptx.read(new Uint8Array(await (await L.zip.write(entries)).arrayBuffer()));
    M.applyDesign(deck, 'ocean');
    const saved = await L.opc.open(await (await L.pptx.write(deck)).arrayBuffer());
    const result = first(saved.xml(slide), 'sp');
    return { text: first(result, 't').textContent, frame: xywh(first(first(result, 'spPr'), 'xfrm')) || null, expected };
  });
  assert.equal(text, 'Delivery schedule');
  assert.deepEqual(frame, expected, 'PowerPoint needs an explicit box for this placeholder after its layout changes');
});

test('F5 shows all slides in order when the entire show is hidden, including previous and loop', async () => {
  const result = await run(async () => {
    const M = L.model, p = M.newPresentation();
    p.slides.push(M.newSlide(p, 'blank'), M.newSlide(p, 'blank'));
    p.show.loop = true;
    p.slides.forEach(s => { s.hidden = true; });
    L.app.loadPres(p, 'Hidden slides', { saved: true });
    const render = L.render.slide, seen = [];
    L.render.slide = function (pres, slide, opt) {
      if (opt?.mode === 'show') seen.push(opt.index);
      return render.call(this, pres, slide, opt);
    };
    try {
      L.ui.exec('showFromStart');
      L.show.next(); L.show.prev(); L.show.next(); L.show.next(); L.show.next();
      await L.show.end();
      const all = seen.splice(0);
      p.slides[1].hidden = false;
      L.ui.exec('showFromStart'); L.show.next();
      await L.show.end();
      const mixed = seen.splice(0);
      p.slides[0].hidden = false; p.slides[1].hidden = true;
      p.show.from = 2; p.show.to = 3;
      L.ui.exec('showFromStart'); L.show.next();
      return { all, mixed, range: seen.slice() };
    } finally { await L.show.end(); L.render.slide = render; }
  });
  assert.deepEqual(result.all, [0, 1, 0, 1, 2, 0]);
  assert.deepEqual(result.mixed, [1, 1], 'the regular show still skips hidden slides on each pass');
  assert.deepEqual(result.range, [1, 2], 'both hidden slides play when the visible slide is outside the selected range');
});

test('Replace All records nothing for an absent term, reaches IntelliArt text and says when chart data holds the term', async () => {
  const result = await run(async () => {
    const M = L.model, p = M.newPresentation(), slide = p.slides[0];
    L.app.loadPres(p, 'Replace', { saved: true });
    L.diagram.insert('process');
    // Undo replaces the model's objects: look the diagram and the chart up each time.
    const diagram = () => p.slides[0].shapes.find(s => s.sa), series = () => p.slides[0].shapes.find(s => s.chart).chart.series[2].name;
    diagram().sa.items[0].text = 'North region'; L.diagram.relayout(diagram());
    slide.shapes.push({ id: 'chart', type: 'chart', name: 'Chart', x: 0, y: 0, w: 200, h: 120, rot: 0, chart: L.chart.sample() });
    L.ed.render(); L.hist.clear();
    L.ed.commit('Move', () => { diagram().x += 10; }); L.app.undo();
    const replace = (what, to) => {
      L.dlg.find(true);
      const dlg = document.querySelector('.dlg'), click = label => [...dlg.querySelectorAll('button')].find(b => b.textContent === label).click();
      dlg.querySelector('#fd-what').value = what; dlg.querySelector('#fd-with').value = to;
      click('Replace All');
      const box = [...document.querySelectorAll('.dlg')].at(-1), said = box.querySelector('.msg-text').innerText;
      [...box.querySelectorAll('button')].find(b => b.textContent === 'OK').click(); click('Close');
      return said;
    };
    const state = () => [L.hist.dirty, L.hist.undo.length, L.hist.redo.length];
    const shown = () => { const g = diagram(); return L.txt.plain(g.kids.find(k => k.tx && k.sa.item === g.sa.items[0].id).tx); };
    const absent = [replace('Absent', 'x'), state()];
    const said = replace('North', 'South'), live = [diagram().sa.items[0].text, shown(), state()];
    L.diagram.relayout(diagram());
    const saved = await L.pptx.read(new Uint8Array(await (await L.pptx.write(p)).arrayBuffer()));
    return { absent, said, live, relaid: shown(), saved: saved.slides[0].shapes.find(s => s.sa).sa.items[0].text, series: series() };
  });
  assert.deepEqual(result.absent, ["The search item wasn't found.", [false, 0, 1]], 'the file stays clean and Redo stays');
  assert.match(result.said, /made 1 replacement\.\s+Chart data isn't searched: 1 chart contains this text\./);
  assert.deepEqual(result.live, ['South region', 'South region', [true, 1, 0]]);
  assert.equal(result.relaid, 'South region', 'laying the diagram out again keeps the replacement');
  assert.equal(result.saved, 'South region');
  assert.equal(result.series, 'North', 'the chart is left alone, as the message says');
});

test('Find and Replace reach the speaker notes: Find Next marks the place in the notes pane, Replace All keeps the formatting around, fields are left alone', async () => {
  const result = await run(async () => {
    const M = L.model, T = L.txt, p = M.newPresentation();
    p.slides = [M.newSlide(p, 'title'), M.newSlide(p, 'text')];
    T.setPlain(p.slides[0].shapes[0].tx, 'Review');
    p.slides[0].notes = 'The budget is first.\nA budget on two lines.';
    /* the second slide's notes came from a file: a bold word, a field that shows the search text */
    p.slides[1].notesTx = { ps: [{ lvl: 0, pp: {}, rs: [{ t: 'Say ' }, { t: 'budget', b: true }, { t: ' twice: budget.' }] }, { lvl: 0, pp: {}, rs: [{ t: 'budget', fld: 'slidenum' }, { t: ' is a field.' }] }] };
    p.slides[1].notes = T.notesText(p.slides[1].notesTx);
    L.app.loadPres(p, 'Notes', { saved: true }); L.hist.clear();
    const dialog = (replace) => { L.dlg.find(replace); return document.querySelector('.dlg'); };
    const click = (dlg, label) => [...dlg.querySelectorAll('button')].find(b => b.textContent === label).click();
    const shown = () => { const m = L.panes.notes.shown && [...CSS.highlights.get('lectern-notes-mark')][0]; return m ? [L.ed.idx, String(m), m.startOffset] : [L.ed.idx, L.te.active() ? 'in the slide' : null]; };
    let dlg = dialog(false);
    dlg.querySelector('#fd-what').value = 'budget';
    const walk = [];
    for (let i = 0; i < 6; i++) { click(dlg, 'Find Next'); walk.push(shown()); }
    click(dlg, 'Close');
    await new Promise(r => setTimeout(r, 30));   // the dialog's closing gives the keyboard to what was found
    const pane = document.querySelector('.notes-in');
    const closed = [document.activeElement === pane, pane.value.slice(pane.selectionStart, pane.selectionEnd), !!L.panes.notes.shown, L.hist.undo.length, L.hist.dirty];
    dlg = dialog(true);
    dlg.querySelector('#fd-what').value = 'budget'; dlg.querySelector('#fd-with').value = 'plan';
    click(dlg, 'Replace All');
    const box = [...document.querySelectorAll('.dlg')].at(-1), said = box.querySelector('.msg-text').innerText;
    click(box, 'OK'); click(dlg, 'Close');
    const after = p.slides.map(s => s.notes), runs = p.slides[1].notesTx.ps.map(q => q.rs.map(r => [r.t, !!r.b, r.fld || null]));
    const saved = await L.pptx.read(new Uint8Array(await (await L.pptx.write(p)).arrayBuffer()));
    const labels = L.hist.undo.map(x => x.label);
    L.app.undo();
    return { walk, closed, said, after, runs, saved: saved.slides.map(s => s.notes), labels, undone: L.pres.slides.map(s => s.notes) };
  });
  assert.deepEqual(result.walk, [[0, 'budget', 4], [0, 'budget', 23], [1, 'budget', 4], [1, 'budget', 18], [0, 'budget', 4], [0, 'budget', 23]],
    'each place in the notes in turn, slide by slide, the field left out, and round again');
  assert.deepEqual(result.closed, [true, 'budget', false, 0, false], 'closed, the found text is selected in the notes pane; finding changed nothing');
  assert.match(result.said, /made 4 replacements\./);
  assert.deepEqual(result.after, ['The plan is first.\nA plan on two lines.', 'Say plan twice: plan.\nbudget is a field.']);
  assert.deepEqual(result.runs, [[['Say ', false, null], ['plan', true, null], [' twice: plan.', false, null]], [['budget', false, 'slidenum'], [' is a field.', false, null]]], 'the bold word stays bold, the field a field');
  assert.deepEqual(result.saved, result.after, 'and the saved file has the new notes');
  assert.deepEqual(result.labels, ['Replace All']);
  assert.deepEqual(result.undone, ['The budget is first.\nA budget on two lines.', 'Say budget twice: budget.\nbudget is a field.'], 'one Undo brings every note back');
});

test('Spelling goes on from a slide\'s text to its speaker notes: the word is marked in the notes pane and changed in its own formatting', async () => {
  const result = await run(async () => {
    const M = L.model, T = L.txt, p = M.newPresentation();
    T.setPlain(p.slides[0].shapes[0].tx, 'The planz for spring');
    /* notes from a file: a bold word, and a field that shows a word no dictionary has */
    p.slides[0].notesTx = { ps: [{ lvl: 0, pp: {}, rs: [{ t: 'Thank the ' }, { t: 'teamz', b: true }, { t: ' first.' }] }, { lvl: 0, pp: {}, rs: [{ t: 'Then the budjet, see www.example.com/planz ' }, { t: 'pagez', fld: 'slidenum' }] }] };
    p.slides[0].notes = T.notesText(p.slides[0].notesTx);
    L.app.loadPres(p, 'Spell', { saved: true }); L.hist.clear();
    await L.dlg.spelling();
    const dlg = document.querySelector('.dlg');
    const click = (label) => [...dlg.querySelectorAll('button')].find(b => b.textContent === label).click();
    const at = () => { const m = L.panes.notes.shown && [...CSS.highlights.get('lectern-notes-mark')][0]; return [dlg.querySelector('.sg-bad')?.textContent, dlg.querySelector('.sg-context')?.textContent, m ? String(m) : L.te.active() ? 'in the slide' : null]; };
    const walk = [at()];
    click('Change'); walk.push(at());         // planz on the slide, on to the notes
    click('Change'); walk.push(at());         // teamz, in bold
    click('Ignore Once');                     // budjet stays; the address and the field are passed over
    const over = [...document.querySelectorAll('.dlg')].at(-1);
    const said = over.querySelector('.msg-text').innerText;
    [...over.querySelectorAll('button')].find(b => b.textContent === 'OK').click();
    const runs = p.slides[0].notesTx.ps[0].rs.map(r => [r.t, !!r.b]);
    const labels = L.hist.undo.map(x => x.label);
    return { walk, said, text: T.plain(L.pres.slides[0].shapes[0].tx), notes: L.pres.slides[0].notes, runs, labels, marked: !!L.panes.notes.shown };
  });
  assert.deepEqual(result.walk, [['planz', 'The planz for spring', 'in the slide'], ['teamz', 'Thank the teamz first.', 'teamz'], ['budjet', 'Then the budjet, see www.', 'budjet']],
    'the slide\'s word, then each word of its notes, marked in the notes pane and shown in its sentence');
  assert.match(result.said, /spelling check is complete/);
  assert.deepEqual([result.text, result.notes], ['The plans for spring', 'Thank the teams first.\nThen the budjet, see www.example.com/planz pagez']);
  assert.deepEqual(result.runs, [['Thank the ', false], ['teams', true], [' first.', false]], 'the bold word stays bold');
  assert.deepEqual([result.labels, result.marked], [['Spelling', 'Spelling'], false], 'a step for each change, and nothing left marked');
});

test('a chart and a table in a content placeholder are still in it after a save: a change of layout takes them along', async () => {
  const result = await run(async () => {
    const M = L.model, p = M.newPresentation();
    p.slides = [M.newSlide(p, 'content'), M.newSlide(p, 'content')];
    const put = (slide, make) => { const ph = slide.shapes.find(x => x.ph && x.ph.type === 'obj'), sh = make(ph); sh.ph = L.clone(ph.ph); slide.shapes.splice(slide.shapes.indexOf(ph), 1, sh); };
    put(p.slides[0], ph => ({ id: L.uid('s'), type: 'chart', name: 'Chart 2', x: ph.x, y: ph.y, w: ph.w, h: ph.h, rot: 0, chart: L.chart.sample() }));
    put(p.slides[1], ph => M.newTable(p, p.slides[1], 2, 3, ph.x, ph.y, ph.w));
    const again = await L.pptx.read(new Uint8Array(await (await L.pptx.write(p)).arrayBuffer()));
    L.app.loadPres(again, 'Placeholders', { saved: true }); L.hist.clear();
    const kinds = () => L.pres.slides.map(s => s.shapes.map(x => [x.type, x.ph ? x.ph.type + ':' + x.ph.idx : null, x.type === 'text' ? L.txt.isEmpty(x.tx) : null]));
    const read = kinds(), tableH = L.pres.slides[1].shapes.find(x => x.tbl).h;
    for (const s of L.pres.slides) M.applyLayout(L.pres, s, 'twoContent');
    const left = M.layoutFrames('twoContent', M.design(L.pres, L.pres.slides[0])).find(f => f.idx === 1);
    const box = x => [x.x, x.y, x.w, x.h].map(v => Math.round(v));
    const chart = L.pres.slides[0].shapes.find(x => x.chart), table = L.pres.slides[1].shapes.find(x => x.tbl);
    const pkg = await L.opc.open(new Uint8Array(await (await L.pptx.write(L.pres)).arrayBuffer()));
    const phs = n => [...pkg.xml(`ppt/slides/slide${n}.xml`).getElementsByTagNameNS('*', 'ph')].map(e => [e.parentNode.parentNode.localName, e.getAttribute('type'), e.getAttribute('idx')]);
    return { read, moved: kinds(), chart: box(chart), table: box(table), left: box(left), tableH: Math.round(tableH), saved: [phs(1), phs(2)] };
  });
  assert.deepEqual(result.read, [[['text', 'title:0', false], ['chart', 'obj:1', null]], [['text', 'title:0', false], ['table', 'obj:1', null]]].map(s => s.map(x => x[0] === 'text' ? ['text', x[1], true] : x)),
    'read again, each is in its placeholder');
  assert.deepEqual(result.moved.map(s => s.map(x => x.slice(0, 2))), [[['text', 'title:0'], ['chart', 'obj:1'], ['text', 'obj:2']], [['text', 'title:0'], ['table', 'obj:1'], ['text', 'obj:2']]],
    'two content: the chart and the table take the first place, one empty placeholder comes beside each');
  assert.deepEqual(result.chart, result.left, 'the chart fills the left placeholder');
  assert.deepEqual(result.table, [result.left[0], result.left[1], result.left[2], result.tableH], 'the table takes its place and width, and keeps its height');
  assert.deepEqual(result.saved, [[['nvSpPr', 'title', null], ['nvGraphicFramePr', null, '1'], ['nvSpPr', null, '2']], [['nvSpPr', 'title', null], ['nvGraphicFramePr', null, '1'], ['nvSpPr', null, '2']]],
    'and the file says so, as PowerPoint writes it');
});

test('Insert Chart arrives with OK as one step; Cancel leaves the slide, its placeholder and the history alone', async () => {
  const result = await run(async () => {
    const M = L.model, p = M.newPresentation();
    p.slides = [M.newSlide(p, 'text')];
    L.app.loadPres(p, 'Chart', { saved: true });
    const body = p.slides[0].shapes[1].id;
    const state = () => [p.slides[0].shapes.map(s => s.type + ':' + (s.ph ? s.ph.type : '')), L.hist.dirty, L.hist.undo.length, L.ed.sel.length];
    const press = label => [...document.querySelector('.dlg').querySelectorAll('button')].find(b => b.textContent === label || b.getAttribute('aria-label') === label).click();
    const start = state();
    L.app.insertChart(body); press('Cancel');
    const cancelled = state();
    L.app.insertChart(body); press('Close');
    const closed = state();
    L.app.insertChart(body);
    // A kind the 2003 look has no drawing for moves the new chart to the model of charts from files.
    const kind = document.querySelector('.dlg select'); kind.value = 'radar'; kind.dispatchEvent(new Event('change'));
    const preview = document.querySelector('.chart-preview'), bars = preview.querySelectorAll('rect').length, web = preview.querySelectorAll('polygon').length;
    press('OK');
    const chart = p.slides[0].shapes.find(s => s.type === 'chart');
    const inserted = [state(), chart.chart.kind, L.ed.sel[0] === chart.id, L.ed.elOf(chart.id).querySelectorAll('polygon').length > 0];
    const saved = await L.pptx.read(new Uint8Array(await (await L.pptx.write(p)).arrayBuffer()));
    L.app.undo();
    return { start, cancelled, closed, preview: [bars < 12, web > 0], inserted, saved: saved.slides[0].shapes.map(s => s.chart ? s.chart.kind : s.type), undone: state() };
  });
  const empty = [['text:title', 'text:body'], false, 0, 0];
  assert.deepEqual([result.start, result.cancelled, result.closed], [empty, empty, empty]);
  assert.deepEqual(result.preview, [true, true], 'the preview draws the radar chart');
  assert.deepEqual(result.inserted, [[['text:title', 'chart:body'], true, 1, 1], 'radar', true, true]);
  assert.deepEqual(result.saved, ['text', 'radar']);
  assert.deepEqual(result.undone.slice(0, 3), [['text:title', 'text:body'], false, 0], 'one Undo brings the placeholder back');
});

test('Doughnut charts preview and save every ring through PPTX', async () => {
  const result = await run(async () => {
    const p = L.model.newPresentation();
    L.app.loadPres(p, 'Rings');
    L.app.insertChart();
    const kind = document.querySelector('.dlg select');
    kind.value = 'doughnut'; kind.dispatchEvent(new Event('change'));
    const slices = document.querySelectorAll('.chart-preview svg path');
    // Each series starts at twelve o'clock. The first ring is closest to the centre.
    const tops = [0, 4, 8].map(i => slices[i]?.getPointAtLength(0).y);
    [...document.querySelectorAll('.dlg button')].find(b => b.textContent === 'OK').click();
    const reopen = async deck => L.pptx.read(new Uint8Array(await (await L.pptx.write(deck)).arrayBuffer()));
    const chart = deck => deck.slides[0].shapes.find(s => s.chart).chart;
    const data = deck => chart(deck).series.map(s => [s.name, s.vals]);
    const saved = await reopen(p);
    chart(saved).edited = true;
    return { slices: slices.length, tops, original: data(p), saved: data(saved), edited: data(await reopen(saved)) };
  });
  assert.equal(result.original.length, 3);
  assert.deepEqual(result.saved, result.original);
  assert.deepEqual(result.edited, result.original);
  assert.equal(result.slices, 12, 'four categories on each of three rings');
  assert.ok(result.tops[0] > result.tops[1] && result.tops[1] > result.tops[2], 'series run from inside to outside');
});
