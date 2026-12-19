// Lectern with real mouse and keyboard input (tests/lib/input.mjs). A test named after an audit item (P1…) checks
// what PowerPoint does there and stays `todo` until the item is fixed (todos/UI_MOUSE_LOGIC_IMPROVE.md, Audit,
// Lectern); taking the mark off is part of the fix. Each test has its own tab, so a failure leaves nothing behind.
// The deck is built through the model (setup); everything the user does is real input.
//
//   node --test --test-concurrency=1 tests/ui/lectern.test.mjs
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { open, pause } from '../lib/input.mjs';

/** a tab on Lectern for one test */
async function lectern(fn) {
  const u = await open('lectern');
  try { await fn(u); } finally { await u.close(); }
}

/** a deck of `slides` slides (notes S1, S2, … name them) whose first slide holds `shapes`, JS using
    box(id, x, y, text, bold), rect(id, x, y, w, h, text) and table(id, x, y) (3×3, cells "r0c0"…); slide 1 shown */
const setup = (u, shapes, slides = 1) => u.evaluate(`(async () => {
  const E = L.ed, M = L.model, T = L.txt;
  while (L.pres.slides.length < ${slides}) L.ui.exec('newSlide');
  L.pres.slides.forEach((s, i) => { s.notes = 'S' + (i + 1); });
  if (L.te.active()) L.te.end();
  E.goto(0);
  const slide = L.pres.slides[0];
  const box = (id, x, y, text, b) => { const s = M.newTextBox(L.pres, slide, x, y, 500, 40, true); s.id = id; s.tx.ps = [{ lvl: 0, pp: {}, rs: [{ t: text, b: !!b }] }]; return s; };
  const rect = (id, x, y, w, h, text) => { const s = M.newShape(L.pres, slide, 'rect', x, y, w, h); s.id = id; if (text) s.tx = T.body([T.para(text, { algn: 'ctr' })], { anchor: 'ctr' }); return s; };
  const table = (id, x, y) => { const t = M.newTable(L.pres, slide, 3, 3, x, y, 600); t.id = id; t.tbl.rows.forEach((r, ri) => r.cells.forEach((c, ci) => { c.tx.ps = [T.para('r' + ri + 'c' + ci)]; })); return t; };
  slide.shapes = [${shapes}];
  E.sel = []; E.render(); L.panes.left.render();
  await new Promise((r) => setTimeout(r, 400));
})()`);

/** screen point just inside character n of a shape's text */
const at = (u, id, n) => u.evaluate(`(() => { const w = document.createTreeWalker(L.ed.elOf('${id}'), NodeFilter.SHOW_TEXT); let k = ${n}, t;
  while ((t = w.nextNode())) { if (!t.data.replace(/\\u200b/g, '').length) continue; if (k <= t.length) { const r = document.createRange(); r.setStart(t, k); r.collapse(true); const b = r.getClientRects()[0] || r.getBoundingClientRect(); return { x: b.left + 1, y: b.top + b.height / 2 }; } k -= t.length; } return null; })()`);
/** a shape's box on screen: centre x, y and edges l, t, r, b */
const shapeBox = (u, id) => u.evaluate(`(() => { const r = L.ed.elOf('${id}').getBoundingClientRect(); return { x: r.left + r.width / 2, y: r.top + r.height / 2, l: r.left, t: r.top, r: r.right, b: r.bottom }; })()`);
/** screen point of a slide point (pt) */
const slidePt = (u, x, y) => u.evaluate(`(() => { const r = L.ed.host.getBoundingClientRect(); return { x: r.left + ${x} * L.ed.scale, y: r.top + ${y} * L.ed.scale }; })()`);
const thumb = (u, i) => u.el(`.th[data-i="${i}"] .th-frame`);
/** a little right of the centre of a table cell (inside its text's line, past the text) */
const cell = (u, id, r, c) => u.evaluate(`(() => { const td = L.ed.elOf('${id}').querySelector('td[data-r="${r}"][data-c="${c}"]'); const b = td.getBoundingClientRect(); return { x: b.left + b.width / 2 + 10, y: b.top + b.height / 2 }; })()`);
/** what is edited (a shape id or null) and what is selected */
const state = (u) => u.evaluate(`({ editing: L.te.state ? L.te.state.id : null, sel: L.ed.sel.slice() })`);
const order = (u) => u.evaluate(`L.pres.slides.map((s) => s.notes).join(',')`);
const text = (u, id) => u.evaluate(`L.ed.shape('${id}') ? L.txt.paraText(L.ed.shape('${id}').tx.ps[0]) : null`);
const geo = (u, id) => u.evaluate(`(s => s && [s.x, s.y, s.w, s.h].map((v) => Math.round(v)))(L.ed.shape('${id}'))`);
const count = (u) => u.evaluate(`L.ed.slide().shapes.length`);

/** List editing in a body placeholder, as on a Title and Text slide. */
async function editList(u, paras, offset = 0) {
  await setup(u, "box('list', 60, 90, '')");
  await u.evaluate(`(() => {
    const sh = L.ed.shape('list'), T = L.txt;
    sh.ph = { type: 'body', idx: 1 }; sh.tx.ps = [${paras}];
    L.ed.render(); L.te.begin(sh.id, { sel: { p0: 0, o0: ${offset}, p1: 0, o1: ${offset} } });
  })()`);
}
// An untracked browser span can override the paragraph font until the next repaint.
const visibleSizes = (u) => u.evaluate(`Array.from(L.ed.elOf('list').querySelectorAll('p.pa'), p => {
  const w = document.createTreeWalker(p, NodeFilter.SHOW_TEXT), sizes = new Set();
  for (let n; (n = w.nextNode());) sizes.add(parseFloat(getComputedStyle(n.parentElement).fontSize));
  return [...sizes];
})`);

test('List editing: typing, changing levels and joining paragraphs keep the live font consistent', () => lectern(async u => {
  await editList(u, "T.para('Peer', {}, {}, 1), T.para('A', {}, {}, 1)");
  await u.key('ArrowDown'); await u.key('End'); await u.key('Enter'); await u.key('Tab', { shift: true });
  await u.type('Peer'); await u.key('Home'); await u.key('Tab'); await u.key('Tab', { shift: true });
  await u.key('Backspace');
  assert.deepEqual(await visibleSizes(u), [[28], [28]]);
  assert.deepEqual(await u.evaluate('L.te.getSel()'), { p0: 1, o0: 1, p1: 1, o1: 1 });
  await u.key('Home'); await u.key('Delete'); await u.key('End');
  assert.deepEqual(await visibleSizes(u), [[28], [28]]);
  await u.key('Escape');
  assert.deepEqual(await visibleSizes(u), [[28], [28]]);
  assert.equal(await u.evaluate("L.txt.plain(L.ed.shape('list').tx)"), 'Peer\nPeer');
}));

test('List editing: Tab in the middle, at the end and over a selection changes the level without replacing text', () => lectern(async u => {
  await setup(u, "box('list', 60, 90, 'Plan')");
  await u.click(await at(u, 'list', 2));
  await u.evaluate("L.ui.exec('bullets')");
  const read = () => u.evaluate(`(() => {
    const p = L.te.target().tx.ps[0]; return [p.lvl, L.txt.paraText(p), L.te.getSel().o0, parseFloat(L.te.state.root.firstChild.style.paddingLeft)];
  })()`);
  const before = await read();
  await u.key('Tab');
  assert.deepEqual(await read(), [1, 'Plan', 2, before[3] + 36]);
  await u.key('End'); await u.key('Tab', { shift: true });
  assert.deepEqual(await read(), [0, 'Plan', 4, before[3]]);
  await u.key('Home', { shift: true }); await u.key('Tab');
  assert.equal(await u.evaluate('String(getSelection())'), 'Plan');
  assert.deepEqual(await read(), [1, 'Plan', 0, before[3] + 36]);
  await u.key('z', { ctrl: true });
  assert.deepEqual(await read(), [0, 'Plan', 0, before[3]]);
}));

test('List editing: typing in an empty paragraph with an IME keeps its own formatting', () => lectern(async u => {
  await editList(u, "T.para('Top', {}, { sz: 40, b: true }), T.para('', {}, { sz: 19 }, 1), T.para('End', {}, { sz: 20 }, 2)");
  await u.key('ArrowDown');
  await u.send('Input.imeSetComposition', { text: 'pinyin', selectionStart: 6, selectionEnd: 6 });
  await pause(100);
  await u.send('Input.insertText', { text: '\u65b0\u5185\u5bb9' }); await pause(150);
  assert.deepEqual(await u.evaluate('[L.fmt.state().sz, L.fmt.state().b]'), [19, false]);
  await u.key('Escape');
  assert.deepEqual(await visibleSizes(u), [[40], [19], [20]]);
}));

test('List editing: forward Delete and replacing a cross-paragraph selection use the surviving level', () => lectern(async u => {
  await editList(u, "T.para('Root'), T.para('Item', {}, {}, 1)", 4);
  await u.key('Delete');
  assert.deepEqual(await visibleSizes(u), [[32]]);
  await u.key('z', { ctrl: true });
  assert.deepEqual(await visibleSizes(u), [[32], [28]]);
  await u.key('ArrowRight', { shift: true }); await u.key('ArrowRight', { shift: true });
  await u.type('X');
  assert.equal(await u.evaluate('L.txt.plain(L.te.target().tx)'), 'RootXtem');
  assert.deepEqual(await visibleSizes(u), [[32]]);
}));

test('List editing: composing over a paragraph break replaces the selection once and honours pending bold', () => lectern(async u => {
  await editList(u, "T.para('Alpha'), T.para('Beta', {}, {}, 1)", 5);
  const compose = async text => {
    await u.send('Input.imeSetComposition', { text: 'pinyin', selectionStart: 6, selectionEnd: 6 });
    await pause(100); await u.send('Input.insertText', { text }); await pause(150);
  };
  await u.key('ArrowRight', { shift: true }); await u.key('ArrowRight', { shift: true });
  await compose('\u7f16\u8f91');
  assert.equal(await u.evaluate('L.txt.plain(L.te.target().tx)'), 'Alpha\u7f16\u8f91eta');
  await u.key('End'); await u.key('b', { ctrl: true }); await compose('\u52a0\u7c97');
  assert.deepEqual(await u.evaluate('L.te.target().tx.ps[0].rs.map(r => [r.t, !!r.b])'), [['Alpha\u7f16\u8f91eta', false], ['\u52a0\u7c97', true]]);
}));

// Supply the browser editing commands that the OS normally sends with these keys.
async function clipboard(u, command) {
  const key = { Cut: 'x', Copy: 'c', Paste: 'v' }[command], code = key.toUpperCase();
  const opts = { key, code: 'Key' + code, modifiers: 2, windowsVirtualKeyCode: code.charCodeAt(0) };
  await u.send('Input.dispatchKeyEvent', { type: 'rawKeyDown', ...opts, commands: [command] });
  await pause(40); await u.send('Input.dispatchKeyEvent', { type: 'keyUp', ...opts }); await pause(180);
}

test('List editing: copy and paste preserve paragraph boundaries, levels and emphasis', () => lectern(async u => {
  await editList(u, "T.para('One'), T.para('Two', {}, { b: true }, 1), T.para('Three', {}, {}, 2)");
  await u.key('a', { ctrl: true }); await clipboard(u, 'Copy');
  await u.key('End', { ctrl: true }); await u.key('Enter'); await clipboard(u, 'Paste');
  const lines = [['One', 0, false], ['Two', 1, true], ['Three', 2, false]];
  assert.deepEqual(await u.evaluate('L.te.target().tx.ps.map(p => [L.txt.paraText(p), p.lvl, !!p.rs[0]?.b])'), [...lines, ...lines]);
  await u.key('z', { ctrl: true });
  assert.equal(await u.evaluate('L.txt.plain(L.te.target().tx)'), 'One\nTwo\nThree\n');
}));

test('List editing: the Outline keeps individual runs on a level change, typing and Undo', () => lectern(async u => {
  await editList(u, "{lvl:0, pp:{}, rs:[{t:'Line'}, {t:'End', b:true, sz:44}]}");
  await u.key('Escape'); await u.evaluate("L.panes.left.setTab('outline')");
  await u.click(await u.el('.outline .ol-row.body')); await u.key('End');
  await u.key('Tab'); await pause(800);
  const read = () => u.evaluate("L.ed.shape('list').tx.ps.map(p => [p.lvl, ...p.rs.map(r => [r.t, !!r.b, r.sz || 0])])");
  const original = [[1, ['Line', false, 0], ['End', true, 44]]];
  assert.deepEqual(await read(), original);
  await u.type('!'); await pause(800);
  assert.deepEqual(await read(), [[1, ['Line', false, 0], ['End!', true, 44]]]);
  await u.key('z', { ctrl: true });
  assert.deepEqual(await read(), original);
  await u.key('z', { ctrl: true });
  assert.deepEqual(await read(), [[0, ...original[0].slice(1)]]);
}));
/** AutoShapes ▸ Lines ▸ tool on the Drawing toolbar */
async function lineTool(u, label) { await u.click(await u.el('[data-as]')); await u.pick('Lines', label); }
/** edit boxA ("Alpha beta gamma delta epsilon") with "beta" selected */
async function editBeta(u) {
  await u.click(await at(u, 'boxA', 3));
  await u.drag(await at(u, 'boxA', 6), await at(u, 'boxA', 10));
  assert.deepEqual(await u.evaluate('String(window.getSelection())'), 'beta', 'setup: "beta" selected');
}
const BOXES = `box('boxA', 60, 300, 'Alpha beta gamma delta epsilon', true), box('boxB', 60, 380, 'Second box with other words')`;
const RECT = `rect('rectR', 200, 150, 120, 80)`;
const OK_TEXT = 'Alpha Q gamma delta epsilon';

/* ---------- Phase 1: data loss and wrong edits ---------- */

test('Review: Shift+Down extends the thumbnail selection and the pasted group stays selected', () => lectern(async u => {
  await setup(u, RECT, 4);
  await u.click(await thumb(u, 1));
  const selected = () => u.evaluate('[...L.app.slideSel]');
  await u.key('ArrowDown', { shift: true }); await u.key('ArrowDown', { shift: true });
  assert.deepEqual(await selected(), [1,2,3]);
  await u.key('ArrowUp', { shift: true });
  assert.deepEqual(await selected(), [1,2]);
  await clipboard(u, 'Copy'); await u.click(await thumb(u, 0)); await clipboard(u, 'Paste');
  assert.equal(await order(u), 'S1,S2,S3,S2,S3,S4');
  assert.deepEqual(await selected(), [1,2]);
  await u.key('Delete');
  assert.equal(await order(u), 'S1,S2,S3,S4');
}));

test('Review: tab-separated data fills a selected table range as one undo step', () => lectern(async u => {
  await setup(u, "table('grid', 50, 90)");
  await u.drag(await cell(u, 'grid', 2, 2), await cell(u, 'grid', 1, 1));
  const read = () => u.evaluate("L.ed.shape('grid').tbl.rows.map(row => row.cells.map(c => L.txt.plain(c.tx)))");
  const before = await read();
  const selection = await u.evaluate('L.ed.cellSel');
  await u.evaluate('navigator.clipboard.writeText(' + JSON.stringify('North\t45\r\n"Two\nlines"\t43\r\n') + ')');
  await clipboard(u, 'Paste');
  const after = [['r0c0','r0c1','r0c2'],['r1c0','North','45'],['r2c0','Two\nlines','43']];
  assert.deepEqual(await read(), after);
  await u.key('z', { ctrl: true }); assert.deepEqual(await read(), before);
  assert.deepEqual(await u.evaluate('L.ed.cellSel'), selection);
  await u.key('y', { ctrl: true }); assert.deepEqual(await read(), after);
  assert.deepEqual(await u.evaluate('L.ed.cellSel'), { r0: 1, c0: 1, r1: 2, c1: 2 });
}));

test('Review: chart datasheet pastes every number, rejects a partial block and survives reopening', () => lectern(async u => {
  await u.click(await u.button('insertChart'));
  const data = [[30,34,42,45],[19,25,30,32],[26,34,38,43]];
  const read = () => u.evaluate('[...document.querySelectorAll(".datasheet td input")].map(n => +n.value)');
  const paste = async text => {
    await u.click(await u.el('.datasheet td input')); await u.key('a', { ctrl: true });
    await u.evaluate('navigator.clipboard.writeText(' + JSON.stringify(text) + ')');
    await clipboard(u, 'Paste');
  };
  await paste(data.map(row => row.join('\t')).join('\n'));
  assert.deepEqual(await read(), data.flat());
  await paste('99\tinvalid\n12\t34');
  assert.deepEqual(await read(), data.flat());
  assert.equal(await u.evaluate('document.querySelectorAll(".dlg").length'), 2);
  await u.key('Enter');
  await u.click(await u.el('.dlg .dlg-foot .primary'));
  const values = await u.evaluate(`(async () => {
    const p = await L.pptx.read(new Uint8Array(await (await L.pptx.write(L.pres)).arrayBuffer()));
    return p.slides[0].shapes.find(s => s.chart).chart.series.map(s => s.vals);
  })()`);
  assert.deepEqual(values, data);
}));

test('Review: pasting after a thumbnail click gives Delete to the pasted object', () => lectern(async u => {
  await setup(u, RECT, 2);
  await u.click(await shapeBox(u, 'rectR')); await clipboard(u, 'Copy');
  await u.click(await thumb(u, 1));
  const n = await count(u);
  await clipboard(u, 'Paste');
  assert.equal(await count(u), n + 1);
  await u.key('Delete');
  assert.equal(await order(u), 'S1,S2');
  assert.equal(await count(u), n);
  await u.key('z', { ctrl: true });
  assert.equal(await count(u), n + 1);
}));

test('Review: inserting a picture while typing selects the picture and leaves the title untouched', () => lectern(async u => {
  await editList(u, "T.para('Source view')", 11);
  await u.evaluate(`(async () => {
    const blob = await new Promise(resolve => document.createElement('canvas').toBlob(resolve));
    await L.app.insertPictureFiles([new File([blob], 'source.png', { type: blob.type })]);
  })()`);
  await u.key('Backspace');
  assert.equal(await text(u, 'list'), 'Source view');
  assert.equal(await count(u), 1);
  await u.key('z', { ctrl: true });
  assert.equal(await count(u), 2);
}));

test('Review: a cut slide keeps its jump target on the first paste and a second paste makes a copy', () => lectern(async u => {
  await setup(u, "box('jump',60,90,'Go')", 3);
  await u.evaluate(`L.pres.slides[0].shapes[0].tx.ps[0].rs[0].link = { slide: L.pres.slides[1].id }`);
  await u.click(await thumb(u, 1)); await clipboard(u, 'Cut');
  await u.click(await thumb(u, 1)); await clipboard(u, 'Paste');
  const target = () => u.evaluate('L.pres.slides.findIndex(s => s.id === L.pres.slides[0].shapes[0].tx.ps[0].rs[0].link.slide)');
  assert.equal(await target(), 2);
  await clipboard(u, 'Paste');
  assert.equal(await u.evaluate('new Set(L.pres.slides.map(s => s.id)).size'), 4);
  assert.equal(await target(), 2);
  await u.key('z', { ctrl: true }); await u.key('z', { ctrl: true }); await u.key('z', { ctrl: true });
  assert.equal(await target(), 1);
  await u.key('y', { ctrl: true }); await u.key('y', { ctrl: true });
  assert.equal(await target(), 2);
}));

test('Review: inserting an Outline title keeps slides, notes and objects attached to the same titles', () => lectern(async u => {
  await u.evaluate(`(() => {
    const p = L.model.newPresentation();
    p.slides = ['First','Second','Third'].map((title,i) => {
      const s = L.model.newSlide(p, 'text'); L.txt.setPlain(s.shapes[0].tx, title);
      L.txt.setPlain(s.shapes[1].tx, title + ' body'); s.notes = title + ' notes';
      if (i === 1) s.shapes.push(L.model.newTable(p,s,2,2,60,200,400));
      return s;
    });
    L.app.loadPres(p, 'Outline'); L.panes.left.setTab('outline');
  })()`);
  const read = () => u.evaluate(`L.pres.slides.map(s => [s.id, L.model.slideTitle(s), L.txt.plain(s.shapes[1].tx), s.notes, s.shapes.length])`);
  const before = await read();
  await u.click(await u.el('.outline .ol-row.title')); await u.key('End'); await u.key('Enter'); await u.type('New');
  await pause(850);
  const after = await read();
  assert.equal(after.length, 4);
  assert.deepEqual([after[0],after[2],after[3]], before);
  assert.deepEqual(after[1].slice(1), ['New','','',2]);
  await u.key('z', { ctrl: true }); assert.deepEqual(await read(), before);
  await u.key('y', { ctrl: true }); assert.deepEqual(await read(), after);
}));

test('P1 After a thumbnail click, a click on a shape takes the keyboard: Delete deletes the shape', () => lectern(async (u) => {
  await setup(u, RECT, 2);
  await u.click(await thumb(u, 0));
  await u.click(await shapeBox(u, 'rectR'));
  assert.deepEqual((await state(u)).sel, ['rectR'], 'setup: the rectangle is selected');
  await u.key('Delete');
  assert.equal(await order(u), 'S1,S2', 'no slide is deleted');
  assert.equal(await count(u), 0, 'the rectangle is deleted');
  u.clean();
}));

for (const [id, cmd, prop, value] of [['P2a', 'bold', 'b', true], ['P2b', 'alignCenter', 'algn', 'ctr']]) {
  test(`${id} ${cmd === 'bold' ? 'Bold' : 'Center'} on a dragged range of table cells formats those cells only`, () => lectern(async (u) => {
    await setup(u, `table('tbl', 100, 150)`);
    await u.click(await cell(u, 'tbl', 0, 0));
    await u.drag(await cell(u, 'tbl', 0, 0), await cell(u, 'tbl', 1, 1), 10);
    await u.click(await u.button(cmd));
    const got = await u.evaluate(`L.ed.shape('tbl').tbl.rows.map((r) => r.cells.map((c) => { const p = c.tx.ps[0]; return ${prop === 'b' ? '!!(p.rs[0] && p.rs[0].b)' : "(p.pp && p.pp.algn) || null"}; }))`);
    const off = prop === 'b' ? false : null;
    assert.deepEqual(got, [[value, value, off], [value, value, off], [off, off, off]], 'the four selected cells, not the rest');
    u.clean();
  }));
}

test('a range of table cells stays selected after formatting: a second command formats the same cells', () => lectern(async (u) => {
  await setup(u, `table('tbl', 100, 150)`);
  await u.click(await cell(u, 'tbl', 0, 0));
  await u.drag(await cell(u, 'tbl', 0, 0), await cell(u, 'tbl', 1, 1), 10);
  await u.click(await u.button('bold'));
  await u.click(await u.button('italic'));
  const got = await u.evaluate(`L.ed.shape('tbl').tbl.rows.map((r) => r.cells.map((c) => { const x = c.tx.ps[0].rs[0] || {}; return (x.b ? 'B' : '-') + (x.i ? 'I' : '-'); }))`);
  assert.deepEqual(got, [['BI', 'BI', '--'], ['BI', 'BI', '--'], ['--', '--', '--']]);
  u.clean();
}));

/* ---------- Phase 2: one drag lifecycle ---------- */

test('P5a Esc during a move cancels it: the shape stays where it was', () => lectern(async (u) => {
  await setup(u, RECT);
  const c = await shapeBox(u, 'rectR');
  await u.press(c); await u.glide(c, { x: c.x + 80, y: c.y + 40 }, 6);
  await u.esc();
  await u.glide({ x: c.x + 80, y: c.y + 40 }, { x: c.x + 100, y: c.y + 50 }, 2); await u.release({ x: c.x + 100, y: c.y + 50 });
  assert.deepEqual(await geo(u, 'rectR'), [200, 150, 120, 80], 'not moved');
  u.clean();
}));

test('P5b Esc during a resize cancels it: the shape keeps its size', () => lectern(async (u) => {
  await setup(u, RECT);
  const c = await shapeBox(u, 'rectR');
  await u.click(c);
  const corner = { x: c.r, y: c.b };   // the bottom-right sizing handle
  await u.press(corner); await u.glide(corner, { x: corner.x + 60, y: corner.y + 50 }, 6);
  await u.esc();
  await u.glide({ x: corner.x + 60, y: corner.y + 50 }, { x: corner.x + 70, y: corner.y + 60 }, 2); await u.release({ x: corner.x + 70, y: corner.y + 60 });
  assert.deepEqual(await geo(u, 'rectR'), [200, 150, 120, 80], 'not resized');
  u.clean();
}));

test('P5c Esc while dragging out a rectangle draws nothing', () => lectern(async (u) => {
  await setup(u, RECT);
  await u.click(await u.button('drawRect'));
  const a = await slidePt(u, 500, 100), b = await slidePt(u, 650, 200);
  await u.press(a); await u.glide(a, b, 6);
  await u.esc();
  await u.glide(b, { x: b.x + 10, y: b.y + 10 }, 2); await u.release({ x: b.x + 10, y: b.y + 10 });
  assert.equal(await count(u), 1, 'no rectangle added');
  assert.equal(await u.evaluate(`L.ed.scroller.classList.contains('drawing')`), false, 'Esc also ends the tool');
  u.clean();
}));

test('R1 a key pressed in the middle of a resize waits: the resize is one undo step, and two Undos bring back the original', () => lectern(async (u) => {
  await setup(u, RECT);
  const before = await geo(u, 'rectR');
  await u.click(await shapeBox(u, 'rectR'));
  const se = await u.el('.ed-overlay [data-h="se"]'), to = { x: se.x + 60, y: se.y + 40 };
  await u.press(se); await u.glide(se, to, 6);
  await u.key('ArrowRight');
  await u.release(to);
  const resized = await geo(u, 'rectR');
  assert.deepEqual(resized.slice(0, 2), before.slice(0, 2), 'the arrow key moved nothing');
  assert.ok(resized[2] > before[2] && resized[3] > before[3], 'the release resized it');
  await u.key('z', { ctrl: true });
  assert.deepEqual(await geo(u, 'rectR'), before, 'one Undo brings back the original');
  await u.key('z', { ctrl: true });
  assert.deepEqual(await geo(u, 'rectR'), before, 'and a second changes nothing');
  u.clean();
}));

test('Ctrl+Z in the middle of a resize undoes the resize, not the move before it; Ctrl+Y brings back nothing uncommitted', () => lectern(async (u) => {
  await setup(u, RECT);
  const c = await shapeBox(u, 'rectR');
  await u.drag(c, { x: c.x + 40, y: c.y }, 6);
  const moved = await geo(u, 'rectR');
  await u.click(await shapeBox(u, 'rectR'));
  const se = await u.el('.ed-overlay [data-h="se"]'), to = { x: se.x + 60, y: se.y + 40 };
  await u.press(se); await u.glide(se, to, 6);
  await u.key('z', { ctrl: true });
  await u.release(to);
  assert.deepEqual(await geo(u, 'rectR'), moved, 'the shape is as it was moved: the resize is undone, the move kept');
  await u.key('y', { ctrl: true });
  assert.deepEqual(await geo(u, 'rectR'), moved, 'nothing to redo');
  u.clean();
}));

test('P5d Esc during a scribble draws nothing, without an error', () => lectern(async (u) => {
  await setup(u, RECT);
  await lineTool(u, 'Scribble');
  const a = await slidePt(u, 400, 300), b = await slidePt(u, 520, 380);
  await u.press(a); await u.glide(a, b, 8);
  await u.esc();
  await u.glide(b, { x: b.x + 20, y: b.y - 30 }, 3); await u.release({ x: b.x + 20, y: b.y - 30 });
  assert.deepEqual(u.errors, [], 'no TypeError when the button is let go');
  assert.equal(await count(u), 1, 'no scribble added');
  u.clean();
}));

test('P5e Esc while dragging a thumbnail cancels the reorder', () => lectern(async (u) => {
  await setup(u, '', 3);
  const a = await thumb(u, 0), c = await thumb(u, 2);
  await u.press(a); await u.glide(a, { x: a.x, y: c.b + 10 }, 10);
  await u.esc();
  await u.glide({ x: a.x, y: c.b + 10 }, { x: a.x, y: c.b + 14 }, 2); await u.release({ x: a.x, y: c.b + 14 });
  assert.equal(await order(u), 'S1,S2,S3', 'the slides keep their order');
  u.clean();
}));

test('P5f A right-click during a move cancels it, as Esc does, and opens no menu', () => lectern(async (u) => {
  await setup(u, RECT);
  const c = await shapeBox(u, 'rectR'), b = { x: c.x + 70, y: c.y + 50 };
  await u.press(c); await u.glide(c, b, 6);
  await u.mouse('mousePressed', b, { button: 'right' }); await pause(60);
  await u.mouse('mouseReleased', b, { button: 'right' }); await pause(100);
  await u.glide(b, { x: b.x + 20, y: b.y + 20 }, 3); await u.release({ x: b.x + 20, y: b.y + 20 });
  assert.deepEqual(await geo(u, 'rectR'), [200, 150, 120, 80], 'not moved');
  assert.equal(await u.evaluate('L.ui.menuOpen()'), false, 'and opens no menu');
  u.clean();
}));

test('P10 Another drawing tool abandons an unfinished freeform: the next freeform has only its own points', () => lectern(async (u) => {
  await setup(u, '');
  await lineTool(u, 'Freeform');
  await u.click(await slidePt(u, 100, 100));
  await u.click(await slidePt(u, 200, 150));
  await u.click(await u.button('drawRect'));
  assert.equal(await u.evaluate(`document.querySelectorAll('.ed-overlay .draw-ghost').length`), 0, 'the unfinished freeform is gone from the slide');
  await u.drag(await slidePt(u, 600, 100), await slidePt(u, 700, 180));
  await lineTool(u, 'Freeform');
  await u.click(await slidePt(u, 100, 350));
  await u.click(await slidePt(u, 200, 420));
  await u.dblclick(await slidePt(u, 300, 380));
  const spans = await u.evaluate(`L.ed.slide().shapes.filter((s) => s.geom === 'custom').map((s) => [Math.round(s.y), Math.round(s.y + s.h)])`);
  assert.ok(spans.length >= 1, 'a freeform was drawn');
  for (const [top, bottom] of spans) assert.ok(bottom <= 160 || top >= 345, `a freeform spans y ${top}–${bottom}: it joins the abandoned points to the new ones`);
  u.clean();
}));

test('P14 A move whose release is lost (let go in another tab) does not follow the pointer afterwards', () => lectern(async (u) => {
  await setup(u, RECT);
  const c = await shapeBox(u, 'rectR'), b = { x: c.x + 70, y: c.y + 40 };
  await u.press(c); await u.glide(c, b, 6);
  await u.releaseInOtherTab();
  const before = await shapeBox(u, 'rectR');
  await u.glide(b, { x: b.x + 200, y: b.y + 120 }, 6);   // no button held
  const after = await shapeBox(u, 'rectR');
  assert.deepEqual([after.l, after.t], [before.l, before.t], 'the shape stays put while the pointer only hovers');
  u.clean();
}));

/* ---------- Phase 3: the keyboard back to the document ---------- */

for (const [id, how, show] of [
  ['P7a', 'Format ▸ Font…, Cancel', async (u) => { await u.menu('Format', 'Font'); return 'cancel'; }],
  ['P7b', 'Format ▸ Font…, Esc', async (u) => { await u.menu('Format', 'Font'); return 'esc'; }],
  ['P7c', 'the context menu\'s Font…, Cancel', async (u) => { await u.rightClick(await at(u, 'boxA', 8)); await u.pick('Font'); return 'cancel'; }],
  ['P7d', 'the Hyperlink button, Cancel', async (u) => { await u.click(await u.button('hyperlink')); return 'cancel'; }],
]) {
  test(`${id} After ${how}, the text selection is kept and typing replaces it`, () => lectern(async (u) => {
    await setup(u, BOXES);
    await editBeta(u);
    const close = await show(u);
    await pause(300);
    assert.equal(await u.evaluate('L.ui.dialogOpen()'), true, 'setup: the dialog is open');
    if (close === 'esc') await u.esc();
    else await u.click(await u.evaluate(`(() => { const b = [...document.querySelectorAll('.dlg .dlg-foot .btn')].find((b) => /cancel/i.test(b.textContent)); const r = b.getBoundingClientRect(); return { x: r.left + r.width / 2, y: r.top + r.height / 2 }; })()`));
    await u.type('Q');
    assert.equal(await text(u, 'boxA'), OK_TEXT, 'typing replaces "beta"');
    u.clean();
  }));
}

test('With the Slides pane holding the keyboard, Format ▸ Background… closed with Esc gives it back: Delete deletes the slide', () => lectern(async (u) => {
  await setup(u, '', 3);
  await u.click(await thumb(u, 0));
  await u.menu('Format', 'Background');
  assert.equal(await u.evaluate('L.ui.dialogOpen()'), true, 'setup: the dialog is open');
  await u.esc(); await pause(200);
  await u.key('Delete');
  assert.equal(await order(u), 'S2,S3', 'Delete deletes the slide');
  u.clean();
}));

for (const [view, editor] of [['normal', 'notes-in'], ['notes', 'np-notes']]) {
  test(`Editing the speaker notes, Print closes with Esc and restores the caret in the ${view} view`, () => lectern(async (u) => {
    await setup(u, '');
    if (view === 'notes') await u.evaluate("L.app.setView('notes')");
    await u.click(await u.el('.' + editor));
    await u.key('End');
    await u.type(' more');
    const notes = await u.evaluate('L.ed.slide().notes');
    assert.ok(notes.endsWith(' more'), 'setup: typed into the notes');
    await u.key('p', { ctrl: true }); await pause(300);
    assert.equal(await u.evaluate('L.ui.dialogOpen()'), true, 'setup: the Print dialog is open');
    await u.esc(); await pause(200);
    assert.equal(await u.focused(), editor, 'the notes have the keyboard');
    await u.type('X');
    assert.equal(await u.evaluate('L.ed.slide().notes'), notes + 'X', 'typing goes on where it was');
    u.clean();
  }));
}

/* ---------- Phase 4: one owner per piece of state ---------- */

test('P3 Editing text, a click on the current slide\'s thumbnail ends the edit: Delete then deletes the slide', () => lectern(async (u) => {
  await setup(u, BOXES, 2);
  await editBeta(u);
  await u.click(await thumb(u, 0));
  assert.equal((await state(u)).editing, null, 'text editing ended');
  await u.key('Delete');
  assert.equal(await order(u), 'S2', 'the slide is deleted');
  u.clean();
}));

test('After an edit on the slide, the thumbnail\'s star previews the transition on the thumbnail shown', () => lectern(async (u) => {
  await setup(u, RECT);
  await u.evaluate(`(() => { L.ed.slide().trans = { type: 'fade', spd: 'slow', click: true }; L.panes.left.render();
    const play = L.show.previewTransition; L.show.previewTransition = function (host, ...a) { window.__previewOn = host.isConnected; return play(host, ...a); }; })()`);
  await pause(300);
  await u.click(await shapeBox(u, 'rectR'));
  await u.key('ArrowRight'); await pause(600);   // a nudge: the thumbnail is refreshed in place
  await u.click(await u.el('.th[data-i="0"] .th-star'));
  assert.equal(await u.evaluate('window.__previewOn'), true, 'the preview plays on the thumbnail on screen');
  u.clean();
}));

test('A selected diagram\'s frame: its edge shows the move cursor, a click there keeps it selected and a drag moves it', () => lectern(async (u) => {
  await setup(u, '');
  await u.evaluate(`L.diagram.insert(L.smartart.LAYOUTS[0].id)`); await pause(400);
  const id = await u.evaluate(`L.ed.slide().shapes[0].id`);
  assert.equal(await u.evaluate(`L.ed.slide().shapes[0].type`), 'group', 'setup: the diagram, selected');
  const geo0 = await geo(u, id);
  const fr = await u.evaluate(`(() => { const r = document.querySelector('.sel-frame[data-sid="${id}"]').getBoundingClientRect(); return { x: Math.round(r.left + r.width / 3), y: Math.round(r.top + 1), b: Math.round(r.bottom - 1) }; })()`);
  assert.equal(await u.evaluate(`getComputedStyle(document.elementFromPoint(${fr.x}, ${fr.y})).cursor`), 'move', 'the top edge');
  assert.equal(await u.evaluate(`getComputedStyle(document.elementFromPoint(${fr.x}, ${fr.b})).cursor`), 'move', 'the bottom edge');
  await u.click({ x: fr.x, y: fr.y });
  assert.deepEqual(await u.evaluate('L.ed.sel'), [id], 'a click on the edge keeps the diagram selected');
  await u.drag({ x: fr.x, y: fr.y }, { x: fr.x + 60, y: fr.y + 30 }, 6);
  const geo1 = await geo(u, id);
  assert.ok(geo1[0] > geo0[0] && geo1[1] > geo0[1], 'a drag on the edge moves it');
  assert.deepEqual(geo1.slice(2), geo0.slice(2), 'without resizing it');
  u.clean();
}));

test('P4a In the Slides pane, Delete twice deletes two slides', () => lectern(async (u) => {
  await setup(u, '', 4);
  await u.click(await thumb(u, 0));
  await u.key('Delete');
  assert.equal(await order(u), 'S2,S3,S4', 'setup: the first Delete');
  await u.key('Delete');
  assert.equal(await order(u), 'S3,S4', 'the second Delete deletes the next slide');
  u.clean();
}));

test('P4b After dragging a thumbnail to another place, Delete deletes the moved slide', () => lectern(async (u) => {
  await setup(u, '', 3);
  const a = await thumb(u, 0), c = await thumb(u, 2);
  await u.drag(a, { x: a.x, y: c.b + 10 }, 10);
  assert.equal(await order(u), 'S2,S3,S1', 'setup: the slide moved');
  await u.key('Delete');
  assert.equal(await order(u), 'S2,S3', 'the moved slide is deleted');
  u.clean();
}));

test('P6a Shift+click on a text box adds it to the selection, without editing it', () => lectern(async (u) => {
  await setup(u, BOXES);
  await u.click(await at(u, 'boxA', 3));
  await u.esc();
  assert.deepEqual(await state(u), { editing: null, sel: ['boxA'] }, 'setup: boxA selected as an object');
  await u.click(await at(u, 'boxB', 8), { shift: true });
  assert.deepEqual(await state(u), { editing: null, sel: ['boxA', 'boxB'] }, 'both boxes selected');
  u.clean();
}));

test('P6b Ctrl+click on a text box adds it to the selection, without editing it', () => lectern(async (u) => {
  await setup(u, `${BOXES}, ${RECT}`);
  await u.click(await shapeBox(u, 'rectR'));
  assert.deepEqual(await state(u), { editing: null, sel: ['rectR'] }, 'setup: the rectangle selected');
  await u.click(await at(u, 'boxB', 8), { ctrl: true });
  assert.deepEqual(await state(u), { editing: null, sel: ['rectR', 'boxB'] }, 'both selected');
  u.clean();
}));

test('P8 Dragging across the cells of a table selects cells; the table does not move', () => lectern(async (u) => {
  await setup(u, `table('tbl', 100, 150)`);
  await u.drag(await cell(u, 'tbl', 0, 0), await cell(u, 'tbl', 1, 2), 10);
  assert.deepEqual((await geo(u, 'tbl')).slice(0, 2), [100, 150], 'the table stays where it was');
  assert.deepEqual(await u.evaluate('L.ed.cellSel'), { r0: 0, c0: 0, r1: 1, c1: 2 }, 'the cells are selected (the Tables and Borders toolbar waited for the release, so the cells stayed under the pointer)');
  await pause(600);
  assert.equal(await u.evaluate('L.app.toolbarsEl.tables.hidden'), false, 'the Tables and Borders toolbar shows after the release');
  u.clean();
}));

test('P9 A click into one cell clears the highlight of a selected range of cells', () => lectern(async (u) => {
  await setup(u, `table('tbl', 100, 150)`);
  const highlights = () => u.evaluate(`document.querySelectorAll('.cell-sel').length`);
  await u.click(await cell(u, 'tbl', 0, 0));
  await u.drag(await cell(u, 'tbl', 0, 0), await cell(u, 'tbl', 1, 1), 10);
  assert.equal(await highlights(), 1, 'setup: the range is highlighted');
  await u.click(await cell(u, 'tbl', 2, 2));
  assert.equal(await highlights(), 0, 'no range highlighted');
  u.clean();
}));

test('P11 Editing text, a click on the hatched border selects the box as an object: Delete deletes it', () => lectern(async (u) => {
  await setup(u, BOXES);
  await u.click(await at(u, 'boxA', 3));
  const ring = await u.el('.edit-ring');
  await u.click({ x: ring.l + (ring.r - ring.l) * 0.3, y: ring.t + 1.5 });
  assert.deepEqual(await state(u), { editing: null, sel: ['boxA'] }, 'the box selected, its text not edited');
  await u.key('Delete');
  assert.equal(await text(u, 'boxA'), null, 'the box is deleted');
  u.clean();
}));

/** zoom to 200 % with the Zoom box, then drag the slide area's vertical scroll bar down */
async function zoomAndScroll(u) {
  await u.click(await u.el('#tb-zoom'));
  await u.type('200'); await u.key('Enter');
  /* the scroll bar where it is at the drag (a selected object's task pane may have opened beside it) */
  return async () => {
    const sb = await u.evaluate(`(() => { const s = L.ed.scroller, r = s.getBoundingClientRect(); return { x: r.right - (s.offsetWidth - s.clientWidth) / 2, y: r.top + 40 }; })()`);
    await u.press(sb); await u.glide(sb, { x: sb.x, y: sb.y + 120 }, 8); await u.release({ x: sb.x, y: sb.y + 120 });
    assert.ok(await u.evaluate('L.ed.scroller.scrollTop') > 0, 'setup: the slide area scrolled');
  };
}

test('P12a Dragging the scroll bar keeps the selection', () => lectern(async (u) => {
  await setup(u, `rect('rectR', 30, 30, 100, 60)`);
  const scroll = await zoomAndScroll(u);
  await u.click(await shapeBox(u, 'rectR'));
  assert.deepEqual((await state(u)).sel, ['rectR'], 'setup: the rectangle is selected');
  await scroll();
  assert.deepEqual(await state(u), { editing: null, sel: ['rectR'] }, 'still selected');
  u.clean();
}));

test('P12b Dragging the scroll bar keeps text editing', () => lectern(async (u) => {
  await setup(u, `box('boxA', 30, 30, 'Alpha beta gamma delta epsilon')`);
  const scroll = await zoomAndScroll(u);
  await u.click(await at(u, 'boxA', 3));
  assert.equal((await state(u)).editing, 'boxA', 'setup: editing');
  await scroll();
  assert.equal((await state(u)).editing, 'boxA', 'still editing');
  u.clean();
}));

test('P13 A double-click on a word in an unselected AutoShape selects the word', () => lectern(async (u) => {
  await setup(u, `rect('rectT', 80, 120, 420, 100, 'Alpha beta gamma delta')`);
  await u.dblclick(await at(u, 'rectT', 8));
  assert.equal((await state(u)).editing, 'rectT', 'its text is edited');
  assert.equal(await u.evaluate('String(window.getSelection())'), 'beta', 'the word is selected');
  u.clean();
}));

test('P4c A thumbnail drawn again after an edit keeps its elements, so a press on it in the meantime keeps its click', () => lectern(async (u) => {
  await setup(u, BOXES, 2);
  await u.evaluate(`window.__frame = document.querySelector('.th[data-i="0"] .th-frame')`);
  await u.click(await at(u, 'boxA', 3));
  await u.type('xyz');
  await u.esc();
  await pause(700);
  assert.equal(await u.evaluate('__frame.isConnected'), true, 'the thumbnail\'s frame is the same element');
  u.clean();
}));

test('A history step recorded in the middle of a drag cancels the drag first: the shape is back, one step to undo', () => lectern(async (u) => {
  await setup(u, RECT);
  await u.click(await shapeBox(u, 'rectR'));
  const b = await shapeBox(u, 'rectR');
  await u.press(b); await u.glide(b, { x: b.x + 80, y: b.y + 40 }, 6);
  await u.evaluate(`(() => { L.hist.push('Other'); L.ed.shape('rectR').fill = '#FF0000'; })()`);
  await u.release({ x: b.x + 80, y: b.y + 40 });
  assert.deepEqual(await geo(u, 'rectR'), [200, 150, 120, 80], 'the move was cancelled');
  assert.equal(await u.evaluate('L.ui.dragging()'), false, 'no drag is live');
  await u.key('z', { ctrl: true });
  assert.deepEqual(await geo(u, 'rectR'), [200, 150, 120, 80], 'Undo puts back the other edit, in the right place');
  assert.notEqual(await u.evaluate(`L.ed.shape('rectR').fill`), '#FF0000', 'the other edit is undone');
  u.clean();
}));

/* ---------- Phase 5: the rest ---------- */

test('P15 "Click to add first slide" in an empty presentation adds a slide', () => lectern(async (u) => {
  await u.evaluate(`(() => { L.pres.slides.length = 0; L.ed.goto(0); L.panes.left.render(); })()`);
  await pause(300);
  await u.click(await u.el('.ed-empty'));
  assert.equal(await u.evaluate('L.pres.slides.length'), 1, 'one slide');
  u.clean();
}));

test('A thumbnail dragged and let go over the slide moves no slide', () => lectern(async (u) => {
  await setup(u, '', 3);
  const a = await thumb(u, 0), mid = await slidePt(u, 480, 270);
  await u.drag(a, mid, 10);
  assert.equal(await order(u), 'S1,S2,S3', 'the order is kept');
  assert.equal(await u.evaluate(`document.querySelectorAll('.drop-line').length`), 0, 'no drop line left');
  u.clean();
}));

test('Typing over a range of table cells goes into the first cell and ends the range; Delete empties the range, one Undo brings it back', () => lectern(async (u) => {
  await setup(u, `table('tbl', 100, 150)`);
  const cellText = (r, c) => u.evaluate(`L.txt.paraText(L.ed.shape('tbl').tbl.rows[${r}].cells[${c}].tx.ps[0])`);
  await u.click(await cell(u, 'tbl', 0, 0));
  await u.drag(await cell(u, 'tbl', 0, 0), await cell(u, 'tbl', 1, 1), 10);
  assert.equal(await u.evaluate(`document.querySelectorAll('.cell-sel').length`), 1, 'setup: the range is highlighted');
  await u.type('Z');
  assert.equal(await u.evaluate(`document.querySelectorAll('.cell-sel').length`), 0, 'the highlight is gone');
  assert.equal(await u.evaluate('L.ed.cellSel'), null, 'the range ended');
  await u.key('Escape'); await pause(200);
  assert.match(await cellText(0, 0), /Z/, 'Z went into the first cell');
  assert.equal(await cellText(1, 1), 'r1c1', 'the other cells are as they were');

  await u.click(await cell(u, 'tbl', 1, 1));
  await u.drag(await cell(u, 'tbl', 1, 1), await cell(u, 'tbl', 2, 2), 10);
  await u.key('Delete');
  assert.deepEqual([await cellText(1, 1), await cellText(1, 2), await cellText(2, 1), await cellText(2, 2)], ['', '', '', ''], 'the range is empty');
  assert.equal(await cellText(1, 0), 'r1c0', 'a cell outside the range is kept');
  assert.equal(await u.evaluate('L.ed.cellSel'), null, 'the range ended');
  await u.key('z', { ctrl: true });
  assert.equal(await cellText(2, 2), 'r2c2', 'one Undo brings the cells back');
  u.clean();
}));

test('Slide show: the pen let go in another tab draws nothing after it', () => lectern(async (u) => {
  await setup(u, '', 2);
  await u.key('F5'); await pause(800);
  await u.key('p', { ctrl: true }); await pause(200);
  /** how many ink pixels lie on a horizontal line at client y between x0 and x1 */
  const inked = (y, x0, x1) => u.evaluate(`(() => { const c = document.querySelector('.show canvas.ink'), r = c.getBoundingClientRect(), k = c.width / r.width;
    const d = c.getContext('2d').getImageData(Math.round((${x0} - r.left) * k), Math.round((${y} - r.top) * k), Math.round((${x1} - ${x0}) * k), 1).data;
    let n = 0; for (let i = 3; i < d.length; i += 4) if (d[i]) n++; return n; })()`);
  await u.press({ x: 300, y: 300 }); await u.glide({ x: 300, y: 300 }, { x: 500, y: 300 }, 6);
  assert.ok(await inked(300, 320, 480) > 0, 'setup: the pen draws');
  await u.releaseInOtherTab();
  await u.move({ x: 300, y: 500 }); await u.glide({ x: 300, y: 500 }, { x: 600, y: 500 }, 8);
  assert.equal(await inked(500, 320, 580), 0, 'nothing drawn after the button was let go');
  assert.equal(await u.evaluate('L.show.active'), true, 'setup: still in the show');
  await u.esc(); await u.esc();
  u.clean();
}));

test('Review: Ctrl+M in the speaker notes gives the keyboard to the new slide, whose title takes the typing', () => lectern(async u => {
  await u.click(await u.el('.notes-in'));
  await u.type('first');
  await u.key('m', { ctrl: true });
  await u.type('Next');
  assert.deepEqual(await u.evaluate(`L.pres.slides.map(s => [s.notes || '', L.txt.plain(s.shapes[0].tx)])`), [['first', ''], ['', 'Next']]);
  u.clean();
}));

test('A deck typed from the keyboard: Ctrl+Enter goes from the title to the text, and from the last placeholder to a new slide', () => lectern(async u => {
  await u.evaluate(`(async () => { L.app.loadPres(L.model.newPresentation(), 'Typed', { saved: true }); await new Promise((r) => setTimeout(r, 300)); L.ed.focusCanvas(); })()`);
  const deck = () => u.evaluate(`L.pres.slides.map((s) => s.shapes.filter((x) => x.ph && x.tx).map((x) => x.ph.type + ': ' + x.tx.ps.map((p) => L.txt.paraText(p)).join(' / ')))`);
  await u.type('Harbor review');
  await u.key('Enter', { ctrl: true });
  await u.type('Spring 2027');
  assert.deepEqual(await deck(), [['ctrTitle: Harbor review', 'subTitle: Spring 2027']], 'Ctrl+Enter in the title goes on to the subtitle');
  await u.key('Enter', { ctrl: true }); await pause(200);
  await u.type('Goals');
  await u.key('Enter', { ctrl: true });
  await u.type('Grow'); await u.key('Enter'); await u.type('Ten stores');
  assert.deepEqual(await deck(), [['ctrTitle: Harbor review', 'subTitle: Spring 2027'], ['title: Goals', 'body: Grow / Ten stores']], 'in the last placeholder it makes the next slide, whose title and text are typed the same way');
  assert.deepEqual(await u.evaluate('L.hist.undo.map((x) => x.label).filter((l) => l !== "Typing")'), ['New Slide'], 'the slide is the only step besides the typing');
  u.clean();
}));

test('Insert, Table: after OK the first cell has the keyboard, and what is typed goes into it', () => lectern(async u => {
  await setup(u, '');
  await u.menu('Insert', 'Table'); await pause(300);
  await u.key('Enter'); await pause(400);
  await u.type('Store'); await u.key('Tab'); await u.type('Sales');
  assert.deepEqual(await u.evaluate(`L.pres.slides[0].shapes.find((s) => s.tbl).tbl.rows[0].cells.map((c) => L.txt.plain(c.tx))`), ['Store', 'Sales', '']);
  u.clean();
}));

test('Review: Esc ends a full-screen show at once, and puts the pen away first', () => lectern(async u => {
  const show = () => u.evaluate(`[L.show.active, !!document.fullscreenElement, !!document.querySelector('.show.pen')]`);
  await u.key('F5'); await pause(600);
  assert.deepEqual(await show(), [true, true, false], 'setup: F5 starts the show in full screen');
  await u.esc(); await pause(400);
  assert.deepEqual(await show(), [false, false, false], 'one Esc ends the show and leaves full screen');
  await u.key('F5'); await pause(600);
  await u.key('p', { ctrl: true });
  assert.equal((await show())[2], true, 'setup: the pen is out');
  await u.esc(); await pause(400);
  const [active, , pen] = await show();
  assert.deepEqual([active, pen], [true, false], 'the first Esc puts the pen away and the show goes on');
  await u.esc(); await pause(400);
  assert.deepEqual(await show(), [false, false, false]);
  /* out of full screen another way (F11, the browser's button), the show goes on in the window; in a browser that
     keeps Esc for itself, leaving full screen is what Esc does there, and stands for the key */
  await u.key('F5'); await pause(600);
  await u.evaluate('document.exitFullscreen()'); await pause(400);
  assert.deepEqual(await show(), [true, false, false], 'the show goes on in the window');
  await u.esc(); await pause(400);
  await u.evaluate(`navigator.keyboard.lock = () => Promise.reject(new Error('this browser keeps Esc'))`);
  await u.key('F5'); await pause(600);
  assert.deepEqual(await show(), [true, true, false], 'setup: in full screen again, without the key');
  await u.evaluate('document.exitFullscreen()'); await pause(400);
  assert.deepEqual(await show(), [false, false, false], 'leaving full screen ended the show');
  u.clean();
}));

test('The Tables and Borders toolbar floats over the slide area: it comes without moving the slide, goes where it is dragged and stays there, and its close button turns it off', () => lectern(async u => {
  await setup(u, "table('t', 60, 200)");
  await u.evaluate(`(() => { delete L.app.opts.floatPos; L.app.opts.toolbars.tables = 'auto'; L.app.saveOpts(); })()`);   // as a new user has it
  const slide = () => u.evaluate(`(() => { const r = document.querySelector('.sl-edit').getBoundingClientRect(); return [Math.round(r.left), Math.round(r.top), Math.round(r.width)]; })()`);
  const bar = () => u.evaluate(`(() => { const e = [...document.querySelectorAll('.floatbar')].find((x) => !x.hidden); if (!e) return null; const r = e.getBoundingClientRect(), t = e.querySelector('.fb-title').getBoundingClientRect(), a = document.querySelector('.ed-scroll').getBoundingClientRect();
    return { name: e.querySelector('.fb-title span').textContent, x: Math.round(r.left), y: Math.round(r.top), inside: r.left >= a.left && r.right <= a.right && r.top >= a.top, title: { x: t.left + 40, y: t.top + t.height / 2 }, close: (() => { const c = e.querySelector('.fb-title button').getBoundingClientRect(); return { x: c.left + c.width / 2, y: c.top + c.height / 2 }; })() }; })()`);
  const before = await slide();
  assert.equal(await bar(), null, 'setup: no toolbar floats while nothing is selected');
  await u.click(await cell(u, 't', 0, 0)); await pause(700);
  const first = await bar();
  assert.deepEqual([first && first.name, first && first.inside, await slide()], ['Tables and Borders', true, before], 'in a cell, the toolbar floats over the slide area, and the slide is where it was');
  assert.equal((await state(u)).editing, 't', 'the keyboard is in the cell');
  await u.drag(first.title, { x: first.title.x - 200, y: first.title.y + 120 }, 6); await pause(200);
  const moved = await bar();
  assert.deepEqual([moved.x - first.x, moved.y - first.y, (await state(u)).editing], [-200, 120, 't'], 'dragged by its title it goes along, and the text keeps the keyboard');
  await u.esc(); await u.esc(); await pause(700);
  assert.equal(await bar(), null, 'it goes with the selection');
  await u.click(await cell(u, 't', 1, 1)); await pause(700);
  const again = await bar();
  assert.deepEqual([again.x, again.y], [moved.x, moved.y], 'and comes back where it was left');
  await u.click(again.close); await pause(700);
  assert.deepEqual([await bar(), await u.evaluate('L.app.opts.toolbars.tables'), (await state(u)).editing], [null, false, 't'], 'its close button turns it off: it stays away');
  await u.evaluate(`void L.ui.exec('tb_tables')`); await pause(700);
  assert.deepEqual([(await bar()).name, await u.evaluate('L.app.opts.toolbars.tables')], ['Tables and Borders', 'auto'], 'View, Toolbars with a table selected: it follows the selection again');
  /* a toolbar the user never placed, and a table lying where it would stand: it comes beside the table, not over it
     (the table as it is drawn: its rows are taller here than the frame it has, as in a file whose rows grew with their text) */
  await u.esc(); await u.esc();
  await u.evaluate(`(() => { delete L.app.opts.floatPos; L.app.saveOpts(); const t = L.ed.shape('t'); t.x = 140; t.y = 0; t.tbl.rows.forEach((r) => { r.h = 70; }); L.ed.render(); })()`); await pause(700);
  await u.click(await cell(u, 't', 0, 0)); await pause(700);
  const [tbl, over] = await u.evaluate(`(() => { const r = (e) => { const x = e.getBoundingClientRect(); return [x.left, x.top, x.right, x.bottom]; }; return [r(L.ed.elOf('t').querySelector('table')), r([...document.querySelectorAll('.floatbar')].find((x) => !x.hidden))]; })()`);
  assert.ok(over[0] >= tbl[2] || over[2] <= tbl[0] || over[1] >= tbl[3] || over[3] <= tbl[1], `the toolbar (${over.map(Math.round)}) stands clear of the table it came for (${tbl.map(Math.round)})`);
  /* left by the user over the table's second row, it does not stop a drag down into the cell under it */
  const from = await cell(u, 't', 0, 1), to = await cell(u, 't', 1, 1);
  await u.esc(); await u.esc();
  await u.evaluate(`(() => { const a = document.querySelector('.floatbars').getBoundingClientRect(), b = L.ed.elOf('t').querySelector('td[data-r="1"][data-c="1"]').getBoundingClientRect();
    L.app.opts.floatPos = { tables: { x: b.left - a.left - 20, y: b.top - a.top - 6 } }; L.app.saveOpts(); })()`);
  await u.click(from); await pause(700);
  assert.deepEqual(await u.evaluate(`[${JSON.stringify(from)}, ${JSON.stringify(to)}].map((p) => !!document.elementFromPoint(p.x, p.y).closest('.floatbar'))`), [false, true], 'setup: the toolbar lies over the second cell, from its top edge on');
  await u.drag(from, to, 6); await pause(200);
  assert.deepEqual(await u.evaluate('L.ed.cellSel'), { r0: 0, c0: 1, r1: 1, c1: 1 }, 'the cell under it is selected with the one above');
  /* a second toolbar that comes stands clear of the one that shows */
  await u.esc(); await u.esc(); await pause(500);
  await u.evaluate(`(() => { delete L.app.opts.floatPos; L.app.saveOpts(); })()`);
  await u.click(from); await pause(700);
  const here = await bar();
  await u.evaluate(`(() => { L.app.opts.toolbars.picture = true; L.app.updateToolbars(); })()`); await pause(400);
  const [p1, p2] = await u.evaluate(`[...document.querySelectorAll('.floatbar')].filter((x) => !x.hidden).map((e) => { const r = e.getBoundingClientRect(); return [Math.round(r.left), Math.round(r.top), Math.round(r.right), Math.round(r.bottom)]; })`);
  assert.ok(p1 && p2 && (p1[3] <= p2[1] || p2[3] <= p1[1] || p1[2] <= p2[0] || p2[2] <= p1[0]), `Picture, turned on while Tables and Borders shows, stands clear of it (${p1}; ${p2})`);
  await u.evaluate(`(() => { L.app.opts.toolbars.picture = 'auto'; L.app.updateToolbars(); })()`);
  /* one that comes in the ribbon look, which shows none of them, has its place when the look goes back */
  await u.esc(); await u.esc(); await pause(500);
  await u.evaluate(`VO.look.set('paper2016')`); await pause(600);
  await u.click(await cell(u, 't', 0, 1)); await pause(700);
  await u.evaluate(`VO.look.set('classic')`); await pause(800);
  const back = await bar();
  assert.deepEqual([back && back.name, back && back.x, back && back.y], ['Tables and Borders', here.x, here.y], 'back in the Classic look it stands where it stood for this table before');
  await u.evaluate(`(() => { delete L.app.opts.floatPos; L.app.saveOpts(); })()`);
  u.clean();
}));

test('No selection moves the slide: a table across the slide brings no task pane beside it, and a pane that came beside the slide with a new diagram stays when the diagram is no longer selected', () => lectern(async u => {
  await setup(u, "table('t', 48, 200)");
  await u.evaluate(`(() => { const t = L.ed.shape('t'); t.w = 864; t.tbl.cols = [288, 288, 288]; L.app.opts.paneFollows = true; L.app.saveOpts(); if (!L.panes.task.el.hidden) L.app.toggleTask(false); L.ed.render(); })()`); await pause(500);
  const view = () => u.evaluate(`(() => { const r = document.querySelector('.sl-edit').getBoundingClientRect(), p = L.panes.task.el; return [Math.round(r.left), Math.round(r.top), Math.round(r.width), p.hidden ? 'closed' : p.classList.contains('over') ? 'over the slide area' : 'beside it']; })()`);
  const before = await view();
  assert.equal(before[3], 'closed', 'setup: the task pane is closed');
  await u.click(await cell(u, 't', 0, 0)); await pause(700);
  assert.deepEqual([await view(), (await state(u)).editing], [before, 't'], 'a click into the table: no pane comes (it would lie over the table, or move the slide), and the slide is where it was');
  await u.click(await cell(u, 't', 1, 1)); await pause(300);
  assert.deepEqual(await u.evaluate('L.te.state.cell'), [1, 1], 'so the next click lands in the cell it was made on');
  await u.esc(); await u.esc(); await pause(500);
  /* a new diagram comes with its text pane, beside the slide where it would cover the diagram: that is the command's
     doing, and from then on no selection takes the pane away or brings it back */
  await u.evaluate(`void L.diagram.insert()`); await pause(900);
  const withPane = await view();
  assert.equal(withPane[3], 'beside it', 'setup: the IntelliArt pane came beside the slide');
  await u.esc(); await u.esc(); await pause(700);
  assert.deepEqual(await view(), withPane, 'nothing selected: the pane stays, and the slide with it');
  await u.click(await u.evaluate(`(() => { const b = L.ed.elOf('t').querySelector('td').getBoundingClientRect(); return { x: b.left + 20, y: b.top + b.height / 2 }; })()`)); await pause(700);   // (left of the diagram, which lies over the table's middle)
  assert.deepEqual([await view(), await u.evaluate('L.ed.sel.join()')], [withPane, 't'], 'nor does the table, selected, move it');
  await u.evaluate(`(() => { if (!L.panes.task.el.hidden) L.app.toggleTask(false); })()`);
  u.clean();
}));

test('Review: in Find, Enter finds the next one and the keyboard stays in the dialog; closed, the found text is selected', () => lectern(async u => {
  await setup(u, "box('a', 60, 90, 'Alpha and Bob'), box('b', 60, 200, 'Bob again, Bob')");
  const found = () => u.evaluate(`(() => { const s = L.te.active() ? L.te.currentSel() : null; return [L.te.state ? L.te.state.id : null, s && s.o0, s && s.o1, document.activeElement.id]; })()`);
  const texts = async () => [await text(u, 'a'), await text(u, 'b')];
  await u.key('f', { ctrl: true });
  await u.type('Bob');
  const hits = [];
  for (let i = 0; i < 4; i++) { await u.key('Enter'); hits.push(await found()); }
  assert.deepEqual(hits, [['a', 10, 13, 'fd-what'], ['b', 0, 3, 'fd-what'], ['b', 11, 14, 'fd-what'], ['a', 10, 13, 'fd-what']], 'each Enter shows the next one, round the slides');
  assert.deepEqual(await texts(), ['Alpha and Bob', 'Bob again, Bob'], 'the text on the slides is as it was');
  await u.type('by');
  assert.deepEqual([await u.evaluate(`document.querySelector('#fd-what').value`), ...await texts()], ['Bobby', 'Alpha and Bob', 'Bob again, Bob'], 'typing is for the dialog');
  await u.esc();
  assert.deepEqual([await u.evaluate('L.ui.dialogOpen()'), await u.evaluate('L.te.selectedText()')], [false, 'Bob']);
  await u.type('Rob');
  assert.deepEqual(await texts(), ['Alpha and Rob', 'Bob again, Bob'], 'with the dialog closed, typing replaces what was found');
  u.clean();
}));

test('Find reaches the speaker notes: Ctrl+F in the notes pane opens it, Enter marks each place there, and closed, typing replaces what was found', () => lectern(async u => {
  await setup(u, "box('a', 60, 90, 'Alpha and Bob')");
  await u.evaluate(`(() => { L.pres.slides[0].notes = 'Thank Bob.\\nAsk Bob about the budget.'; L.panes.notes.render(); L.hist.clear(); })()`);
  /* the text being edited on the slide, where the notes pane marks what was found, and who has the keyboard */
  const where = () => u.evaluate(`(() => { const m = L.panes.notes.shown && [...CSS.highlights.get('lectern-notes-mark')][0], f = document.activeElement;
    return [L.te.active() ? L.te.state.id : null, m ? m.startOffset : null, f.id || f.className]; })()`);
  await u.click(await u.el('.notes-in'));
  await u.key('Home', { ctrl: true });
  await u.key('f', { ctrl: true });
  assert.equal(await u.evaluate('L.ui.dialogOpen()'), true, 'Ctrl+F in the notes pane opens Find');
  await u.type('Bob');
  const hits = [];
  for (let i = 0; i < 4; i++) { await u.key('Enter'); hits.push(await where()); }
  assert.deepEqual(hits, [[null, 6, 'fd-what'], [null, 15, 'fd-what'], ['a', null, 'fd-what'], [null, 6, 'fd-what']], 'on from the caret in the notes, then the slide, and round again');
  await u.esc();
  assert.deepEqual(await u.evaluate(`(() => { const e = document.activeElement; return [e.className, e.value.slice(e.selectionStart, e.selectionEnd), !!L.panes.notes.shown]; })()`), ['notes-in', 'Bob', false], 'closed, the notes pane has the keyboard and the found text selected');
  await u.type('Ann');
  assert.equal(await u.evaluate('L.pres.slides[0].notes'), 'Thank Ann.\nAsk Bob about the budget.', 'typing replaces it');
  u.clean();
}));

test('Find from the notes pane closed on a place in a slide leaves that text selected; Replace starts with the place found in the notes, and its last message gives the keyboard back to the dialog', () => lectern(async u => {
  await setup(u, "box('a', 60, 90, 'Alpha and Bob')");
  await u.evaluate(`(() => { L.pres.slides[0].notes = 'Thank Bob.\\nAsk Bob about it.'; L.panes.notes.render(); L.hist.clear(); })()`);
  const notes = () => u.evaluate('L.pres.slides[0].notes');
  await u.click(await u.el('.notes-in'));
  await u.key('Home', { ctrl: true });
  await u.key('f', { ctrl: true });
  await u.type('Bob');
  for (let i = 0; i < 3; i++) await u.key('Enter');
  assert.equal((await state(u)).editing, 'a', 'setup: the third one is on the slide');
  await u.esc();
  assert.deepEqual(await u.evaluate(`[L.te.active() && L.te.state.id, L.te.selectedText(), L.ed.elOf('a').contains(document.activeElement)]`), ['a', 'Bob', true], 'closed, the text on the slide has the keyboard with what was found selected');
  await u.type('Rob');
  assert.equal(await text(u, 'a'), 'Alpha and Rob', 'typing replaces it');
  await u.esc(); await u.esc();
  /* Find, then its Replace button: the place found in the notes is the first one replaced */
  await u.click(await u.el('.notes-in'));
  await u.key('Home', { ctrl: true });
  await u.key('f', { ctrl: true });
  await u.type('Bob');
  await u.key('Enter');
  await u.key('p', { alt: true }); await pause(200);
  assert.equal(await u.evaluate(`document.querySelector('.dlg-ttl').textContent`), 'Replace');
  await u.key('Tab'); await u.type('Ann');
  await u.key('r', { alt: true });
  assert.equal(await notes(), 'Thank Ann.\nAsk Bob about it.', 'Replace takes the place Find had found');
  await u.key('r', { alt: true });
  assert.deepEqual([await notes(), await u.evaluate(`document.querySelectorAll('.dlg').length`)], ['Thank Ann.\nAsk Ann about it.', 2], 'the last one replaced, the message says nothing more was found');
  await u.key('Enter');
  /* the same in a slide's text, which had the keyboard while its word was replaced */
  await u.key('n', { alt: true }); await u.type('Rob');
  await u.key('r', { alt: true });
  await u.key('r', { alt: true });
  assert.deepEqual([await text(u, 'a'), await u.evaluate(`document.querySelectorAll('.dlg').length`)], ['Alpha and Ann', 2], 'the word on the slide replaced, and the message again');
  await u.key('Enter');
  assert.deepEqual(await u.evaluate(`[document.querySelectorAll('.dlg').length, !!document.activeElement.closest('.dlg')]`), [1, true], 'the message closed, the keyboard is in the Replace dialog again');
  await u.type('q');
  assert.deepEqual([await text(u, 'a'), await notes()], ['Alpha and Ann', 'Thank Ann.\nAsk Ann about it.'], 'typing is for the dialog');
  await u.esc();
  u.clean();
}));
