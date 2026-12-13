// Dispatch every registered command in disposable CDP tabs. Exercise the actual dialogs and
// their close buttons, with the operating system boundaries (clipboard, files, windows) stubbed.
//   node --test tests/commands.test.mjs
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { ensureChromium, pause } from './lib/input.mjs';
import { ensureServer, openPage } from '../tools/ooxml/cdp.mjs';

function isolate() {
  for (const name of ['localStorage', 'sessionStorage']) {
    const data = new Map();
    Object.defineProperty(window, name, { value: {
      getItem: k => data.get(k) ?? null, setItem: (k, v) => data.set(k, String(v)),
      removeItem: k => data.delete(k), clear: () => data.clear(), key: i => [...data.keys()][i], get length() { return data.size; },
    } });
  }
  window.print = window.close = window.open = () => null;
  Object.defineProperty(navigator, 'clipboard', { value: {
    read: async () => [], readText: async () => '', write: async () => {}, writeText: async () => {},
  } });
  document.addEventListener('click', e => {
    if (e.target.closest('a[href], input[type=file]')) e.preventDefault();
  }, true);
}

function setup() {
  VO.exit = VO.opened = VO.saved = VO.go = async () => {};
  L.saveFile = async () => 'declined';
  L.pickFiles = async () => [];
  const dialog = L.ui.dialog;
  window.openedDialogs = [];
  L.ui.dialog = options => {
    const handle = dialog(options);
    if (!handle.el.isConnected) throw new Error('Dialog did not open: ' + options.title);
    openedDialogs.push(options.title);
    return handle;
  };
}

// A command can be disabled in a blank document. Retry in a document with a selection,
// a table or a drawing. Never force a disabled command's handler past its preconditions.
function prepare(app, id) {
  const { ui, ed: E, app: A, model: M, D } = L;
  if (ui.enabled(id)) return;
  if (id === 'versions') {
    VO.host = { ...VO.host, kind: 'desktop', file: { bound: true }, versions: async () => [{ id: 'sample', time: 0, size: 100 }] };
    return;
  }
  if (app === 'quire') {
    if (id === 'pasteHyperlink') { E.clip = { text: 'https://example.org/' }; return; }
    if (id === 'footnotes') { ui.exec('insertFootnoteNow'); return; }
    if (id === 'editField') { ui.exec('insertPageField'); return; }
    if (id === 'hfLinkPrev') {
      A.insertSectionBreak('nextPage');
      A.editHeaderFooter('hdr', 1);
      return;
    }
    if (id === 'ungroupObj' || id === 'regroupObj') {
      const p = E.caret().p;
      const group = { t: 'group', w: 90, h: 60, kids: [0, 40].map(x => ({ ...L.drawing.newShape('rect', 30, 30), x, y: 0 })) };
      L.drawing.setWrap(group, 'square');
      E.insertItem(group);
      const o = p.runs.indexOf(group);
      E.selectObject({ p, o, it: group, float: true, el: L.layout.root });
      if (id === 'regroupObj') {
        A.ungroup();
        E.selectObject({ p, o, it: D.itemAfter(p, o), float: true, el: L.layout.root });
      }
      return;
    }
    if (/^(?:colLeft|colRight|rowAbove|rowBelow|insertCells|delete(Table|Cols|Rows|Cells)|select(Table|Col|Row|Cell)|mergeCells|splitCells|splitTable|tableAutoFormat|autofit|fixedWidth|distRows|distCols|headingRows|tableToText|autoSum|tableProps|cell)/.test(id)) {
      if (!L.tables.inTable()) L.tables.insert(3, 3);
    } else if (id.startsWith('mm')) {
      L.mailmerge.data = { name: 'Test', fields: ['First Name'], rows: [['Example']], included: new Set([0]) };
      L.mailmerge.rec = 0;
    } else if (/^hf/.test(id)) {
      if (!L.layout.hfEdit) ui.exec('headerFooter');
    } else if (/^(?:pic|wordart|fillColor|lineColor|formatObject|bring|send|nudge|flip|rotate|setDefaults|shapeText|editObject)/.test(id)) {
      const p = E.caret().p, item = L.drawing.newShape('rect', 60, 40);
      if (id.startsWith('pic')) { item.t = 'img'; item.media = L.media.add(new Blob(['<svg xmlns="http://www.w3.org/2000/svg" width="60" height="40"/>'], { type: 'image/svg+xml' })); }
      L.drawing.setWrap(item, 'square');
      if (id.startsWith('wordart') || id === 'editObject') item.wordart = { text: 'Example', font: 'Arial', size: 20 };
      E.insertItem(item);
      const o = p.runs.indexOf(item);
      if (o >= 0) E.selectObject({ p, o, it: item, el: L.layout.root, float: true });
    } else {
      if (/^(expand|collapse|olFirstLine|olFormatting)$/.test(id)) { A.setView('outline'); return; }
      if (id === 'deleteAllComments') { ui.exec('insertComment'); return; }
      if (id === 'pasteFormat') { ui.exec('copyFormat'); return; }
      if (id === 'restartNumbering' || id === 'continueNumbering') { ui.exec('numbering'); return; }
      E.typeText('Example');
      const p = E.caret().p;
      E.setSel(D.pos(p, 0), D.pos(p, D.plen(p)));
    }
  } else if (app === 'lectern') {
    if (id === 'undo') { L.hist.push('Example'); L.pres.title = 'Example'; return; }
    if (/TitleMaster$/.test(id)) { A.setView('master'); return; }
    const slide = E.slide();
    if (/^diagram/.test(id)) { L.diagram.insert(); return; }
    if (/^(?:row|col|deleteRows|deleteCols|mergeCells|splitCell|cell|distRows|distCols|selectTable|tableBorders)/.test(id)) {
      A.insertTable(3, 3);
      if (id === 'mergeCells') E.cellSel = { r0: 0, c0: 0, r1: 0, c1: 1 };
      return;
    }
    let shape = M.newTextBox(L.pres, slide, 20, 20, 120, 50, true);
    shape.tx.ps = [L.txt.para('Example')];
    if (id.startsWith('pic')) {
      const media = L.media.add(new Blob(['<svg xmlns="http://www.w3.org/2000/svg" width="60" height="40"/>'], { type: 'image/svg+xml' }));
      shape = M.newImage(slide, media, 20, 20, 60, 40);
    }
    if (/^(wordart|wa[A-Z])/.test(id)) Object.assign(shape, { type: 'wordart', wa: { ...L.dlg.WA_STYLES[0], text: 'Example', style: 0 } });
    if (id === 'editChart') Object.assign(shape, { type: 'chart', chart: L.chart.sample() });
    if (id === 'setDefaults') shape = M.newShape(L.pres, slide, 'rect', 10, 10, 80, 40);
    if (id === 'removeHyperlink') shape.link = { url: '#slide' };
    const selected = [shape];
    if (/^(group|align[LRCTMB]$|dist[HV]$)/.test(id)) {
      for (const x of [160, 300]) selected.push(M.newShape(L.pres, slide, 'rect', x, 20, 80, 40));
    }
    slide.shapes.push(...selected);
    E.render();
    E.select(selected.map(s => s.id));
    if (id.startsWith('paste')) ui.exec('copy');
  } else {
    if (id.startsWith('paste')) ui.exec('copy');
    if (id === 'clearPrintArea') ui.exec('setPrintArea');
    const g = L.grid, sh = g.sheet(), { r, c } = g.sel();
    if (id === 'fillAcross') {
      if (g.wb.sheets.length < 2) g.wb.addSheet();
      A.toggleSheetSel(g.wb.active ? 0 : 1);
    }
    if (id === 'undo') L.ops.tx(g.wb, 'Example', () => L.ops.enter(sh, r, c, 'Example'));
    if (id === 'links') g.wb.externalLinks = [{ relTarget: 'Source.xlsx' }];
    if (id === 'showHideComment') sh.comments.set(M.key(r, c), { author: 'Tester', text: 'Example' });
    if (id === 'removeHyperlink') sh.links.push({ ref: { r1: r, c1: c, r2: r, c2: c }, target: 'Source.xlsx' });
    if (id === 'formatObject') L.drawing.insertShape('rect', { x: 150, y: 125, w: 80, h: 50 });
    if (id === 'sheetUnhide') g.wb.addSheet().state = 'hidden';
    if (id === 'showAll') sh.autoFilter = { ref: { r1: r, c1: c, r2: r + 1, c2: c }, cols: [{ col: 0, blank: true }] };
    if (id === 'totalRow' || id === 'convertToRange')
      L.dlg.makeTable(sh, { r1: r, c1: c, r2: r + 3, c2: c + 1 }, true, 'TableStyleMedium2');
  }
}

async function exercise(page, app, id) {
  const { evaluate, send } = page;
  await evaluate(`(() => {
    const id = ${JSON.stringify(id)};
    (${prepare})('${app}', id);
    window.wasEnabled = L.ui.enabled(id);
    window.finished = false;
    window.failure = '';
    Promise.resolve(L.ui.exec(id)).catch(e => { window.failure = String(e.stack || e); }).finally(() => { window.finished = true; });
  })()`);
  for (let turn = 0; turn < 50; turn++) {
    await pause(turn ? 100 : 60);
    const state = await evaluate(`(() => {
      if (failure) throw new Error(failure);
      const x = [...document.querySelectorAll('.dlg-overlay .dlg-x')].at(-1);
      if (x) { x.click(); return 'closing'; }
      if (L.ui.dialogOpen() || L.ui.menuOpen() || document.querySelector('.pp-overlay,.af-list,.cmt-edit,.draw-overlay')) return 'escape';
      return finished ? 'done' : 'waiting';
    })()`);
    if (state === 'done') break;
    if (turn === 49) throw new Error('Command did not finish: ' + state);
    if (state === 'escape') {
      for (const type of ['keyDown', 'keyUp']) await send('Input.dispatchKeyEvent', { type, key: 'Escape', code: 'Escape', windowsVirtualKeyCode: 27 });
    }
  }
  return evaluate('({ enabled: wasEnabled, dialogs: openedDialogs.splice(0) })');
}

for (const app of ['quire', 'ledger', 'lectern']) test(app + ' commands open and close without browser errors', async t => {
  await ensureChromium();
  const stop = await ensureServer(), disabled = [], failures = [], dialogs = new Set();
  let page;
  async function fresh() {
    await page?.close();
    page = await openPage(app, { persistence: false, automated: true, init: '(' + isolate + ')()' });
    await page.send('Page.setDownloadBehavior', { behavior: 'deny' });
    await page.evaluate('(' + setup + ')()');
  }
  try {
    await fresh();
    const ids = await page.evaluate('Object.keys(L.ui.cmds)');
    assert.ok(ids.length > 100);
    for (const [i, id] of ids.entries()) {
      if (app === 'quire' && /^(?:textToTable|editField|footnotes|hfLinkPrev|ungroupObj|regroupObj)$/.test(id)) await fresh();
      if (process.env.V) console.error(app, i, id);
      try {
        const state = await exercise(page, app, id);
        if (!state.enabled) disabled.push(id);
        for (const name of state.dialogs) dialogs.add(name);
        const errors = [...page.errors, ...page.requests, ...page.windows, ...page.navigations];
        if (errors.length) throw new Error(errors.join(' / '));
      } catch (e) {
        failures.push(id + ': ' + e.message.slice(0, 300));
        await fresh();
        continue;
      }
      if (i % 25 === 24 || /^(?:close|exitApp|versions|new|newBlank|printPreview|fullScreen|showFromStart|showFromCurrent|viewReading|viewOutline|viewMaster|slideMaster|notesMaster|handoutMaster)$/.test(id)) await fresh();
    }
    t.diagnostic(ids.length + ' commands, ' + dialogs.size + ' dialog titles, disabled: ' + disabled.join(' '));
    // These placeholders are explicitly registered with enabled: () => false.
    const placeholders = { quire: ['links', 'newWindow', 'arrangeAll', 'groupObj'], ledger: [], lectern: ['editPoints'] };
    assert.deepEqual(disabled.filter(id => !placeholders[app].includes(id)), [], 'missing command setup');
    assert.ok(dialogs.size >= 30, 'dialogs were exercised');
    assert.deepEqual(failures, []);
  } finally { await page?.close(); stop(); }
});
