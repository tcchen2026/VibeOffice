import { after, before, test } from 'node:test';
import assert from 'node:assert/strict';
import { ensureServer, openPage } from '../../tools/ooxml/cdp.mjs';
import { ROWS } from '../lib/lines.mjs';

let page, stop;
before(async () => { stop = await ensureServer(); page = await openPage('quire', { persistence: false, automated: true }); });
after(async () => { try { await page?.close(); } finally { stop?.(); } });
async function run(fn) {
  const result = await page.evaluate('(' + fn.toString() + ')()');
  assert.deepEqual(page.errors, []);
  return result;
}

test('Table clipboard: a reverse selection and Select Row export only the selected cells in every format', async () => {
  const result = await run(() => {
    const { D, ed: E } = L, d = D.newDoc(), t = D.simpleTable(4, 4, 400);
    t.rows.forEach((r, i) => r.cells.forEach((c, j) => c.blocks[0].runs = [D.text('R' + i + 'C' + j)]));
    t.rows[0].cells[0].blocks[0].runs.push(D.item('fn', { id: '1' }));
    d.fn[1] = { kind: 'fn', id: '1', blocks: [D.para([D.text('Private')])] };
    d.main.blocks = [t, D.para()]; L.app.loadDoc(d, 'Roster');
    const pos = (r,c) => D.pos(t.rows[r].cells[c].blocks[0], 1);
    function copy() {
      const data = E.copyData(), grid = data.blocks[0];
      const html = new DOMParser().parseFromString(data.html, 'text/html');
      return [data.text, [...html.querySelectorAll('td')].map(td => td.textContent.trim()),
        grid.rows.length, grid.grid.length, JSON.stringify(data).includes('R0C0'), Object.keys(data.bodies.fn)];
    }
    E.setSel(pos(2,2), pos(1,1));
    const cells = copy();
    E.setSel(pos(1,1)); L.tables.select('row');
    return [cells, copy()];
  });
  assert.deepEqual(result, [
    ['R1C1\tR1C2\r\nR2C1\tR2C2', ['R1C1','R1C2','R2C1','R2C2'], 2, 2, false, []],
    ['R1C0\tR1C1\tR1C2\tR1C3', ['R1C0','R1C1','R1C2','R1C3'], 1, 4, false, []],
  ]);
});

test('Table clipboard: a selection crossing a table edge copies exactly the rows that Cut removes', async () => {
  const result = await run(() => {
    const { D, ed: E } = L, d = D.newDoc(), t = D.simpleTable(3, 2, 240);
    t.rows.forEach((r, i) => r.cells.forEach((c, j) => c.blocks[0].runs = [D.text('R' + i + 'C' + j)]));
    const before = D.para([D.text('Before')]), after = D.para([D.text('After')]);
    d.main.blocks = [before, t, after]; L.app.loadDoc(d, 'Contacts');
    const pos = c => D.pos(t.rows[1].cells[c].blocks[0], 2);
    function cut() {
      const data = E.copyData();
      const cells = data.blocks.find(b => b.t === 'tbl').rows.flatMap(r => r.cells.map(c => D.ptext(c.blocks[0])));
      E.edit('Cut', () => E.deleteSelection({ wholeTable: true }));
      const kept = D.ptext(t.rows[0].cells[0].blocks[0]);
      D.undo();
      return [cells, kept, data.text];
    }
    E.setSel(pos(1), D.pos(after, 2));
    const down = cut();
    E.setSel(pos(0), D.pos(before, 4));
    return [down, cut()];
  });
  assert.deepEqual(result, [
    [['R1C0','R1C1','R2C0','R2C1'], 'R0C0', 'R1C0\r\nR1C1\r\nR2C0\r\nR2C1\r\nAf'],
    [['R0C0','R0C1','R1C0','R1C1'], 'R2C0', 're\r\nR0C0\r\nR0C1\r\nR1C0\r\nR1C1'],
  ]);
});

test('Table clipboard: rich, HTML and text grids replace selected cells in one undoable edit', async () => {
  const result = await run(async () => {
    const { D, ed: E } = L, d = D.newDoc(), t = D.simpleTable(3, 3, 360);
    t.rows.forEach((row, r) => row.cells.forEach((cell, c) => cell.blocks[0].runs = [D.text('' + r + c)]));
    d.main.blocks = [t, D.para()]; L.app.loadDoc(d, 'Team');
    const select = () => E.setSel(D.pos(t.rows[1].cells[1].blocks[0], 0), D.pos(t.rows[2].cells[2].blocks[0], 1));
    const values = t => t.rows.map(row => row.cells.map(c => c.blocks.map(p => p.t === 'p' ? D.ptext(p) : p.t).join('/')));
    const html = '<table><tr><td><b>North</b></td><td>Amy</td></tr><tr><td>West</td><td>Dana</td></tr></table>';
    const blocks = await L.htmlio.htmlToBlocks(html);
    select(); E.pasteBlocks(blocks);
    const pasted = values(t), bold = t.rows[1].cells[1].blocks[0].runs[0]?.rPr.b;
    D.undo(); const undo = values(t); D.redo(); const redo = values(t);
    const saved = (await L.docx.read(new Uint8Array(await (await L.docx.write(d)).arrayBuffer()))).doc;
    select(); const own = E.copyData(); E.pasteText('A\tB\r\nC\tD\r\n');
    const text = values(t);
    select(); E.pasteBlocks(own.blocks, { bodies: own.bodies });
    return [pasted, bold, undo, redo, values(saved.main.blocks[0]), text, values(t)];
  });
  const orig = [['00','01','02'],['10','11','12'],['20','21','22']];
  const pasted = [orig[0],['10','North','Amy'],['20','West','Dana']];
  assert.deepEqual(result, [pasted,true,orig,pasted,pasted,[orig[0],['10','A','B'],['20','C','D']],pasted]);
});

test('Table clipboard: Paste reads the current system table instead of an older Quire copy', async () => {
  const result = await run(async () => {
    const { D, ed: E } = L, d = D.newDoc(), p = D.para([D.text('Old title')]), dest = D.para();
    d.main.blocks = [p,dest]; L.app.loadDoc(d, 'Paste');
    E.setSel(D.pos(p,0), D.pos(p,9)); E.clip = E.copyData(); E.setSel(D.pos(dest,0));
    const original = Object.getOwnPropertyDescriptor(navigator, 'clipboard');
    const html = '<table><tr><td>New</td><td>42</td></tr></table>';
    Object.defineProperty(navigator, 'clipboard', { configurable: true, value: {
      read: async () => [{ types: ['text/html','text/plain'], getType: async type => new Blob([type === 'text/html' ? html : 'New\t42'], { type }) }],
    } });
    try { await L.app.paste(); }
    finally { if (original) Object.defineProperty(navigator, 'clipboard', original); else delete navigator.clipboard; }
    return d.main.blocks.filter(b => b.t === 'tbl').map(b => b.rows[0].cells.map(c => D.ptext(c.blocks[0])));
  });
  assert.deepEqual(result, [['New','42']]);
});

test('Table clipboard: incompatible grids and a denied clipboard read leave the selection intact', async () => {
  const result = await run(async () => {
    const { D, ed: E } = L, d = D.newDoc(), t = D.simpleTable(2, 2, 300);
    t.rows[0].cells[0].blocks[0].runs = [D.text('Review')];
    d.main.blocks = [t, D.para()]; L.app.loadDoc(d, 'Review');
    E.setSel(D.pos(t.rows[0].cells[0].blocks[0], 0), D.pos(t.rows[1].cells[1].blocks[0], 0));
    E.clip = E.copyData();
    const before = JSON.stringify(t), original = Object.getOwnPropertyDescriptor(navigator, 'clipboard');
    const messages = [], msg = L.ui.msg;
    L.ui.msg = s => messages.push(s);
    Object.defineProperty(navigator, 'clipboard', { configurable: true, value: {
      read: async () => { throw new DOMException('Denied', 'NotAllowedError'); },
    } });
    try {
      E.pasteText('A\tB\nC');
      const src = D.simpleTable(2, 2, 300);
      src.rows[0].cells[0].tcPr.vMerge = 'restart'; src.rows[1].cells[0].tcPr.vMerge = 'continue';
      E.pasteBlocks([src]);
      await L.app.paste();
      return [JSON.stringify(t) === before, messages.length, E.cellSel?.cells.length, D.canUndo()];
    } finally {
      L.ui.msg = msg;
      if (original) Object.defineProperty(navigator, 'clipboard', original); else delete navigator.clipboard;
    }
  });
  assert.deepEqual(result, [true, 3, 4, false]);
});

test('pasting notes and comment threads clones their bodies and IDs in the same undo step, including Insert File', async () => {
  const rows = await run(async () => {
    const { D, ed: E } = L, rows = [];
    function documentWith(name) {
      const d = D.newDoc(), id = '2', item = (kind, id = '2') => D.item(kind, { id });
      for (const kind of ['fn', 'en']) d[kind][id] = { id, kind, blocks: [D.para([D.item(kind, { self: true, id }), D.text(name + kind, { b: true })])] };
      d.comments[2] = { id, kind: 'cmt', author: name, blocks: [D.para([D.text(name + ' comment')])] };
      d.comments[3] = { id: '3', kind: 'cmt', author: name, parent: id, blocks: [D.para([D.text(name + ' reply')])] };
      d.main.blocks = [D.para([item('cs'), item('cs', '3'), D.text(name), item('fn'), item('en'), item('ce', '3'), item('ce')])];
      return d;
    }
    for (const mode of ['same', 'cross', 'file']) {
      const src = documentWith('Source'), dst = mode === 'same' ? src : documentWith('Other');
      L.app.loadDoc(src, 'Source');
      const srcP = src.main.blocks[0]; E.setSel(D.pos(srcP, 0), D.pos(srcP, D.plen(srcP)));
      const payload = E.copyData();
      L.app.loadDoc(dst, 'Destination');
      const p = dst.main.blocks[0]; E.setSel(D.pos(p, D.plen(p)));
      if (mode === 'file') {
        const file = new File([await L.docx.write(src)], 'source.docx'), pick = L.pickFiles;
        L.pickFiles = async () => [file];
        try { await L.app.insertFileDialog(); } finally { L.pickFiles = pick; }
      } else E.pasteBlocks(payload.blocks, { bodies: payload.bodies });
      const again = (await L.docx.read(new Uint8Array(await (await L.docx.write(dst)).arrayBuffer()))).doc;
      const refs = kind => again.main.blocks.flatMap(b => b.runs.filter(it => it.t === kind).map(it => it.id));
      const fn = refs('fn'), en = refs('en'), threads = Object.values(again.comments);
      const last = (store, ids) => store[ids.at(-1)]?.blocks[0].runs.find(it => it.t === 'text');
      const undo = D.hist.undo.length;
      D.undo();
      rows.push([new Set(fn).size, new Set(en).size, last(again.fn, fn)?.text, last(again.en, en)?.rPr.b, threads.length,
        threads.filter(c => c.parent != null).map(c => again.comments[c.parent]?.author === c.author), undo,
        Object.keys(dst.fn).length, Object.keys(dst.en).length, Object.keys(dst.comments).length]);
    }
    return rows;
  });
  assert.deepEqual(rows, Array.from({ length: 3 }, () => [2, 2, 'Sourcefn', true, 4, [true, true], 1, 1, 1, 2]));
});

test('older clipboard payloads drop orphan markers with a notice and inserted footnotes skip retained separator IDs', async () => {
  const result = await run(() => {
    const { D, ed: E } = L, d = D.newDoc(), p = d.main.blocks[0], msg = [];
    d.keep = { notes: { fn: [{ id: '0' }, { id: '1' }] } };
    d.fn['2'] = { id: '2', kind: 'fn', blocks: [D.para([D.text('Different citation')])] };
    L.app.loadDoc(d, 'Report');
    const toast = L.ui.toast;
    try {
      L.ui.toast = text => msg.push(text);
      E.pasteBlocks([D.para([D.text('Citation'), D.item('fn', { id: '2' })])], { bodies: undefined });
      L.notes.insert('fn');
    } finally { L.ui.toast = toast; }
    return [p.runs.filter(it => it.t === 'fn').map(it => it.id), msg.length, Object.keys(d.fn)];
  });
  assert.deepEqual(result, [['3'], 1, ['2', '3']]);
});

test('Find, Highlight and Replace use revision visibility, keep hidden offsets and never edit a deletion', async () => {
  const result = await run(() => {
    const { D, find, ed: E, layout } = L, d = D.newDoc();
    const p = D.para([D.text('Mon'), D.text('day', { del: { author: 'A' } }), D.text(' week'), D.text('new', { ins: { author: 'A' } })]);
    d.main.blocks = [p]; L.app.loadDoc(d, 'Schedule');
    const hits = text => find.all({ text }, d.main).matches.map(m => [m.a.o, m.b.o]);
    layout.opts.markup = 'final'; layout.render();
    const final = [hits('Mon'), hits('day'), hits(' week'), find.highlightAll({ text: 'day' })];
    E.setSel(D.pos(p, 0)); const next = find.next({ text: ' week' }).a.o;
    layout.opts.markup = 'original'; const original = [hits('day'), hits('new')];
    layout.opts.markup = 'markup'; E.setSel(D.pos(p, 3), D.pos(p, 6));
    find.replaceOne({ text: 'day', replace: 'Tuesday' });
    const skipped = find.replaceAll({ text: 'day', replace: 'Tuesday' });
    layout.opts.markup = 'final';
    const changed = find.replaceAll({ text: 'Mon week', replace: 'Meeting' });
    layout.opts.markup = 'markup'; find.clearHighlight();
    return [final, next, original, skipped, changed, p.runs.map(it => [it.text, !!it.rPr.del])];
  });
  assert.deepEqual(result, [[[[0, 3]], [], [[6, 11]], 0], 6, [[[3, 6]], []], 0, 1, [['Meeting', false], ['day', true], ['new', false]]]);
});

test('Print Selection lays out just the selected table text and note, preserves page numbers and restores the editor', async () => {
  const result = await run(async () => {
    const { D, ed: E, layout: ly } = L, d = D.newDoc(), rows = [], table = D.simpleTable(2, 3, 480);
    const ps = table.rows.flatMap(r => r.cells.map(c => c.blocks[0]));
    ps.forEach((p, i) => { p.runs = [D.text('private' + i)]; });
    ps[1].runs = [D.text('prefixPUBLIC'), D.item('fn', { id: '2' }), D.text('deleted', { del: { author: 'A' } })];
    ps[2].runs = [D.item('fb', { fid: 'page', instr: ' PAGE ' }), D.item('fs', { fid: 'page' }), D.text('1'), D.item('fe', { fid: 'page' }), D.text('ENDsuffix')];
    d.fn[2] = { kind: 'fn', id: '2', blocks: [D.para([D.text('Cited source')])] };
    d.sect.pgNum = { start: 7 }; d.main.blocks = [D.para([D.text('Private pricing')]), table, D.para([D.text('Confidential')])];
    L.app.loadDoc(d, 'Excerpt'); ly.opts.markup = 'final'; ly.render();
    E.setSel(D.pos(ps[1], 6), D.pos(ps[2], 4));
    const build = L.app.buildPDF, save = L.saveFile, dialog = L.ui.printDialog;
    try {
      for (const mode of ['doc', 'markup']) {
        let done;
        const saved = new Promise(resolve => { done = resolve; });
        L.saveFile = async () => done();
        L.app.buildPDF = async () => {
          const pg = ly.pages[0], text = pg.el.textContent;
          rows.push([D.doc.main.blocks.map(b => b.t), pg.numVal, /private|prefix|suffix|Confidential/i.test(text), text.includes('PUBLIC'),
            text.includes('Cited source'), text.includes('deleted'), text.includes('END')]);
          return new Blob();
        };
        L.ui.printDialog = opts => { opts.what.querySelector('#pr-what').value = mode; opts.print({ range: 'selection' }); };
        L.dlg.print(); await saved;
        rows.at(-1).push(D.doc === d, E.sel.a.p === ps[1] && E.sel.f.p === ps[2], ly.opts.markup);
      }
    } finally { L.app.buildPDF = build; L.saveFile = save; L.ui.printDialog = dialog; }
    return rows;
  });
  assert.deepEqual(result, [false, true].map(markup => [['tbl'], 7, false, true, true, markup, true, true, true, 'final']));
});

test('merge labels and preview use successive included records, conditional rules, record numbers and empty trailing labels', async () => {
  const result = await run(() => {
    const { D, mailmerge: mm } = L, d = D.newDoc(); let number = 0;
    const field = instr => { const fid = String(++number); return [D.item('fb', { instr, fid }), D.item('fs', { fid }), D.text('cached'), D.item('fe', { fid })]; };
    const table = D.simpleTable(1, 2, 400);
    const left = table.rows[0].cells[0].blocks[0], right = table.rows[0].cells[1].blocks[0];
    left.runs = [...field('SKIPIF { MERGEFIELD Name } = "Skip"'), ...field('MERGEREC'), D.text(' '), ...field('MERGEFIELD Name')];
    right.runs = [...field('NEXTIF { MERGEFIELD Advance } = "yes"'), ...field('MERGESEQ'), D.text(' '), ...field('MERGEFIELD Name')];
    d.main.blocks = [table]; L.app.loadDoc(d, 'Labels'); mm.preview = false; mm.rec = 0; mm.type = 'labels';
    mm.data = { fields: ['Name', 'Advance'], rows: [['Ada','yes'],['Excluded','yes'],['Ben','yes'],['Skip','yes'],['Cia','yes'],['Dee','yes'],['Eve','no'],['Flo','yes']], included: new Set([0,2,3,4,5,6,7]) };
    mm.go(0); const preview = [D.plainText(left), D.plainText(right)];
    const read = doc => doc.main.blocks.filter(b => b.t === 'tbl').map(t => t.rows[0].cells.map(c => D.plainText(c.blocks[0])));
    const conditional = read(mm.buildMerged());
    right.runs[0].instr = 'NEXT'; const next = read(mm.buildMerged());
    mm.data = null; mm.preview = false;
    return [preview, conditional, next];
  });
  assert.deepEqual(result, [['1 Ada','2 Ben'], [['1 Ada','2 Ben'],['4 Cia','5 Dee'],['6 Eve','6 Eve'],['7 Flo',' ']],
    [['1 Ada','2 Ben'],['4 Cia','5 Dee'],['6 Eve','7 Flo']]]);
});

test('Word table formulas read percentage operands as fractions and numeric pictures print a literal percent sign', async () => {
  const result = await run(() => {
    const { D, tables: T } = L, d = D.newDoc(), t = D.simpleTable(2, 3, 440);
    const p = t.rows[1].cells[2].blocks[0];
    for (const [r, c, text] of [[0,0,'400%'],[1,0,'100'],[1,1,'20.00%']]) t.rows[r].cells[c].blocks[0].runs = [D.text(text)];
    d.main.blocks = [t]; L.app.loadDoc(d, 'Invoice');
    return [T.evalFormula('A2*B2', p), T.evalFormula('AVERAGE(A1)', p), T.parseNum('20.00%'),
      L.fields.evaluate('=50*40 \\# "0%"', D.pos(p,0)), T.formatNumber(-2, '0%;(0%)')];
  });
  assert.deepEqual(result, [20, 4, 20, '2000%', '(2%)']);
});

test('a copied comment that crosses the selection boundary has two anchors and one new Word reference', async () => {
  const result = await run(async () => {
    const D = L.D, d = D.newDoc(), E = L.ed;
    const p = D.para([D.text('A'), D.item('cs', { id: '0' }), D.text('BCD'), D.item('ce', { id: '0' }), D.text('E')]);
    d.comments[0] = { kind: 'cmt', id: '0', author: 'Editor', blocks: [D.para([D.text('Review')])] };
    d.main.blocks = [p]; L.app.loadDoc(d, 'Comments');
    for (const [a, b] of [[0, 2], [3, 5]]) {
      E.setSel(D.pos(p, a), D.pos(p, b));
      const data = E.copyData(); E.setSel(D.pos(p, D.plen(p)));
      E.pasteBlocks(data.blocks, { bodies: data.bodies });
    }
    const pkg = await L.opc.open(new Uint8Array(await (await L.docx.write(d)).arrayBuffer()));
    const xml = pkg.xml('word/document.xml');
    const ids = tag => Array.from(xml.getElementsByTagNameNS('*', tag), el => el.getAttribute('w:id')).sort();
    return [ids('commentRangeStart'), ids('commentRangeEnd'), ids('commentReference')];
  });
  assert.deepEqual(result, Array.from({ length: 3 }, () => ['0', '1', '2']));
});

test('a Word NEXTIF with a nested MERGEFIELD evaluates its current record rather than its cached result', async () => {
  const result = await run(async () => {
    const D = L.D, pkg = await L.zip.read(new Uint8Array(await (await L.docx.write(D.newDoc())).arrayBuffer()));
    const run = x => '<w:r>' + x + '</w:r>';
    const ch = type => run('<w:fldChar w:fldCharType="' + type + '"/>');
    const code = s => run('<w:instrText xml:space="preserve">' + s + '</w:instrText>');
    const field = (instr, cached) => ch('begin') + instr + ch('separate') + run('<w:t>' + cached + '</w:t>') + ch('end');
    const name = field(code(' MERGEFIELD Name '), 'cached');
    const conditional = field(code(' NEXTIF "') + field(code(' MERGEFIELD Advance '), 'wrong') + code('" = "yes" '), '');
    const entries = [];
    for (const part of new Set(pkg.values())) {
      let data = await part.bytes();
      if (part.name === 'word/document.xml') data = (await part.text()).replace(/<w:body>[\s\S]*?<w:sectPr/, '<w:body><w:p>' + name + conditional + run('<w:t>/</w:t>') + name + '</w:p><w:sectPr');
      entries.push({ name: part.name, data });
    }
    const doc = (await L.docx.read(new Uint8Array(await (await L.zip.write(entries)).arrayBuffer()))).doc;
    L.app.loadDoc(doc, 'Nested rule');
    const mm = L.mailmerge; mm.preview = false; mm.type = 'labels';
    mm.data = { fields: ['Name','Advance'], rows: [['Ada','yes'],['Ben','no'],['Cia','no']], included: new Set([0,1,2]) };
    mm.go(0);
    const preview = D.plainText(doc.main.blocks[0]), merged = mm.buildMerged().main.blocks.map(p => D.plainText(p));
    mm.data = null; mm.preview = false;
    return [preview, merged];
  });
  assert.deepEqual(result, ['Ada/Ben', ['Ada/Ben', 'Cia/Cia']]);
});

test('opening a damaged older paste gives each mark an editable note and a Word-safe save', async () => {
  const result = await run(async () => {
    const D = L.D, d = D.newDoc(), p = d.main.blocks[0], id = '2';
    for (const kind of ['fn','en']) {
      d[kind][id] = { kind, id, blocks: [D.para([D.item(kind, { id, self: true }), D.text(kind + ' body')])] };
      p.runs.push(D.text(' marker'), D.item(kind, { id }), D.item(kind, { id }));
    }
    const broken = await L.zip.read(new Uint8Array(await (await L.docx.write(d)).arrayBuffer())), entries = [];
    for (const part of new Set(broken.values())) {
      let data = await part.bytes();
      if (part.name === 'word/document.xml') data = (await part.text()).replace('</w:p>', '<w:r><w:footnoteReference w:id="99"/></w:r></w:p>');
      entries.push({ name: part.name, data });
    }
    const { doc, warnings } = await L.docx.read(new Uint8Array(await (await L.zip.write(entries)).arrayBuffer()));
    const saved = await L.opc.open(new Uint8Array(await (await L.docx.write(doc)).arrayBuffer()));
    const refs = kind => Array.from(saved.xml('word/document.xml').getElementsByTagNameNS('*', kind + 'Reference'), el => el.getAttribute('w:id'));
    return [refs('footnote'), refs('endnote'), Object.values(doc.fn).map(st => st.blocks[0].runs.at(-1).text), warnings.some(w => /footnote/i.test(w))];
  });
  assert.deepEqual(result, [['2','3'], ['2','3'], ['fn body','fn body'], true]);
});

test('deleting a note refreshes later references and note bodies, including on redo', async () => {
  const cases = await run(() => {
    const { D, ed, layout } = L, cases = [];
    for (const kind of ['fn', 'en']) for (const index of [0, 2]) {
      const d = D.newDoc();
      d.main.blocks = Array.from({ length: 5 }, (_, i) => {
        const id = String(i + 1);
        d[kind][id] = { kind, id, blocks: [D.para([D.item(kind, { id, self: true }), D.text(' Note ' + id)])] };
        return D.para([D.text('Text'), D.item(kind, { id })], { pageBreakBefore: i > 0 });
      });
      L.app.loadDoc(d, 'Notes');
      const pages = () => layout.pages.map(p => p.el.textContent);
      const initial = pages();
      ed.setSel(D.pos(d.main.blocks[index], 4));
      ed.del();
      const deleted = pages();
      D.undo();
      const undo = pages();
      D.redo();
      const redo = pages();
      layout.render();
      cases.push({ kind, index, initial, deleted, undo, redo, full: pages() });
    }
    return cases;
  });
  for (const { kind, index, initial, deleted, undo, redo, full } of cases) {
    const name = kind + ' on page ' + (index + 1);
    assert.ok(!full.join('').includes('Note ' + (index + 1)), name);
    assert.deepEqual(deleted, full, 'delete ' + name);
    assert.deepEqual(undo, initial, 'undo ' + name);
    assert.deepEqual(redo, full, 'redo ' + name);
  }
});

test('a page break ends its paragraph: a heading applied after it leaves the text before it alone', async () => {
  const body = () => L.D.doc.main.blocks.map(b => [b.pPr?.style || '', b.runs.map(r => r.text ?? r.t + ':' + r.type).join('|')]);
  const split = await run(`async () => {
    const { D, ed: E } = L, d = D.newDoc();
    d.main.blocks = [D.para([D.text('NoteNext')]), D.para([D.text('Tail')])]; L.app.loadDoc(d, 'Break');
    E.setSel(D.pos(d.main.blocks[0], 4)); E.enter('page');
    await new Promise(r => setTimeout(r, 500));
    return [(${body})(), D.doc.main.blocks.indexOf(E.sel.f.p), E.sel.f.o];
  }`);
  assert.deepEqual(split, [[['', 'Note|br:page'], ['', 'Next'], ['', 'Tail']], 1, 0], 'the caret starts the new paragraph');
  // On the page: the text after the break is the first line of page 2, where the note is on page 1.
  const { pages } = await page.evaluate(ROWS);
  assert.deepEqual(pages.map(rows => rows.map(r => r[4])), [['Note'], ['Next', 'Tail']]);
  assert.ok(Math.abs(pages[1][0][2] - pages[0][0][2]) < 1, `no empty line at the top of page 2 (${pages[0][0][2]} and ${pages[1][0][2]} pt)`);
  const styled = await run(`() => { L.ui.exec('styleH1'); return (${body})(); }`);
  assert.deepEqual(styled, [['', 'Note|br:page'], ['Heading1', 'Next'], ['', 'Tail']]);
  const undone = await run(`() => { L.ui.exec('undo'); L.ui.exec('undo'); return (${body})(); }`);
  assert.deepEqual(undone, [['', 'NoteNext'], ['', 'Tail']]);
});

test('STYLEREF can show the chapter number and title separately, also on later pages', async () => {
  const result = await run(() => {
    const { D, layout, fields } = L, d = D.newDoc();
    // The C# specification's appendix styles share one list. Its levels name their styles.
    const list = D.makeNumberAbs('upperLetter', '%1.'), id = D.addNum(d, list);
    for (const [i, style] of ['Heading1', 'Heading2'].entries()) {
      list.levels[i].pStyle = D.useStyle(d, style);
      d.styles[style].pPr.num = { id, lvl: 0 };
    }
    const chapter = (name, num) => D.para([D.text(name)], { style: 'Heading1', num, pageBreakBefore: true });
    d.main.blocks = [
      chapter('Statements', { id: D.addNum(d, D.makeNumberAbs('decimal', '%1.')), lvl: 0 }),
      D.para([D.text('Body')], { pageBreakBefore: true }), chapter('Documentation'),
      D.para([D.text('Tags')], { style: 'Heading2' }), chapter('Grammar'),
    ];
    L.app.loadDoc(d, 'Chapters');
    const title = 'STYLEREF "Heading 1"', number = title + '\\n \\* MERGEFORMAT';
    return layout.pages.map((page) => [
      layout.styleRefOnPage(page, number), layout.styleRefOnPage(page, title),
      fields.evaluate(number, D.pos(page.start.block, 0)),
    ]);
  });
  assert.deepEqual(result, [['1', 'Statements', '1'], ['1', 'Statements', '1'], ['A', 'Documentation', 'A'], ['B', 'Grammar', 'B']]);
});

test('a paragraph that leaves its list says nothing about numbering, unless its style numbers by itself', async () => {
  const result = await run(async () => {
    const { D, ed: E } = L, d = D.newDoc();
    d.main.blocks = [D.para([D.text('One')]), D.para([D.text('Two')]), D.para([D.text('Styled')], { style: 'ListBullet' })];
    L.app.loadDoc(d, 'List');
    const state = (p) => [!!L.lists.info(p), 'num' in p.pPr ? p.pPr.num.id : null];
    E.setSel(D.pos(d.main.blocks[0], 3));
    L.lists.toggle('bullet');
    E.enter();
    const item = E.sel.f.p, listed = state(item);
    E.enter();                       // Enter on the empty item ends the list
    const ended = [E.sel.f.p === item, ...state(item)];
    E.typeText('after'); E.enter();  // and the paragraphs typed after it are plain ones too
    const next = state(E.sel.f.p);
    E.setSel(D.pos(d.main.blocks[0], 0)); E.backspace();   // Backspace before the first item takes its bullet
    const first = state(d.main.blocks[0]);
    const styled = d.main.blocks.find((b) => b.pPr.style === 'ListBullet');
    const before = state(styled);
    E.setSel(D.pos(styled, 0)); E.backspace();              // in a style that numbers: "no list" has to be said
    const saved = await L.opc.open(new Uint8Array(await (await L.docx.write(d)).arrayBuffer()));
    const none = Array.from(saved.xml('word/document.xml').getElementsByTagNameNS(L.opc.NS.w, 'numId')).filter((n) => n.getAttributeNS(L.opc.NS.w, 'val') === '0').length;
    return { listed, ended, next, first, before, after: state(styled), none };
  });
  assert.deepEqual(result.listed, [true, result.listed[1]], 'setup: Enter in a bulleted paragraph makes the next item');
  assert.deepEqual([result.ended, result.next, result.first], [[true, false, null], [false, null], [false, null]], 'out of the list: no numbering of its own, nor on what is typed after it');
  assert.deepEqual([result.before, result.after], [[true, null], [false, '0']], 'a List Bullet paragraph is told "no list"');
  assert.equal(result.none, 1, 'and only that one is written with it');
});

test('Insert Chart arrives with OK as one step, and the datasheet changes a chart, also one that came from a file', async () => {
  const result = await run(async () => {
    const { D, ed: E } = L, d = D.newDoc();
    d.main.blocks = [D.para([D.text('Report')])]; L.app.loadDoc(d, 'Charts');
    E.setSel(D.pos(d.main.blocks[0], 6));
    const press = label => [...[...document.querySelectorAll('.dlg')].at(-1).querySelectorAll('button')].find(b => b.textContent === label).click();
    const set = (selector, value) => { const el = document.querySelector(selector); el.value = value; el.dispatchEvent(new Event('input')); };
    const chart = () => D.doc.main.blocks[0].runs.find(r => r.t === 'chart');
    const state = () => [D.doc.main.blocks[0].runs.length, D.histState().undo.length, !!D.doc.dirty];
    const tick = ms => new Promise(r => setTimeout(r, ms));
    L.app.insertChart(); press('Cancel');
    const cancelled = state();
    L.app.insertChart(); set('#chart-title', 'Sales'); press('OK');
    const inserted = [state(), chart().chart.title];
    await tick(120);   // the new chart is selected
    L.app.editChart(); set('#chart-title', 'Sales 2026'); set('.datasheet td input', '55'); press('OK');
    const edited = [state(), chart().chart.title, chart().chart.series[0].vals[0]];
    // Saved and opened again, the chart is one from a file: a change writes it from the model.
    const reopen = async () => (await L.docx.read(new Uint8Array(await (await L.docx.write(D.doc, {})).arrayBuffer()))).doc;
    L.app.loadDoc(await reopen(), 'Charts again'); await tick(500);
    const fromFile = [!!chart().src, chart().chart.title];
    L.app.selectItemAt(D.doc.main.blocks[0], 6); L.app.editChart(); set('#chart-title', 'Third'); press('OK');
    const saved = (await reopen()).main.blocks[0].runs.find(r => r.t === 'chart').chart;
    return { cancelled, inserted, edited, fromFile, rewritten: [!!chart().dirtyChart, saved.title, saved.series[0].vals[0], saved.kind] };
  });
  assert.deepEqual(result.cancelled, [1, 0, false], 'Cancel leaves the document and its history alone');
  assert.deepEqual(result.inserted, [[2, 1, true], 'Sales']);
  assert.deepEqual(result.edited, [[2, 2, true], 'Sales 2026', 55]);
  assert.deepEqual(result.fromFile, [true, 'Sales 2026']);
  assert.deepEqual(result.rewritten, [true, 'Third', 55, 'col']);
});

test('Scatter and bubble series retain independent X values through the datasheet and DOCX save', async () => {
  const result = await run(async () => {
    const { D, app } = L;
    const reopen = async d => (await L.docx.read(new Uint8Array(await (await L.docx.write(d)).arrayBuffer()))).doc;
    const read = d => d.main.blocks[0].runs.find(it => it.t === 'chart').chart;
    const edit = (selector, value) => {
      app.selectItemAt(D.doc.main.blocks[0], 0);
      app.editChart();
      const el = document.querySelector(selector);
      el.value = value; el.dispatchEvent(new Event('input'));
      [...document.querySelectorAll('.dlg button')].find(b => b.textContent === 'OK').click();
    };
    const out = [];
    for (const kind of ['scatter', 'bubble']) {
      const d = D.newDoc();
      const chart = { kind, cats: ['1', '2'], series: [
        { name: 'A', xs: [1, 2], vals: [60, 70], sizes: [3, 5] },
        { name: 'B', xs: [30, 40], vals: [80, 90], sizes: [7, 9] },
        { name: 'C', xs: [1, 2], vals: [45, 55], sizes: [4, 6] },
      ] };
      d.main.blocks = [D.para([{ t: 'chart', w: 360, h: 216, chart }])];
      app.loadDoc(await reopen(d), 'Points', { saved: true });
      edit('#chart-title', 'Results');
      const saved = read(await reopen(D.doc));
      edit('.datasheet tr:first-child input', '12');
      const updated = read(await reopen(D.doc));
      out.push([saved.title, saved.series.map(s => s.xs), saved.series.map(s => s.vals), updated.series.map(s => s.xs),
        updated.series.map(s => s.sizes || null)]);
    }
    return out;
  });
  const data = ['Results', [[1, 2], [30, 40], [1, 2]], [[60, 70], [80, 90], [45, 55]], [[12, 2], [30, 40], [12, 2]]];
  assert.deepEqual(result, [[...data, [null, null, null]], [...data, [[3, 5], [7, 9], [4, 6]]]]);
});

test('Undo and Redo back at the saved document leave nothing to save, also when typing went on while it was written', async () => {
  const result = await run(async () => {
    const { D, ed: E } = L, d = D.newDoc();
    d.main.blocks = [D.para([D.text('Report')])]; L.app.loadDoc(d, 'Flag', { saved: true });
    E.setSel(D.pos(d.main.blocks[0], 6));
    const save = L.saveFile, flags = [], step = fn => { fn(); flags.push(!!D.doc.dirty); }, undo = () => L.ui.exec('undo'), redo = () => L.ui.exec('redo');
    try {
      L.saveFile = async () => 'saved';
      step(() => E.typeText('a')); step(undo); step(redo);
      await L.app.exportAs('docx', 'Flag'); step(() => {});
      step(() => E.typeText('b')); step(undo); step(undo); step(redo); redo();
      L.saveFile = async () => { E.typeText('c'); return 'saved'; };
      await L.app.exportAs('docx', 'Flag'); step(() => {}); step(undo);
      return [flags, L.D.ptext(D.doc.main.blocks[0])];
    } finally { L.saveFile = save; }
  });
  assert.deepEqual(result, [[true, false, true, false, true, false, true, false, true, false], 'Reportab']);
});
