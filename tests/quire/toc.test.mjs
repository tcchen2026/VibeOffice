// A generated result is enclosed by three zero-width runs. A character offset
// cannot distinguish those runs from one another or from a nested page field.
import { after, before, test } from 'node:test';
import assert from 'node:assert/strict';
import { ensureServer, openPage } from '../../tools/ooxml/cdp.mjs';

let page, stop;
before(async () => {
  stop = await ensureServer();
  page = await openPage('quire', { persistence: false, automated: true });
});
after(async () => { try { await page?.close(); } finally { stop?.(); } });

async function run(fn) {
  const result = await page.evaluate(`(${fn})(${helpers})`);
  assert.deepEqual(page.errors, []);
  return result;
}

function helpers() {
  const { D, fields, ed } = L;
  const load = d => L.app.loadDoc(d, 'Report', { saved: true });
  const reopen = async () => {
    const bytes = new Uint8Array(await (await L.docx.write(D.doc)).arrayBuffer());
    load((await L.docx.read(bytes)).doc);
  };
  const heading = (title, props) => D.para([D.text(title)], { style: 'Heading1', ...props });
  const field = (instr, text) => {
    const fid = D.newFid();
    return [D.item('fb', { fid, instr }), D.item('fs', { fid }), D.text(text), D.item('fe', { fid })];
  };
  const update = (p, offset = 1) => { ed.setSel(D.pos(p, offset)); fields.updateSelection(); };
  const contents = () => {
    const stack = [], lines = [], targets = [];
    let tables = 0;
    for (const p of D.doc.main.paras) {
      let line = '';
      for (const r of p.runs) {
        if (r.t === 'fb') {
          const f = fields.parse(r.instr);
          if (f.type === 'TOC') tables++;
          if (f.type === 'PAGEREF') {
            if (stack.at(-1)?.type !== 'TOC' || !stack.at(-1).sep) throw Error('Page field outside the TOC result');
            targets.push(f.args[0]);
          }
          stack.push({ type: f.type, fid: r.fid });
        } else if (r.t === 'fs') {
          if (stack.at(-1)?.fid !== r.fid || stack.at(-1).sep) throw Error('Unmatched field separator');
          stack.at(-1).sep = true;
        } else if (r.t === 'fe') {
          if (stack.pop()?.fid !== r.fid) throw Error('Unmatched field end');
        } else if (stack[0]?.type === 'TOC' && stack[0].sep) line += r.t === 'tab' ? '\t' : r.text || '';
      }
      if (line) lines.push(line);
    }
    if (stack.length) throw Error('Missing field end');
    return { tables, lines, targets };
  };
  return { load, reopen, heading, field, update, contents };
}

test('F9 replaces only the TOC result and keeps the separate end paragraph, section and bookmarks', async () => {
  const state = await run(async helpers => {
    const { D, ed } = L, d = D.newDoc(), { load, heading, field, update, contents, reopen } = helpers();
    const [start, sep, , end] = field(' TOC \\o "1-2" \\h ', '');
    const row = (s, name) => D.para([D.text(s), D.item('tab'), ...field(' PAGEREF ' + name + ' \\h ', '99')], { style: 'TOC1' });
    const first = row('Old A', '_TocA'), second = row('Old B', '_TocB');
    first.runs.splice(1, 0, D.item('bs', { id: '13', name: '_GoBack' }), D.item('be', { id: '13' }));
    first.runs.unshift(D.item('bs', { id: '10', name: 'Contents' }), start, sep);
    const tail = D.para([end, D.item('be', { id: '10' })]);
    tail.sect = Object.assign(D.defaultSect(), { type: 'oddPage' });
    const bookmark = (s, i) => {
      const p = heading(s);
      p.runs.unshift(D.item('bs', { id: i, name: '_Toc' + s }));
      p.runs.push(D.item('be', { id: i }));
      return p;
    };
    d.main.blocks = [first, second, tail, bookmark('A', '11'), bookmark('B', '12'), D.para([D.text('Body')])];
    d.sect.pgNum = { start: 7 };
    load(d); await reopen();
    const initial = contents();
    const para = D.doc.main.blocks[4];
    ed.setSel(D.pos(para, 1)); ed.typeText(' revised');
    const paginate = L.layout.paginate;
    let passes = 0;
    L.layout.paginate = (...args) => { passes++; return paginate(...args); };
    try { update(D.doc.main.blocks[1]); } finally { L.layout.paginate = paginate; }
    const edited = contents(), valid = D.doc.main.paras.includes(ed.caret().p);
    D.undo(); const undo = contents();
    D.redo(); const redo = contents();
    update(D.doc.main.blocks[0]); const twice = contents();
    await reopen();
    const blocks = D.doc.main.blocks, marks = L.fields.bookmarks(), bm = marks.get('Contents'), caret = marks.get('_GoBack');
    return { initial, edited, valid, passes, undo, redo, twice, saved: contents(), body: D.plainText(blocks.at(-1)),
      section: blocks[2].sect?.type, bounds: [blocks.indexOf(bm?.p), blocks.indexOf(bm?.endP)],
      bookmark: [blocks.indexOf(caret?.p), blocks.indexOf(caret?.endP)] };
  });
  assert.deepEqual(state.initial.lines, ['Old A\t99', 'Old B\t99']);
  assert.deepEqual(state.edited, { tables: 1, lines: ['A\t7', 'B revised\t7'], targets: ['_TocA', '_TocB'] });
  assert.equal(state.valid, true);
  assert.equal(state.passes, 1, 'when the headings did not move the first layout is final');
  assert.deepEqual(state.undo, state.initial);
  for (const step of ['redo', 'twice', 'saved']) assert.deepEqual(state[step], state.edited, step);
  assert.equal(state.section, 'oddPage');
  assert.deepEqual(state.bounds, [0, 2]);
  assert.deepEqual(state.bookmark, [0, 0]);
  assert.equal(state.body, 'Body');
});

test('a newly inserted TOC owns its entries as it grows and shrinks, including the one-entry case', async () => {
  const states = await run(async helpers => {
    const { D, fields, ed } = L, { load, reopen, heading, contents } = helpers();
    const d = D.newDoc(), states = [];
    d.main.blocks = [D.para(), heading('First'), D.para([D.text('Second')]), D.para([D.text('Third')])];
    load(d);
    ed.setSel(D.pos(d.main.blocks[0], 0));
    fields.insertGenerated('TOC \\o "1-3" \\h');
    states.push(contents());
    await reopen();
    const headings = D.doc.main.blocks.slice(-3);
    const count = n => {
      D.tx('Change headings', () => headings.forEach((p, i) => { D.touch(p).pPr.style = i < n ? 'Heading1' : 'Normal'; }));
      L.ui.exec('updateTOC');
      states.push(contents());
    };
    count(1); count(3);
    await reopen(); states.push(contents());
    ed.setSel(D.pos(D.doc.main.blocks[1], 1));
    // Updating a table from the ribbon must leave the caret in the document.
    D.tx('Change headings', () => { for (const p of D.doc.main.blocks.slice(-2)) D.touch(p).pPr.style = 'Normal'; });
    L.ui.exec('updateTOC'); states.push(contents());
    if (!D.doc.main.paras.includes(ed.caret().p)) throw Error('Caret left in a discarded entry');
    await reopen(); states.push(contents());
    return states;
  });
  const one = ['First\t1'], all = [...one, 'Second\t1', 'Third\t1'];
  assert.deepEqual(states.map(s => s.lines), [one, one, all, all, one, one]);
  for (const state of states) {
    assert.equal(state.tables, 1);
    assert.equal(new Set(state.targets).size, state.lines.length);
  }
});

test('updating a TOC with no matching sources leaves its cached result and unrelated fields intact', async () => {
  const result = await run(async helpers => {
    const { D } = L, { load, field, update, reopen } = helpers(), d = D.newDoc();
    const [start, sep, , end] = field(' TOC \\t "Special,1" ', '');
    d.main.blocks = [
      D.para([start, sep, D.text('Cached heading'), D.item('tab'), ...field('PAGEREF _Toc123', '4')]),
      D.para([end, D.text('After'), ...field('PAGEREF Other', '8')]),
    ];
    load(d);
    update(d.main.blocks[0]);
    await reopen();
    return D.doc.main.paras.map(p => [D.plainText(p), p.runs.filter(r => r.t === 'fb').map(r => D.fieldType(r.instr))]);
  });
  assert.deepEqual(result, [['Cached heading\t4', ['TOC', 'PAGEREF']], ['After8', ['PAGEREF']]]);
});

test('refreshing a numbered TOC keeps chapter labels, style levels and the inline ending', async () => {
  const result = await run(async helpers => {
    const { D, ed } = L, { load, heading, field, contents, reopen } = helpers(), d = D.newDoc();
    const [begin, sep, , end] = field(' TOC \\o "1-2" ', '');
    const list = D.makeNumberAbs('decimal', '%1.');
    list.levels[0].suff = 'space';
    const num = { id: D.addNum(d, list), lvl: 0 };
    d.main.blocks = [
      D.para([D.text('Overview '), begin, sep, D.text('Old A')]),
      D.para([D.text('Old B'), end, D.text(' (draft)')]),
      D.para([D.text('Not a heading style')], { outline: 0 }),
      heading('Opening', { num }), heading('Budget', { num, pageBreakBefore: true }),
    ];
    load(d);
    ed.setSel(D.pos(d.main.blocks[1], 2));
    L.fields.updateSelection();
    await reopen();
    const first = D.doc.main.blocks[0], second = D.doc.main.blocks[1];
    return [D.plainText(first), D.plainText(second), contents().lines];
  });
  assert.deepEqual(result, ['Overview 1. Opening\t1', '2. Budget\t2 (draft)', ['1. Opening\t1', '2. Budget\t2']]);
});

test('a whole-document field update leaves nested page fields alone in a locked or unresolvable TOC', async () => {
  const result = await run(async helpers => {
    const { D, fields, ed } = L, { load, field, reopen, heading } = helpers(), d = D.newDoc();
    const table = lock => {
      const [start, separator, , end] = field(lock ? 'TOC \\o "1-2"' : 'TOC \\t "Missing,1"', '');
      if (lock) start.lock = true;
      return D.para([start, separator, D.text('Cached'), D.item('tab'), ...field('PAGEREF Missing', '8'), end]);
    };
    d.main.blocks = [table(true), table(false), heading('Report'), D.para(field('QUOTE "Done"', 'Old'))];
    load(d);
    ed.selectAll(); fields.updateSelection();
    await reopen();
    return D.doc.main.blocks.map(p => D.plainText(p));
  });
  assert.deepEqual(result, ['Cached\t8', 'Cached\t8', 'Report', 'Done']);
});

test('a long new TOC shows the final page numbers immediately and undoes in one step', async () => {
  const result = await run(async helpers => {
    const { D, fields, layout, ed } = L, { load, heading } = helpers(), d = D.newDoc();
    const heads = Array.from({ length: 100 }, (_, i) => {
      const p = heading('Chapter ' + i), id = String(i);
      p.runs.unshift(D.item('bs', { id, name: '_Toc' + id })); p.runs.push(D.item('be', { id }));
      return p;
    });
    d.main.blocks.push(...heads);
    load(d);
    ed.setSel(D.pos(d.main.blocks[0], 0));
    fields.insertGenerated('TOC \\o "1-3" \\h');
    const rows = d.main.blocks.slice(0, heads.length), wrong = [];
    for (const [i, row] of rows.entries()) {
      const pg = layout.pages[layout.pageOf(D.pos(heads[i], 0))];
      const text = layout.frags(row.id).map(f => f.textContent).join('').replaceAll('\u200b', '').trim();
      if (!text.endsWith(String(pg.numVal)) || !D.plainText(row).endsWith('\t' + pg.numVal)) wrong.push(i);
    }
    D.undo();
    return [wrong, d.main.blocks.length, D.plainText(d.main.blocks[0])];
  });
  assert.deepEqual(result, [[], 101, '']);
});

test('a table with chapter sequences keeps its nested fields when Quire cannot rebuild their numbering', async () => {
  const result = await run(async helpers => {
    const { D, fields, ed } = L, { load, field, heading, reopen } = helpers(), d = D.newDoc();
    const [start, separator, , end] = field('TOC \\o "1-3" \\s chapter \\d "-"', '');
    d.main.blocks = [
      D.para([start, separator, D.text('Budget'), D.item('tab'), ...field('SEQ chapter _Toc123', '6'),
        D.text('-'), ...field('PAGEREF _Toc123', '9'), end]),
      heading('Budget'),
    ];
    load(d); ed.selectAll(); fields.updateSelection();
    const dirty = d.dirty;
    await reopen();
    const p = D.doc.main.blocks[0];
    return [dirty, D.plainText(p), p.runs.filter(r => r.t === 'fb').map(r => D.fieldType(r.instr))];
  });
  assert.deepEqual(result, [false, 'Budget\t6-9', ['TOC', 'SEQ', 'PAGEREF']]);
});

test('an existing note inside the result cannot be deleted by a text-only TOC rebuild', async () => {
  const result = await run(async helpers => {
    const { D } = L, { load, field, update, heading, reopen } = helpers(), d = D.newDoc();
    const [start, sep, label, end] = field('TOC \\o "1-3"', 'Contents with a note');
    const id = '1';
    d.fn[id] = { kind: 'fn', id, blocks: [D.para([D.item('fn', { id, self: true }), D.text('Details')])] };
    d.main.blocks = [D.para([start, sep, label, D.item('fn', { id }), end]), heading('Title')];
    load(d);
    update(d.main.blocks[0]);
    const changed = d.dirty;
    await reopen();
    const ref = D.doc.main.blocks[0].runs.find(it => it.t === 'fn');
    return [changed, D.plainText(D.doc.main.blocks[0]), ref && D.plainText(D.doc.fn[ref.id].blocks[0])];
  });
  assert.deepEqual(result, [false, 'Contents with a note', 'Details']);
});

test('F9 does not accept or discard a pending deletion in a TOC result', async () => {
  const result = await run(async helpers => {
    const { D } = L, { load, field, update, heading, reopen } = helpers(), d = D.newDoc();
    const [start, sep, text, end] = field('TOC \\o "1-2"', 'Removed heading');
    text.rPr.del = { author: 'Reviewer', date: '2026-12-01T12:00:00Z', id: '9' };
    d.main.blocks = [D.para([start, sep, text]), D.para([D.text('Heading'), end]), heading('Heading')];
    load(d); await reopen();
    update(D.doc.main.blocks[1]);
    const dirty = D.doc.dirty;
    await reopen();
    const removed = D.doc.main.blocks[0].runs.find(it => it.rPr?.del);
    return [dirty, removed?.text, removed?.rPr.del.author];
  });
  assert.deepEqual(result, [false, 'Removed heading', 'Reviewer']);
});

test('the caret and a bookmark follow the same entry when earlier headings are added', async () => {
  const result = await run(async helpers => {
    const { D, ed, fields } = L, { load, heading, contents, reopen } = helpers();
    const d = D.newDoc();
    d.main.blocks.push(heading('Overview'), D.para([D.text('New topic')]), heading('Costs'));
    load(d);
    ed.setSel(D.pos(d.main.blocks[0], 0));
    fields.insertGenerated('TOC \\o "1-3"');
    const entry = d.main.blocks[1], source = d.main.blocks.at(-2);
    D.tx('Add heading', () => {
      D.touch(source).pPr.style = 'Heading1';
      fields.addBookmark('ReadingHere', D.pos(entry, 0), D.pos(entry, 5));
    });
    ed.setSel(D.pos(entry, 2));
    fields.updateSelection();
    const current = () => [D.plainText(ed.caret().p), ed.caret().o, fields.bookmarkText('ReadingHere')];
    const after = current();
    D.undo(); const undo = current();
    D.redo(); const redo = current();
    await reopen();
    return [after, undo, redo, fields.bookmarkText('ReadingHere'), contents().lines];
  });
  const where = ['Costs\t1', 2, 'Costs'];
  assert.deepEqual(result, [where, where, where, 'Costs', ['Overview\t1', 'New topic\t1', 'Costs\t1']]);
});
