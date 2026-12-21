// Bookmarks and comment ranges share character positions with ordinary text.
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
  const result = await page.evaluate('(' + fn + ')((' + helpers + ')())');
  assert.deepEqual(page.errors, []);
  return result;
}

function helpers() {
  const { D, ed, fields } = L;
  const load = d => L.app.loadDoc(d, 'Budget', { saved: true });
  const reopen = async () => {
    const bytes = new Uint8Array(await (await L.docx.write(D.doc)).arrayBuffer());
    load((await L.docx.read(bytes)).doc);
  };
  function make() {
    const d = D.newDoc(), fid = D.newFid();
    d.comments['1'] = { id: '1', kind: 'cmt', author: 'Eva', blocks: [D.para([D.text('Check the title')])] };
    const p = D.para([D.text('For '), D.item('bs', { id: '3', name: 'Title' }), D.item('cs', { id: '1' }),
      D.text('FY25 budget'), D.item('ce', { id: '1' }), D.item('be', { id: '3' }), D.text(', see below.')]);
    const ref = D.para([D.item('fb', { fid, instr: ' REF Title ' }), D.item('fs', { fid }), D.text('FY25 budget'), D.item('fe', { fid })]);
    d.main.blocks = [p, ref, D.para()];
    load(d);
    return p;
  }
  function check() {
    const ranges = [];
    for (const p of D.doc.main.paras) {
      let o = 0;
      for (const it of p.runs) {
        if (it.t === 'cs' || it.t === 'ce') ranges.push(D.pos(p, o));
        o += D.ilen(it);
      }
    }
    return [fields.bookmarkText('Title'), ranges.length === 2 && L.O.textRange(...ranges, ' ')];
  }
  const select = (p, a, b = a) => ed.setSel(D.pos(p, a), D.pos(p, b));
  const field = (instr, runs) => {
    const fid = D.newFid();
    return [D.item('fb', { fid, instr }), D.item('fs', { fid }), ...runs, D.item('fe', { fid })];
  };
  return { D, ed, fields, make, check, select, reopen, load, field };
}

test('typing over a bookmarked and commented title retains every keystroke, undo, redo and F9', async () => {
  const result = await run(async ({ D, ed, fields, make, check, select, reopen }) => {
    const p = make();
    select(p, 15, 4);
    for (const ch of 'FY2026 plan') ed.typeText(ch);
    const edited = check();
    D.undo(); const undo = check();
    D.redo(); const redo = check();
    await reopen();
    select(D.doc.main.paras[1], 2); fields.updateSelection();
    return [edited, undo, redo, check(), D.ptext(D.doc.main.paras[1]), Object.keys(D.doc.comments).length];
  });
  const edited = ['FY2026 plan', 'FY2026 plan'];
  assert.deepEqual(result, [edited, ['FY25 budget', 'FY25 budget'], edited, edited, 'FY2026 plan', 1]);
});

test('replace either edge, paste across paragraphs and type outside the range', async () => {
  const result = await run(async ({ D, ed, make, check, select, reopen }) => {
    const p = make();
    L.find.replaceAll({ text: 'FY25', replace: 'FY2026' });
    const first = check();
    select(p, 11, 17); ed.pasteText('report');
    const last = check();
    select(p, 17); ed.typeText('!');
    select(p, 4); ed.typeText('#');
    const outside = check();
    select(p, 5, 18); ed.pasteText('Revised\nreport');
    const pasted = check();
    await reopen();
    return [first, last, outside, pasted, check(), D.ptext(D.doc.main.paras[1])];
  });
  const both = text => [text, text];
  assert.deepEqual(result, [both('FY2026 budget'), both('FY2026 report'), both('FY2026 report'),
    both('Revised report'), both('Revised report'), 'report!, see below.']);
});

test('accept and reject a tracked replacement inside the original annotations', async () => {
  const states = await run(({ D, ed, make, check, select }) => {
    return [true, false].map(accept => {
      const p = make();
      D.doc.settings.track = true;
      select(p, 4, 15); ed.typeText('Revised');
      L.review.acceptReject(accept, 'all');
      return check();
    });
  });
  assert.deepEqual(states, [['Revised', 'Revised'], ['FY25 budget', 'FY25 budget']]);
});

test('an adjacent bookmark can start before the previous comment ends at the same offset', async () => {
  const result = await run(({ D, ed, make, check, select }) => {
    const p = make();
    p.runs = [D.item('cs', { id: '1' }), D.text('A'), D.item('bs', { id: '3', name: 'Title' }),
      D.item('ce', { id: '1' }), D.text('B'), D.item('be', { id: '3' })];
    select(p, 0, 1); ed.typeText('First');
    const first = check();
    select(p, 5, 6); ed.typeText('Second');
    return [first, check()];
  });
  assert.deepEqual(result, [['B', 'First'], ['Second', 'First']]);
});

test('a cross-paragraph replacement clips surviving ranges even when their endpoints were in a removed paragraph', async () => {
  const result = await run(async ({ D, ed, make, check, reopen }) => {
    const first = make();
    first.runs = [D.item('cs', { id: '1' }), D.text('Alpha')];
    const middle = D.para([D.item('bs', { id: '3', name: 'Title' }), D.text('old'), D.item('ce', { id: '1' })]);
    const last = D.para([D.text('Beta'), D.item('be', { id: '3' })]);
    D.doc.main.blocks.splice(1, 0, middle, last);
    D.reindex(D.doc);
    ed.setSel(D.pos(first, 2), D.pos(last, 2)); ed.typeText(' / ');
    const edited = check();
    D.undo(); const undo = check();
    D.redo(); await reopen();
    return [edited, undo, check()];
  });
  assert.deepEqual(result, [['ta', 'Al'], ['old Beta', 'Alpha old'], ['ta', 'Al']]);
});

test('cut and paste moves the bookmark and comment once, with both steps undoable', async () => {
  const states = await run(async ({ D, ed, fields, make, check, select, reopen }) => {
    const p = make(), last = D.doc.main.paras[2];
    select(p, 4, 15); ed.focus(); L.ui.exec('cut');
    const clip = ed.clip;
    const paste = () => ed.pasteData({ text: clip.text, html: clip.html });
    const counts = () => [fields.bookmarks().size, Object.keys(D.doc.comments).length];
    select(last, 0); await paste();
    const moved = [check(), counts()];
    D.undo(); const cut = D.ptext(last);
    D.undo(); const original = check();
    D.redo(); D.redo(); const redone = [check(), counts()];
    select(last, D.plen(last)); ed.typeText(' / '); await paste();
    const copied = counts();
    select(last, 2); ed.typeText('20');
    await reopen(); select(D.doc.main.paras[1], 2); fields.updateSelection();
    return [moved, cut, original, redone, copied, fields.bookmarkText('Title'), D.ptext(D.doc.main.paras[1]), counts()];
  });
  const original = ['FY25 budget', 'FY25 budget'], moved = [original, [1, 1]];
  assert.deepEqual(states, [moved, '', original, moved, [2, 2], 'FY2025 budget', 'FY2025 budget', [2, 2]]);
});

test('a cut survives adding a destination paragraph, but undoing the cut makes the next paste a copy', async () => {
  const states = await run(async ({ D, ed, fields, make, select }) => {
    const results = [];
    for (const mode of ['paragraph', 'undone', 'another document']) {
      const p = make();
      select(p, 4, 15); ed.focus(); L.ui.exec('cut');
      const clip = ed.clip;
      if (mode === 'undone') D.undo();
      if (mode === 'another document') make();
      select(D.doc.main.paras.at(-1), 0);
      if (mode === 'paragraph') ed.enter();
      await ed.pasteData({ text: clip.text, html: clip.html });
      const target = fields.bookmarks().get('Title');
      results.push([fields.bookmarks().size, Object.keys(D.doc.comments).length, target.p === D.doc.main.paras.at(-1), fields.bookmarkText('Title')]);
    }
    return results;
  });
  assert.deepEqual(states, [[1, 1, true, 'FY25 budget'], [2, 2, false, 'FY25 budget'], [2, 2, false, 'FY25 budget']]);
});

test('F9 keeps a bookmarked result and the comment on its formatted suffix when the title grows', async () => {
  const result = await run(async ({ D, ed, fields, make, select, check, reopen }) => {
    const title = make(), p = D.doc.main.paras[1];
    title.runs = title.runs.filter(it => it.t !== 'cs' && it.t !== 'ce');
    p.runs.splice(2, 1, D.item('bs', { id: '4', name: 'Citation' }), D.text('FY25 ', { b: true }),
      D.item('cs', { id: '1' }), D.text('budget', { i: true }), D.item('ce', { id: '1' }), D.item('be', { id: '4' }));
    const state = () => {
      const line = D.doc.main.paras[1], text = D.ptext(line);
      return [text, fields.bookmarkText('Citation'), check()[1], !!D.itemAfter(line, 0)?.rPr.b, !!D.itemBefore(line, text.length)?.rPr.i];
    };
    ed.selectAll(); fields.updateSelection();
    const same = state(), clean = !D.doc.dirty;
    select(title, 6); ed.typeText('20');
    ed.selectAll(); fields.updateSelection();
    const updated = state();
    D.undo(); const undo = state();
    D.redo(); await reopen();
    return [same, clean, updated, undo, state()];
  });
  const row = s => [s, s, 'budget', true, true];
  assert.deepEqual(result, [row('FY25 budget'), true, row('FY2025 budget'), row('FY25 budget'), row('FY2025 budget')]);
});

test('F9 keeps the bookmark end inside a SEQ result when the number grows from one to two digits', async () => {
  const result = await run(async ({ D, ed, fields, load, field, reopen }) => {
    const d = D.newDoc();
    d.main.blocks = [D.para([D.item('bs', { id: '1', name: 'Label' }), D.text('Figure '),
      ...field('SEQ Figure \\r 10', [D.text('9'), D.item('be', { id: '1' })]), D.text(' below')])];
    load(d); ed.selectAll(); fields.updateSelection(); await reopen();
    return [D.ptext(D.doc.main.paras[0]), fields.bookmarkText('Label')];
  });
  assert.deepEqual(result, ['Figure 10 below', 'Figure 10']);
});

test('F9 keeps unsupported cached results, nested fields and objects while updating a bare bookmark reference', async () => {
  const result = await run(async ({ D, ed, fields, load, field, reopen }) => {
    const d = D.newDoc();
    d.fn['1'] = { kind: 'fn', id: '1', blocks: [D.para([D.text('Source')])] };
    d.main.blocks = [
      D.para(field('SET Client "Eva"', [D.item('bs', { id: '1', name: 'Client' }), D.text('Eva'), D.item('be', { id: '1' })])),
      D.para(field('DOCVARIABLE Region', [D.text('Europe')])),
      D.para(field('Client', [D.text('Old')])),
      D.para(field('REF Client', [D.text('Nested '), ...field('REF Client', [D.text('Old')])])),
      D.para(field('REF Client', [D.text('Cited'), D.item('fn', { id: '1' })])),
    ];
    load(d);
    ed.selectAll(); fields.updateSelection(); await reopen();
    return [D.doc.main.paras.map(p => D.plainText(p).replace('\uFFFC', '')), D.fields(D.doc).length,
      fields.bookmarkText('Client'), D.doc.main.paras.at(-1).runs.some(it => it.t === 'fn')];
  });
  assert.deepEqual(result, [['Eva', 'Europe', 'Eva', 'Nested Eva', 'Cited'], 6, 'Eva', true]);
});

test('F9 warns about missing bookmarks, preserves saved references and still updates live ones', async () => {
  const result = await run(async ({ D, ed, fields, load, field, reopen }) => {
    const d = D.newDoc();
    d.main.blocks = [D.para([D.item('bs', { id: '1', name: 'Label' }), D.text('New'), D.item('be', { id: '1' })]),
      D.para([...field('REF Gone \\r \\h', [D.text('10.14')]), D.text(' on page '),
        ...field('PAGEREF Gone', [D.text('31')]), D.text(' / '), ...field('REF Label', [D.text('Old')])])];
    load(d);
    ed.selectAll(); fields.updateSelection();
    const message = L.app.sb.msg.textContent || document.querySelector('.toast:not([hidden])')?.textContent;
    await reopen();
    return [D.ptext(D.doc.main.paras[1]), D.fields(D.doc).length, message, fields.evaluate('REF Gone')];
  });
  assert.deepEqual(result.slice(0, 2), ['10.14 on page 31 / New', 3]);
  assert.match(result[2], /2 references.*missing bookmarks/i);
  assert.equal(result[3], 'Error! Reference source not found.');
});

test('a batch of references shares its bookmark lookup and sees positions shifted by earlier results', async () => {
  const states = await run(({ D, ed, fields, load, field, select }) => {
    const d = D.newDoc();
    const bookmark = (id, name, text) => [D.item('bs', { id, name }), D.text(text), D.item('be', { id })];
    const ref = name => field('REF ' + name, [D.text('?')]);
    const first = D.para(bookmark('1', 'Heading', 'Quarterly report'));
    const second = D.para([...ref('Heading'), D.text(' '), ...bookmark('2', 'Month', 'April')]);
    const copies = Array.from({ length: 40 }, () => D.para(ref('Month')));
    d.main.blocks = [first, second, ...copies];
    load(d);
    const original = fields.bookmarks;
    let scans = 0;
    fields.bookmarks = () => { scans++; return original(); };
    function refresh() {
      scans = 0;
      ed.selectAll(); fields.updateSelection();
      return [scans, D.ptext(second), [...new Set(copies.map(p => D.ptext(p)))]];
    }
    try {
      const initial = refresh(), again = refresh();
      select(second, D.plen(second) - 5, D.plen(second)); ed.typeText('June');
      return [initial, again, refresh()];
    } finally { fields.bookmarks = original; }
  });
  assert.deepEqual(states, [[2, 'Quarterly report April', ['April']], [1, 'Quarterly report April', ['April']],
    [1, 'Quarterly report June', ['June']]]);
});
