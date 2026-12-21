// Editing punctuation must not turn the preceding field into ordinary text.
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
  const { D, ed } = L;
  const load = (...blocks) => {
    const d = D.newDoc();
    d.main.blocks = blocks;
    L.app.loadDoc(d, 'Report', { saved: true });
  };
  const reopen = async () => {
    const bytes = new Uint8Array(await (await L.docx.write(D.doc)).arrayBuffer());
    L.app.loadDoc((await L.docx.read(bytes)).doc, 'Reopened', { saved: true });
  };
  const field = (instr, result) => {
    const fid = D.newFid();
    const runs = [D.item('fb', { instr, fid })];
    if (result != null) runs.push(D.item('fs', { fid }), ...(typeof result === 'string' ? [D.text(result)] : result));
    runs.push(D.item('fe', { fid }));
    return runs;
  };
  const show = () => {
    const stack = [];
    const lines = D.doc.main.paras.map(p => p.runs.map(it => {
      if (it.t === 'fb') { stack.push(it.fid); return '[' + it.instr.trim(); }
      if (it.t === 'fs') { if (stack.at(-1) !== it.fid) throw Error('Unpaired separator'); return '|'; }
      if (it.t === 'fe') { if (stack.pop() !== it.fid) throw Error('Unpaired field end'); return ']'; }
      return it.text || '';
    }).join(''));
    if (stack.length) throw Error('Unclosed field');
    return lines.join('\n');
  };
  const select = (p, a, b = a) => ed.setSel(D.pos(p, a), D.pos(p, b));
  const reviewDoc = () => {
    const title = D.para([D.item('bs', { id: '1', name: 'Title' }), D.text('Plan'), D.item('be', { id: '1' })]);
    const p = D.para([D.text('See '), ...field('REF Title', 'Plan'), D.text('.')]);
    load(title, p, D.para());
    D.doc.settings.track = true;
    return p;
  };
  return { D, ed, load, reopen, field, show, select, reviewDoc };
}

test('Backspace after a REF keeps it live through undo, redo, a DOCX save and F9', async () => {
  const states = await run(async ({ D, ed, load, reopen, field, show, select }) => {
    const title = D.para([D.item('bs', { id: '1', name: 'Budget' }), D.text('FY25'), D.item('be', { id: '1' })]);
    const p = D.para([D.text('See '), ...field('REF Budget', 'FY25'), D.text(', below.')]);
    load(title, p);
    select(p, 9); ed.backspace();
    const states = [show()];
    D.undo(); states.push(show());
    D.redo(); states.push(show());
    await reopen(); states.push(show());
    select(D.doc.main.paras[0], 2); ed.typeText('20');
    ed.selectAll(); L.fields.updateSelection();
    return [...states, show()];
  });
  const edited = 'FY25\nSee [REF Budget|FY25] below.';
  assert.deepEqual(states, [edited, 'FY25\nSee [REF Budget|FY25], below.', edited, edited, edited.replaceAll('FY25', 'FY2025')]);
});

test('Delete, typing and Replace All edit only the punctuation between fields', async () => {
  const states = await run(async ({ D, ed, load, reopen, field, show, select }) => {
    const make = () => D.para([...field('PAGE', '1'), D.text(', '), ...field('NUMPAGES', '8')]);
    const p = make(), q = make();
    load(p, q);
    select(p, 1); ed.del();
    select(q, 2, 1); ed.typeText(';');
    const direct = show();
    D.undo(); D.undo();
    const count = L.find.replaceAll({ text: ', ', replace: ' of ' });
    const batch = show();
    await reopen();
    return [direct, count, batch, show()];
  });
  const line = '[PAGE|1] of [NUMPAGES|8]';
  assert.deepEqual(states, ['[PAGE|1] [NUMPAGES|8]\n[PAGE|1]; [NUMPAGES|8]', 2, line + '\n' + line, line + '\n' + line]);
});

test('a replacement follows nested field ends, intervening range markers and empty index fields', async () => {
  const states = await run(async ({ D, ed, load, reopen, field, show, select }) => {
    const inner = field('PAGEREF Target', '9');
    inner.splice(-1, 0, D.item('bs', { id: '1', name: 'Point' }), D.item('be', { id: '1' }));
    const outer = field('TOC', [D.text('A '), ...inner]);
    const p = D.para([...outer, ...field('XE "A"'), ...field('TC "A"', []), D.text(', see above')]);
    load(p);
    select(p, 3, 4); ed.typeText(';');
    const result = show();
    await reopen();
    const bm = L.fields.bookmarks().get('Point');
    return [result, show(), bm?.o, bm?.endO];
  });
  const edited = '[TOC|A [PAGEREF Target|9]][XE "A"][TC "A"|]; see above';
  assert.deepEqual(states, [edited, edited, 3, 3]);
});

test('joining a selection across paragraphs keeps the fields on either side', async () => {
  const states = await run(({ D, ed, load, field, show }) => {
    const p = D.para([...field('REF A', 'A'), D.text(', old')]);
    const q = D.para([D.text('text: '), ...field('REF B', 'B')]);
    load(p, D.para(field('REF Removed', 'gone')), q);
    ed.setSel(D.pos(p, 1), D.pos(q, 6)); ed.typeText(' and ');
    const edited = show();
    D.undo(); const before = show();
    D.redo(); return [edited, before, show()];
  });
  const edited = '[REF A|A] and [REF B|B]';
  assert.deepEqual(states, [edited, '[REF A|A], old\n[REF Removed|gone]\ntext: [REF B|B]', edited]);
});

test('deleting a whole result removes both delimiters and leaves adjacent fields intact', async () => {
  const states = await run(({ D, ed, load, field, show, select }) => {
    const p = D.para([...field('REF A', 'A'), ...field('REF B', 'B'), ...field('REF C', 'C')]);
    load(p);
    select(p, 1, 2); ed.del();
    const deleted = show();
    D.undo();
    select(p, 1, 2); L.find.replaceOne({ text: 'B', replace: ' + ' });
    return [deleted, show()];
  });
  assert.deepEqual(states, ['[REF A|A][REF C|C]', '[REF A|A] + [REF C|C]']);
});

test('replacing either edge of a result keeps the replacement inside the surviving field', async () => {
  const states = await run(async ({ D, ed, load, reopen, field, show, select }) => {
    const p = D.para([D.text('('), ...field('REF A', 'first'), D.text(')')]);
    load(p);
    select(p, 1, 3); ed.typeText('la');
    const start = show();
    select(p, 3, 6); L.find.replaceOne({ text: 'rst', replace: 'st' });
    const end = show();
    await reopen();
    return [start, end, show()];
  });
  assert.deepEqual(states, ['([REF A|larst])', '([REF A|last])', '([REF A|last])']);
});

test('a cut across parts of two results trims both fields without leaving a loose end', async () => {
  const states = await run(async ({ D, load, reopen, field, show, select }) => {
    const p = D.para([...field('REF A', 'Alpha'), D.text(' / '), ...field('REF B', 'Beta')]);
    load(p);
    select(p, 2, 10); L.find.replaceOne({ text: 'pha / Be', replace: ' + ' });
    const edited = show();
    await reopen();
    return [edited, show()];
  });
  const edited = '[REF A|Al] + [REF B|ta]';
  assert.deepEqual(states, [edited, edited]);
});

test('editing the first word of a multi-paragraph TOC preserves its outer field', async () => {
  const states = await run(({ D, ed, load, field, show, select }) => {
    const [begin, sep, end] = field('TOC', []);
    const p = D.para([begin, sep, D.text('Old title '), ...field('PAGEREF A', '1')]);
    const q = D.para([D.text('Second '), ...field('PAGEREF B', '2'), end]);
    load(p, q);
    select(p, 0, 3); ed.typeText('New');
    const edited = show();
    ed.setSel(D.pos(p, 0), D.pos(q, D.plen(q))); ed.del();
    return [edited, show()];
  });
  assert.deepEqual(states, ['[TOC|New title [PAGEREF A|1]\nSecond [PAGEREF B|2]]', '']);
});

test('removing whole paragraphs between two partial results keeps the surviving ends in order', async () => {
  const states = await run(async ({ D, ed, load, reopen, field, show }) => {
    const a = field('REF A', 'ab'), b = field('REF B', 'gh');
    const p = D.para(a.slice(0, -1)), q = D.para(b.slice(2));
    load(p, D.para([D.text('cd'), a.at(-1)]), D.para([...b.slice(0, 2), D.text('ef')]), q);
    ed.setSel(D.pos(p, 1), D.pos(q, 1)); ed.typeText(' / ');
    const edited = show();
    D.undo(); const original = show();
    D.redo(); await reopen();
    return [edited, original, show()];
  });
  const edited = '[REF A|a] / [REF B|h]';
  assert.deepEqual(states, [edited, '[REF A|ab\ncd]\n[REF B|ef\ngh]', edited]);
});

test('AutoCorrect after a field leaves its result alone and still corrects ordinary text', async () => {
  const lines = await run(({ D, ed, load, field, show, select }) => {
    const make = () => D.para([D.text('See '), ...field('REF Label', 'teh')]);
    const p = make(), q = make(), r = D.para([...field('REF Label', 'A'), D.text(' teh')]);
    load(p, q, r);
    select(p, 7); ed.typeText(' ');
    select(q, 7); ed.enter();
    select(r, 5); ed.typeText(' ');
    return show();
  });
  assert.equal(lines, 'See [REF Label|teh] \nSee [REF Label|teh]\n\n[REF Label|A] the ');
});

test('overtype respects both edges of a field and can type past its end', async () => {
  const line = await run(({ D, ed, load, field, show, select }) => {
    const p = D.para([...field('REF Label', 'total'), D.text(', done')]);
    load(p);
    ed.overtype = true;
    try {
      select(p, 0); ed.typeText('T');
      select(p, 4); ed.typeText('L'); ed.typeText(';');
      return show();
    } finally { ed.overtype = false; }
  });
  assert.equal(line, '[REF Label|TotaL]; done');
});

test('Replace All with identical text keeps fields inside a match and creates no undo step', async () => {
  const states = await run(async ({ D, load, reopen, field, show }) => {
    const p = D.para([...field('REF A', '1'), D.text(')'), ...field('XE "A"'), D.text('.')]);
    load(p);
    const count = L.find.replaceAll({ text: ').', replace: ').' });
    D.doc.settings.track = true;
    L.find.replaceAll({ text: '1).', replace: '^&' });
    const before = [count, show(), D.canUndo(), D.doc.dirty];
    await reopen();
    return [...before, show()];
  });
  const original = '[REF A|1])[XE "A"].';
  assert.deepEqual(states, [1, original, false, false, original]);
});

test('format-only replacement styles the existing result without flattening other runs or hidden revisions', async () => {
  const states = await run(({ D, load, field, show }) => {
    const p = D.para([...field('REF A', 'one'), D.text('old', { del: { author: 'A' } }), D.text('!', { i: true })]);
    load(p);
    const markup = L.layout.opts.markup;
    L.layout.opts.markup = 'final';
    try {
      const result = [];
      for (const replace of ['^&', '']) {
        const count = L.find.replaceAll({ text: 'one!', replace, replaceFormat: { rPr: { b: true } } });
        result.push([count, show(), p.runs.filter(it => it.text).map(it => [it.text, !!it.rPr.b, !!it.rPr.i, !!it.rPr.del])]);
        D.undo();
      }
      return result;
    } finally { L.layout.opts.markup = markup; }
  });
  const edited = [1, '[REF A|one]old!', [['one', true, false, false], ['old', false, false, true], ['!', true, true, false]]];
  assert.deepEqual(states, [edited, edited]);
});

test('same-text detection distinguishes a manual line break, paragraph, page and column', async () => {
  const states = await run(({ D, load, field, show }) => {
    const p = D.para([...field('REF A', 'A'), D.item('br', { type: 'line' }), D.text('B')]);
    load(p);
    const counts = [];
    for (const [text, replace] of [['^l', '^p'], ['^pB', '^mB'], ['^m', '^n']]) {
      counts.push(L.find.replaceAll({ text, replace }));
    }
    return [counts, show(), p.runs.find(it => it.t === 'br')?.type];
  });
  assert.deepEqual(states, [[1, 1, 1], '[REF A|A]B', 'column']);
});

test('copying a fragment carries only complete fields, including a nested field inside a partial TOC', async () => {
  const result = await run(async ({ D, ed, load, reopen, field, show, select }) => {
    const p = D.para([...field('REF A', 'Name'), ...field('XE "Name"'), D.text(', '),
      ...field('TOC', [D.text('Title '), ...field('PAGEREF A', '4'), D.text(' end')])]);
    const target = D.para();
    load(p, target);
    const copies = [];
    for (const [a, b] of [[0, 2], [2, 4], [4, 6], [6, 13]]) {
      select(p, a, b);
      const data = ed.copyData();
      copies.push(data.blocks[0].runs.filter(it => it.fid).map(it => it.t));
      select(target, D.plen(target)); ed.pasteBlocks(data.blocks);
    }
    const pasted = show();
    await reopen();
    return [copies, pasted, show()];
  });
  const text = '[REF A|Name][XE "Name"], [TOC|Title [PAGEREF A|4] end]\nName, Title [PAGEREF A|4]';
  assert.deepEqual(result, [[[], [], [], ['fb', 'fs', 'fe']], text, text]);
});

test('pasting twice gives each result its own identity and unlinking one leaves the others live', async () => {
  const states = await run(async ({ D, ed, load, reopen, field, show, select }) => {
    const p = D.para(field('REF A', 'Name'));
    load(p);
    select(p, 0, 4);
    const data = ed.copyData();
    for (let i = 0; i < 2; i++) {
      select(p, D.plen(p)); ed.typeText(', '); ed.pasteBlocks(data.blocks);
    }
    const ids = new Set(p.runs.filter(it => it.t === 'fb').map(it => it.fid));
    select(p, 8); L.fields.unlinkSelection();
    const edited = show();
    D.undo(); const undo = show();
    D.redo(); await reopen();
    return [ids.size, edited, undo, show()];
  });
  const field = '[REF A|Name]', edited = field + ', Name, ' + field;
  assert.deepEqual(states, [3, edited, [field, field, field].join(', '), edited]);
});

test('selecting only punctuation does not update, lock or unlink either adjacent field', async () => {
  const states = await run(({ D, load, field, show, select }) => {
    const p = D.para([...field('REF A', 'old'), ...field('XE "A"'), D.text(', '), ...field('REF B', 'next')]);
    load(p);
    select(p, 5, 3);
    const targets = L.fields.inSelection().length;
    L.fields.lockSelection(true); L.fields.unlinkSelection();
    const unchanged = [show(), D.canUndo()];
    select(p, 1, 2);
    const inside = L.fields.inSelection().map(f => f.it.instr);
    select(p, 5, 9); L.fields.unlinkSelection();
    return [targets, ...unchanged, inside, show()];
  });
  assert.deepEqual(states, [0, '[REF A|old][XE "A"], [REF B|next]', false, ['REF A'], '[REF A|old][XE "A"], next']);
});

test('a pasted reference follows a copied bookmark only when the selection includes its target', async () => {
  const states = await run(async ({ D, ed, load, reopen, field, select }) => {
    const title = D.para([D.item('bs', { id: '3', name: 'Budget' }), D.text('FY25'), D.item('be', { id: '3' })]);
    const p = D.para([...field(' REF "Budget" \\h ', 'FY25'), D.text(' p. '), ...field(' PAGEREF Budget \\h ', '9'),
      D.text(' / '), ...field(' REF External ', 'Other')]);
    p.runs[0].instrRuns = [{ text: ' REF "Bud', rPr: { b: true } }, { text: 'get" \\h ', rPr: { i: true } }];
    const target = D.para();
    load(title, p, target);
    await reopen();
    const [first, second, last] = D.doc.main.paras;
    ed.setSel(D.pos(first, 0), D.pos(second, D.plen(second)));
    const clip = ed.copyData();
    select(last, 0); ed.pasteBlocks(clip.blocks);
    const inspect = () => {
      const [a, b, c, d] = D.doc.main.paras;
      const name = c.runs.find(it => it.t === 'bs').name;
      const codes = p => p.runs.filter(it => it.t === 'fb').map(it => it.instr.trim().replace(name, 'Copy'));
      const runs = d.runs.find(it => it.t === 'fb').instrRuns;
      return [name !== 'Budget', codes(b), codes(d), runs.map(r => [!!r.rPr.b, !!r.rPr.i])];
    };
    const copied = inspect();
    await reopen(); const saved = inspect();
    const rows = D.doc.main.paras;
    select(rows[2], 2); ed.typeText('20');
    select(rows[3], 2); L.fields.updateSelection();
    return [copied, saved, D.ptext(rows[1], 0, 4), D.ptext(rows[3], 0, 6)];
  });
  const codes = [true, ['REF "Budget" \\h', 'PAGEREF Budget \\h', 'REF External'], ['REF "Copy" \\h', 'PAGEREF Copy \\h', 'REF External'], [[true, false], [false, true]]];
  assert.deepEqual(states, [codes, codes, 'FY25', 'FY2025']);
});

test('accepting a tracked field replacement removes its code and rejecting restores the live reference', async () => {
  const states = await run(async ({ D, ed, select, reviewDoc, reopen, show }) => {
    const results = [];
    for (const accept of [true, false]) {
      const p = reviewDoc();
      select(p, 4, 8); ed.typeText('Agenda');
      await reopen();
      const deleted = D.doc.main.paras[1].runs.filter(it => it.fid && it.rPr.del).map(it => it.t);
      L.review.acceptReject(accept, 'all');
      const decided = show();
      D.undo(); const undo = L.review.list().map(r => r.type);
      D.redo(); ed.selectAll(); L.fields.updateSelection();
      await reopen();
      results.push([deleted, decided, undo, show()]);
    }
    return results;
  });
  const accepted = 'Plan\nSee Agenda.\n', rejected = 'Plan\nSee [REF Title|Plan].\n';
  assert.deepEqual(states, [accepted, rejected].map(text => [['fb', 'fs', 'fe'], text, ['ins', 'del'], text]));
});

test('F9 preserves a pending deletion and accepting just that change leaves another insertion pending', async () => {
  const states = await run(async ({ D, ed, select, reviewDoc, reopen, show }) => {
    const p = reviewDoc();
    select(p, 4, 8); ed.del();
    select(D.doc.main.paras[2], 0); ed.typeText('Note');
    await reopen();
    const revisions = () => L.review.list().map(r => r.type);
    ed.selectAll(); L.fields.updateSelection();
    const pending = revisions();
    select(D.doc.main.paras[1], 5); L.review.acceptReject(true, 'selection');
    ed.selectAll(); L.fields.updateSelection();
    return [pending, revisions(), show()];
  });
  assert.deepEqual(states, [['del', 'ins'], ['ins'], 'Plan\nSee .\nNote']);
});

test('rejecting an inserted or pasted field, or deleting a new one, leaves nothing for F9 to revive', async () => {
  const states = await run(async ({ D, ed, select, reviewDoc, reopen, show }) => {
    const results = [];
    for (const mode of ['insert', 'paste', 'delete own']) {
      const p = reviewDoc();
      const dest = D.doc.main.paras[2];
      select(dest, 0);
      if (mode === 'paste') ed.pasteBlocks(L.O.copyRange(D.pos(p, 4), D.pos(p, 8)));
      else ed.edit('Insert Field', () => L.O.insertField(ed.caret(), 'REF Title', 'Plan', {}));
      if (mode === 'delete own') { select(dest, 0, 4); ed.del(); }
      await reopen();
      if (mode !== 'delete own') {
        select(D.doc.main.paras[2], 1);
        L.review.acceptReject(false, mode === 'paste' ? 'selection' : 'all');
      }
      ed.selectAll(); L.fields.updateSelection();
      results.push([show(), L.review.list().length]);
    }
    return results;
  });
  assert.deepEqual(states, Array(3).fill(['Plan\nSee [REF Title|Plan].\n', 0]));
});

test('a tracked partial edit stays reviewable and deletion of punctuation leaves the field alone', async () => {
  const states = await run(({ ed, select, reviewDoc, show }) => {
    const p = reviewDoc();
    select(p, 4, 6); ed.del();
    select(p, 5); L.fields.updateSelection();
    const pending = L.review.list().map(r => [r.type, r.text]);
    L.review.acceptReject(false, 'all');
    select(p, 9); ed.backspace();
    L.review.acceptReject(true, 'all'); ed.selectAll(); L.fields.updateSelection();
    return [pending, show()];
  });
  assert.deepEqual(states, [[['del', 'Pl']], 'Plan\nSee [REF Title|Plan]\n']);
});

test('new tracked captions are numbered and rejecting them leaves no number for F9 to restore', async () => {
  const result = await run(async ({ D, ed, load, select, reopen }) => {
    const a = D.para([D.text('Alpha')]), b = D.para([D.text('Beta')]);
    load(a, b);
    D.doc.settings.track = true;
    for (const p of [a, b]) { select(p, 0); L.fields.insertCaption({ label: 'Figure' }); }
    await reopen();
    const lines = () => D.doc.main.paras.map(p => D.ptext(p)).filter(Boolean);
    const captions = lines();
    L.review.acceptReject(false, 'all');
    ed.selectAll(); L.fields.updateSelection();
    return [captions, lines(), D.fields(D.doc).length];
  });
  assert.deepEqual(result, [['Alpha', 'Figure 1', 'Beta', 'Figure 2'], ['Alpha', 'Beta'], 0]);
});
