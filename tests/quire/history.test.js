const test = require('node:test');
const assert = require('node:assert/strict');
globalThis.window = globalThis;
require('../../public/common/core.js');
require('../../public/quire/js/dmodel.js');
require('../../public/quire/js/ops.js');
const { D, O } = L;

function fixture() {
  const doc = D.newDoc();
  const textbox = { kind: 'tb', blocks: [D.para([D.text('Text inside the box')])] };
  const shape = D.item('shape', { tb: textbox, w: 120, h: 60 });
  const p = D.para([D.text('Outside'), shape]);
  doc.main.blocks = [p];
  D.doc = doc; D.resetHistory();
  return { doc, p, shape, textbox };
}

test('editing, indexing for save, undo and redo keep textbox contents and owner links', () => {
  const { doc, p, textbox, shape } = fixture();
  D.tx('Type', () => O.insertText(D.pos(p, 7), ' edited'));
  D.reindex(doc); // Layout/save adds the owner link after the before-snapshot was taken.
  assert.equal(textbox.owner, shape);
  assert.equal(D.undo(), true);
  assert.equal(p.runs[0].text, 'Outside');
  assert.equal(p.runs[1].tb.blocks[0].runs[0].text, 'Text inside the box');
  D.reindex(doc);
  assert.equal(p.runs[1].tb.owner, p.runs[1]);
  assert.equal(D.redo(), true);
  assert.equal(p.runs[0].text, 'Outside edited');
  D.reindex(doc);
  assert.equal(p.runs[1].tb.owner, p.runs[1]);
});

test('indexed textbox paragraphs can be copied and whole-document snapshots restored', () => {
  const { doc, p } = fixture();
  D.reindex(doc);
  const snap = D.snapshot(doc);
  const copy = D.cloneBlocks([p])[0];
  assert.notEqual(copy.id, p.id);
  assert.notEqual(copy.runs[1].tb.blocks[0].id, p.runs[1].tb.blocks[0].id);
  assert.equal(copy.runs[1].tb.blocks[0].runs[0].text, 'Text inside the box');
  D.restoreSnapshot(doc, snap);
  D.reindex(doc);
  const shape = doc.main.blocks[0].runs[1];
  assert.equal(shape.tb.owner, shape);
  assert.doesNotThrow(() => JSON.stringify(D.snapshot(doc)));
});

test('the modified flag follows the saved state through Undo and Redo, a save in the middle of typing and changes outside the history', () => {
  const { doc, p } = fixture();
  doc.dirty = false;
  const type = text => D.tx('Typing', () => O.insertText(D.pos(p, 7), text), { merge: 'type' });
  const flags = [];
  const step = fn => { fn(); flags.push(!!doc.dirty); };
  step(() => type('a')); step(D.undo); step(D.redo);
  assert.deepEqual(flags.splice(0), [true, false, true], 'Undo back to the document as opened leaves nothing to save');

  D.markSaved(D.savePoint());
  assert.equal(doc.dirty, false);
  const steps = D.histState().undo.length;
  step(() => type('b'));
  assert.equal(D.histState().undo.length, steps + 1, 'typing after a save is a step of its own, so Undo stops at what was saved');
  step(D.undo); step(D.undo); step(D.redo); step(D.redo);
  assert.deepEqual(flags.splice(0), [true, false, true, false, true]);

  const point = D.savePoint();
  type('c');   // typed while the file was being written
  D.markSaved(point);
  step(() => {}); step(D.undo); step(D.redo);
  assert.deepEqual(flags.splice(0), [true, false, true]);

  D.undo();
  const other = D.histState();
  D.markChanged();   // a setting or a password: Undo does not take it back
  step(() => type('d')); step(D.undo);
  assert.deepEqual(flags.splice(0), [true, true]);
  D.setHistState(other); doc.dirty = false;   // another window's history comes back with its own saved state
  step(() => type('e')); step(D.undo);
  assert.deepEqual(flags.splice(0), [true, false]);
  doc.dirty = true;   // set by hand at the saved state: the history no longer has a saved state
  step(() => type('f')); step(D.undo);
  assert.deepEqual(flags.splice(0), [true, true]);

  // While the file is written: a change outside the history, or one the suite alone was told of, stays unsaved.
  let writing = D.savePoint();
  D.markChanged(); D.markSaved(writing);
  assert.equal(doc.dirty, true);
  D.markSaved(D.savePoint());
  assert.equal(doc.dirty, false);
  writing = D.savePoint();
  D.markSaved(writing, true);
  assert.equal(doc.dirty, true);
});
