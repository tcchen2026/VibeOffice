import { test } from 'node:test';
import assert from 'node:assert/strict';
import '../../public/common/core.js';
import '../../public/common/xml.js';
import '../../public/common/opc.js';
globalThis.window = globalThis;
await import('../../public/quire/js/dmodel.js');
await import('../../public/quire/js/ops.js');
await import('../../public/lectern/js/model.js');

function dictionary(d) {
  assert.equal(Object.getPrototypeOf(d), null);
  assert.equal(d.toString, undefined);
  assert.equal(d.hasOwnProperty, undefined);
}

test('Quire keeps arbitrary style and note IDs through key and whole-document undo, redo and JSON snapshots', () => {
  const { D, O } = L, doc = D.newDoc();
  D.doc = doc;
  D.resetHistory();
  const stores = () => [doc.styles, doc.numbering.abs, doc.numbering.nums, doc.hf, doc.fn, doc.en, doc.comments, doc.custom];
  const check = () => stores().forEach(dictionary);
  check();
  doc.styles.constructor = { id: 'constructor', name: 'Example', type: 'paragraph', pPr: {}, rPr: {} };
  doc.fn.__proto__ = { id: '__proto__', kind: 'fn', blocks: [D.para([D.text('Note')])] };
  const blocks = [D.para([D.item('fn', { id: '__proto__' })])];
  const bodies = O.copyBodies(blocks, doc);
  assert.ok(Object.hasOwn(bodies.fn, '__proto__'));
  assert.equal(JSON.parse(JSON.stringify(bodies)).fn.__proto__.id, '__proto__');
  for (const whole of [false, true]) {
    D.tx('Rename', () => {
      if (whole) D.touchAll();
      else for (const k of ['styles', 'numbering', 'hf', 'fn', 'en', 'comments', 'custom']) D.touchKey(doc, k);
      doc.styles.constructor.name = 'Updated';
    });
    assert.ok(D.undo());
    check();
    assert.equal(doc.styles.constructor.name, 'Example');
    assert.ok(D.redo());
    check();
    assert.equal(doc.styles.constructor.name, 'Updated');
    assert.ok(D.undo());
  }
  D.restoreSnapshot(doc, JSON.parse(JSON.stringify(D.snapshot(doc))));
  check();
  assert.equal(doc.fn.__proto__.blocks[0].runs[0].text, 'Note');
});

test('Lectern restores design and layout dictionaries after undo and redo', () => {
  const { model: M, hist: H } = L;
  const pres = L.pres = M.newPresentation({ empty: true });
  H.clear();
  dictionary(pres.designs);
  const design = Object.values(pres.designs)[0];
  design.keep = { layouts: L.dict() };
  design.keep.layouts.__proto__ = 'ppt/slideLayouts/slideLayout1.xml';
  H.push('Layout');
  design.keep.layouts.constructor = 'ppt/slideLayouts/slideLayout2.xml';
  assert.ok(H.doUndo());
  dictionary(pres.designs);
  const layouts = () => pres.designs[design.id].keep.layouts;
  dictionary(layouts());
  assert.equal(layouts().constructor, undefined);
  assert.equal(layouts().__proto__, 'ppt/slideLayouts/slideLayout1.xml');
  assert.ok(H.doRedo());
  dictionary(layouts());
  assert.equal(layouts().constructor, 'ppt/slideLayouts/slideLayout2.xml');
});
