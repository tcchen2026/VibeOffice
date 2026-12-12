import { test } from 'node:test';
import assert from 'node:assert/strict';
import { mkdtempSync, mkdirSync, rmSync, writeFileSync } from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { spawnSync } from 'node:child_process';
import { compareSaves } from '../../tools/ooxml/same-saves.mjs';
import repeatable from '../../tools/ooxml/repeatable.js';
import L from '../ledger/load.js';

test('model digest retains workbook comments, sparse cells, byte arrays, back references and unusual keys', async () => {
  const wb = new L.model.Workbook(), sh = wb.addSheet('Example');
  const digest = () => repeatable.digest(wb), first = await digest();
  sh.comments.set(1, { text: 'Changed' });
  assert.notEqual(await digest(), first);
  sh.comments.clear();
  assert.equal(await digest(), first);
  sh.cell(1000000, 16383).v = 3;
  assert.ok(repeatable.canonical(wb).length < 10000);
  assert.notEqual(await digest(), first);
  const hash = repeatable.digest;
  assert.equal(await hash({ b: 1, a: 2 }), await hash({ a: 2, b: 1 }));
  assert.notEqual(await hash({ ['__proto__']: 3 }), await hash({}));
  assert.notEqual(await hash(new Uint8Array([8])), await hash(new Uint8Array([9])));
});

test('deterministic clock and IDs in a disposable worker are independent of the previous file', () => {
  const r = spawnSync(process.execPath, ['-e', `
    const reset = require('./tools/ooxml/repeatable.js').install();
    global.L = { D: { nid() {} } };
    const read = key => {
      reset(key);
      return [Date(), new Date().toJSON(), Date.now(), Math.random(), globalThis.crypto.randomUUID(), L.uid('s'), L.D.nid()];
    };
    const a = read('a'), b = read('b');
    const assert = require('node:assert/strict');
    assert.deepEqual(a, read('a'));
    assert.notEqual(a[4], b[4]);
    assert.equal(new Date(42).getTime(), 42);
    assert.ok(new Date() instanceof Date);
  `], { encoding: 'utf8' });
  assert.equal(r.status, 0, r.stderr);
});

test('nested saves compare member bytes, names and order, ignoring ZIP timestamps', async t => {
  const dir = mkdtempSync(path.join(os.tmpdir(), 'same-saves-'));
  t.after(() => rmSync(dir, { recursive: true, force: true }));
  const [a, b] = ['a', 'b'].map(s => path.join(dir, s));
  const compare = () => compareSaves(a, b);
  assert.throws(compare, /ENOENT/);
  for (const d of [a, b]) mkdirSync(path.join(d, 'text-undo'), { recursive: true });
  assert.throws(compare, /Empty save tree/);
  const save = async (folder, entries) => {
    const blob = await L.zip.write(entries.map(([name, data]) => ({ name, data })));
    const bytes = Buffer.from(await blob.arrayBuffer());
    if (folder === b) bytes[10] ^= 1;
    writeFileSync(path.join(folder, 'text-undo', 'a.docx'), bytes);
  };
  const x = ['x', '123'], y = ['y', 'test'];
  await save(a, [x, y]);
  await save(b, [x, y]);
  assert.equal(compare().same, 1);
  await save(b, [y, x]);
  assert.equal(compare().changed[0].order, true);
  await save(b, [['x', '321'], ['z', 'test']]);
  assert.deepEqual(compare().changed[0], { file: 'text-undo/a.docx', changed: ['x'], removed: ['y'], added: ['z'] });
  writeFileSync(path.join(a, 'lost.xlsx'), '...');
  assert.deepEqual(compare().removed, ['lost.xlsx']);
  writeFileSync(path.join(b, 'lost.xlsx'), '...');
  assert.match(compare().changed.find(f => f.file === 'lost.xlsx').unreadable, /zip/i);
});
