import { test } from 'node:test';
import assert from 'node:assert/strict';
import { mkdtempSync, mkdirSync, rmSync, writeFileSync } from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { spawnSync } from 'node:child_process';
import { checkRun, changes } from '../../tools/unchanged.mjs';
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
    let diagramId = 0;
    global.L = { D: { nid() {} }, smartart: { newId: () => ++diagramId } };
    const read = key => {
      reset(key);
      return [Date(), new Date().toJSON(), Date.now(), Math.random(), globalThis.crypto.randomUUID(), L.uid('s'), L.D.nid(), L.smartart.newId()];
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


test('matching results still require every input, every scenario and every expected output', t => {
  const dir = mkdtempSync(path.join(os.tmpdir(), 'corpus-rows-'));
  t.after(() => rmSync(dir, { recursive: true, force: true }));
  const file = 'a.docx', sha256 = '0'.repeat(64);
  const row = { file, sha256, scenario: 'text', attempted: true, status: 'ok', losses: [], model: 'a'.repeat(64) };
  const check = (...rows) => {
    writeFileSync(path.join(dir, 'rows.jsonl'), rows.map(r => JSON.stringify(r)).join('\n'));
    return checkRun(dir, [{ file, sha256 }], ['text']);
  };
  const add = scenario => {
    mkdirSync(path.join(dir, 'saved', scenario), { recursive: true });
    writeFileSync(path.join(dir, 'saved', scenario, file), 'fixture');
  };
  add('text');
  assert.throws(() => check(row), /missing undo/);
  add('text-undo');
  assert.throws(() => check(row), /missing redo/);
  add('text-redo');
  assert.throws(() => check(row, row), /duplicate/);
  assert.throws(() => check({ ...row, sha256: 'b'.repeat(64) }), /stale/);
  assert.throws(() => check({ ...row, model: undefined }), /missing model/);
  assert.throws(() => check({ ...row, status: 'failed', error: 'timeout', losses: undefined }), /driver failure/);
  const before = check(row);
  assert.equal(before.saves, 3);
  assert.deepEqual(changes(before.rows, check({ ...row, ms: 5 }).rows), []);
  assert.deepEqual(changes(before.rows, check({ ...row, model: sha256, losses: ['lost'] }).rows),
    [{ file: 'text/a.docx', changed: ['model', 'losses'] }]);
});

test('a repeated shared string larger than the JS serialization limit still contributes to the digest', async () => {
  const text = 'x'.repeat(1024 * 1024);
  const cells = Array(525).fill(text);
  const before = await repeatable.digest(cells);
  cells[524] = text + '!';
  assert.notEqual(await repeatable.digest(cells), before);
});
