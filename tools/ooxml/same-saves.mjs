// Compare two corpus --save trees, including repeat-second, undo and redo.
//   node tools/ooxml/same-saves.mjs A B
// Use a reader independent of public/common/zip.js. A change to the suite's reader
// must not hide a writer regression (e.g. two member names aliased as one).
import fs from 'node:fs';
import path from 'node:path';
import { spawnSync } from 'node:child_process';

export function inventory(dir) {
  const files = [];
  function visit(base) {
    for (const entry of fs.readdirSync(path.join(dir, base), { withFileTypes: true })) {
      const file = path.join(base, entry.name);
      if (entry.isDirectory()) visit(file);
      else if (entry.isFile()) files.push(file);
      else throw new Error('Unexpected entry ' + file);
    }
  }
  visit('');
  if (!files.length) throw new Error('Empty save tree: ' + dir);
  return files.sort();
}

export function compareSaves(a, b) {
  const left = new Set(inventory(a)), right = new Set(inventory(b));
  const removed = [...left].filter(f => !right.has(f)), added = [...right].filter(f => !left.has(f));
  const both = [...left].filter(f => right.has(f));
  const result = spawnSync('python3', [path.join(import.meta.dirname, 'saved-parts.py'), a, b],
    { input: JSON.stringify(both), encoding: 'utf8', maxBuffer: 128 * 1024 * 1024 });
  if (result.status !== 0) throw result.error || new Error(result.stderr || 'Part comparison interrupted');
  const changed = JSON.parse(result.stdout);
  return { same: both.length - changed.length, differences: removed.length + added.length + changed.length, removed, added, changed };
}

if (import.meta.main) {
  if (process.argv.length !== 4) throw new Error('Usage: node tools/ooxml/same-saves.mjs A B');
  const result = compareSaves(...process.argv.slice(2));
  console.log(JSON.stringify(result, null, 2));
  if (result.differences) process.exitCode = 1;
}
