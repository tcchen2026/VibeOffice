import { test } from 'node:test';
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import site from '../tools/test-public.cjs';
import { scripts } from '../tools/scripts.mjs';

const { files, problems, names } = scripts(site());
test('each classic script parses on its own', () => {
  for (const f of files) execFileSync(process.execPath, ['--check', site(f)]);
});
test('page scripts, dynamic loaders and L members are accounted for and in order', () => {
  assert.deepEqual(problems, []);
  for (const app of ['quire', 'ledger', 'lectern']) assert.ok(names[app]?.length);
});
test('the generated Ledger page is current', () => {
  execFileSync('python3', ['tools/ledger/build/make.py', '--check']);
});
