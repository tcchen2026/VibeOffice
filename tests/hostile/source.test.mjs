import { test } from 'node:test';
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';

test('document lookups cannot pick up inherited object members', () => {
  const findings = execFileSync(process.execPath, ['--expose-internals', 'tests/hostile/source-check.cjs'], { encoding: 'utf8' });
  assert.deepEqual(JSON.parse(findings), []);
});
