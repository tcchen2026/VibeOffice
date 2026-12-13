import { test } from 'node:test';
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';

test('file tables reject inherited keys and XML writers escape computed attributes', () => {
  const findings = execFileSync(process.execPath, ['--expose-internals', 'tests/hostile/source-check.cjs'], { encoding: 'utf8' });
  assert.deepEqual(JSON.parse(findings), []);
});
