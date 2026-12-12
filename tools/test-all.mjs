// Run every Node test file, one file at a time so browser tests keep focus.
//   node tools/test-all.mjs [--dry] [--no-ui]
// --no-ui omits tests/ui/ when tools/ui-full.mjs is being run separately to record it.
import fs from 'node:fs';
import { spawn } from 'node:child_process';
import { ensureChromium } from '../tests/lib/input.mjs';
import { ensureServer } from './ooxml/cdp.mjs';

const args = process.argv.slice(2);
if (args.some(a => !['--dry', '--no-ui'].includes(a))) throw new Error('Usage: node tools/test-all.mjs [--dry] [--no-ui]');
const files = fs.globSync(['tests/**/*.test.{js,mjs}', 'DLNAnything/tests/**/*.test.{js,mjs}'])
  .filter(f => !args.includes('--no-ui') || !f.startsWith('tests/ui/')).sort();
if (!files.length) throw new Error('No test files found');
console.log(files.length + ' test files');
if (args.includes('--dry')) console.log(files.join('\n'));
else {
  await ensureChromium();
  const stop = await ensureServer();
  try {
    const p = spawn(process.execPath, ['--test', '--test-concurrency=1', ...files], { stdio: 'inherit' });
    for (const signal of ['SIGINT', 'SIGTERM']) process.once(signal, () => p.kill(signal));
    process.exitCode = await new Promise((resolve, reject) => {
      p.on('error', reject);
      p.on('close', code => resolve(code ?? 1));
    });
  } finally { stop(); }
}
