// Internal worker for tools/unchanged.mjs. Run in the environment set up by older.mjs
// (or directly for the working tree). Each browser owns its tab. Only the parent serves the site.
import fs from 'node:fs';
import path from 'node:path';
import { createHash } from 'node:crypto';
import { spawn } from 'node:child_process';
import { ensureChromium } from '../../tests/lib/input.mjs';
import { renderDigests } from './render-digests.mjs';
import { ensureServer } from './cdp.mjs';

export const apps = {
  quire: ['word', /\.do[ct][xm]$/i, 'tests/quire/corpus.mjs'],
  lectern: ['powerpoint', /\.p(?:pt|ps|ot)[xm]$/i, 'tests/lectern/lossless.mjs'],
  ledger: ['excel', /\.xl[st][xm]$/i, 'tests/ledger/corpus.js'],
};
const common = ['text', 'format', 'geometry', 'duplicate', 'delete-object'];
const extra = { quire: [], lectern: ['insert-slide', 'delete-slide'],
  ledger: ['insert-row', 'delete-row', 'insert-column', 'delete-column', 'rename-sheet', 'delete-sheet'] };
export const scenarios = (app, edit) => ['save', 'repeat', ...edit ? [...common, ...extra[app]] : []];
export const corpora = process.env.VO_CORPORA || '/work/corpora';
export function inputs(app, every) {
  const [folder, ext] = apps[app], source = path.resolve(corpora, folder);
  const files = fs.readdirSync(source).filter(f => ext.test(f)).sort().filter((_, i) => !(i % every));
  if (!files.length) throw new Error('No input files in ' + source);
  return files.map(file => {
    const full = path.join(source, file), bytes = fs.readFileSync(full);
    return { file, full, size: bytes.length, sha256: createHash('sha256').update(bytes).digest('hex') };
  });
}

export function run(args) {
  return new Promise((resolve, reject) => {
    const child = spawn(process.execPath, args, { stdio: 'inherit' });
    const stop = () => child.kill();
    process.once('SIGINT', stop); process.once('SIGTERM', stop);
    child.on('error', reject);
    child.on('close', (code, signal) => {
      process.off('SIGINT', stop); process.off('SIGTERM', stop);
      if (code === 0) resolve();
      else reject(new Error(args[0] + ' exited with ' + (signal || code)));
    });
  });
}

async function collect(dir, app, every, edit, jobs) {
  const files = inputs(app, every), list = scenarios(app, edit);
  const ledger = app === 'ledger', shards = Math.min(files.length, ledger ? 1 : jobs);
  fs.mkdirSync(dir, { recursive: true });
  const saved = path.join(dir, 'saved');
  const chunks = Array.from({ length: shards }, (_, i) => {
    const base = path.join(dir, 'worker-' + i);
    const source = files.filter((_, j) => j % shards === i).map(f => f.full).join('\n') + '\n';
    if (fs.existsSync(base + '.txt') && fs.readFileSync(base + '.txt', 'utf8') !== source)
      throw new Error('Input list changed for ' + base);
    fs.writeFileSync(base + '.txt', source);
    return base;
  });
  const results = await Promise.allSettled(chunks.map(base => run([apps[app][2], base + '.txt', base + '.jsonl',
    '--save', saved, '--deterministic', '--resume', '--scenarios', list.join(','), ...ledger ? ['--jobs', String(jobs)] : []])));
  // Corpus drivers also exit 1 for malformed inputs. Require a row for every attempt,
  // and distinguish errors in the harness from errors opening a particular document.
  const rows = chunks.flatMap(base => fs.readFileSync(base + '.jsonl', 'utf8').trim().split('\n').map(line => JSON.parse(line)));
  if (rows.length !== files.length * list.length || (!rows.some(r => r.status === 'failed') && results.some(r => r.status === 'rejected')))
    throw new Error('Incomplete corpus run in ' + dir);
  await finish(dir, app, files, rows);
}

// A driver timeout is not a document failure. Retry it in a fresh process/tab, without
// concurrent siblings. Keep the worker log including the timeout for diagnosis.
export async function finish(dir, app, files, rows) {
  const byName = new Map(files.map(f => [f.file, f.full]));
  for (const [i, row] of rows.entries()) {
    if (row.status !== 'failed' || row.phase || !/^(?:timeout|Runtime.evaluate timed out)$/.test(row.error)) continue;
    const output = path.join(dir, 'retry-' + i + '.jsonl');
    const args = [apps[app][2], byName.get(row.file), output, '--save', path.join(dir, 'saved'), '--deterministic',
      '--scenarios', row.scenario, '--timeout', '600000'];
    console.error('Retrying', row.file, row.scenario);
    try { await run(args); } catch (e) { if (!fs.existsSync(output)) throw e; }
    const retry = JSON.parse(fs.readFileSync(output, 'utf8'));
    if (retry.file !== row.file || retry.scenario !== row.scenario || retry.sha256 !== row.sha256)
      throw new Error('Retry did not match ' + row.file);
    rows[i] = retry;
  }
  fs.writeFileSync(path.join(dir, 'rows.jsonl'), rows.map(r => JSON.stringify(r) + '\n').join(''));
}

if (import.meta.main) {
  const [dir, app, every, mode, jobs] = process.argv.slice(2);
  const browser = app !== 'ledger' || mode === 'render';
  if (browser) await ensureChromium();
  const stop = browser && await ensureServer();
  try {
    if (mode === 'render') await renderDigests(dir, app, inputs(app, +every), +jobs);
    else await collect(dir, app, +every, mode === 'edit', +jobs);
  }
  finally { if (browser) stop(); }
}
