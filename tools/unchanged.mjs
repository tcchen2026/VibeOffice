// Compare public/ at a revision with today's public/, with today's corpus drivers on both sides.
//   node tools/unchanged.mjs [REV] [quire|ledger|lectern] [--edit] [--render] [--every N] [--jobs N]
// Default save + repeat. --edit adds the app's edit, undo and redo scenarios.
// --render additionally compares the exact output of the browser renderers.
import fs from 'node:fs';
import path from 'node:path';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { isDeepStrictEqual } from 'node:util';
import { ensureChromium } from '../tests/lib/input.mjs';
import { scripts } from './scripts.mjs';
import { apps, inputs, scenarios, corpora, run } from './ooxml/run-saves.mjs';
import { compareSaves, inventory } from './ooxml/same-saves.mjs';

const git = (...args) => execFileSync('git', args, { encoding: 'utf8' }).trim();
const hash = s => createHash('sha256').update(s).digest('hex');
const json = (name, value) => fs.writeFileSync(name, JSON.stringify(value, null, 2) + '\n');
const rowsFile = dir => path.join(dir, 'rows.jsonl');
const key = row => row.scenario + '/' + row.file;
const hex = /^[a-f0-9]{64}$/;

export function checkRun(dir, files, cases) {
  const render = cases[0] === 'render';
  const remaining = new Map(files.flatMap(f => cases.map(c => [c + '/' + f.file, f.sha256])));
  const rows = new Map(), counts = { ok: 0, failed: 0, excluded: 0 };
  const saves = render ? new Set() : new Set(inventory(path.join(dir, 'saved')));
  const check = (ok, message) => { if (!ok) throw new Error(dir + ': ' + message); };
  for (const line of fs.readFileSync(rowsFile(dir), 'utf8').trim().split('\n')) {
    const row = JSON.parse(line), k = key(row);
    check(row.attempted === true && remaining.has(k) && remaining.get(k) === row.sha256, 'unexpected, duplicate or stale result ' + k);
    remaining.delete(k);
    check(Object.hasOwn(counts, row.status), 'unknown status ' + k);
    counts[row.status]++;
    if (!render) {
      check(Array.isArray(row.losses) && !row.consoleErrors && row.phase !== 'digest', 'driver failure ' + k + ' ' + (row.error || row.consoleErrors));
      if (row.status === 'ok' || row.phase !== 'read') check(hex.test(row.model), 'missing model ' + k);
      if (row.status !== 'ok') check(row.phase && row.error, 'missing failure reason ' + k);
      if (row.status === 'ok' || row.bytes) check(saves.has(k), 'missing save ' + k);
      if (row.status === 'ok' && row.scenario !== 'save') {
        for (const suffix of row.scenario === 'repeat' ? ['second'] : ['undo', 'redo'])
          check(saves.has(row.scenario + '-' + suffix + '/' + row.file), 'missing ' + suffix + ' for ' + k);
      }
    } else if (row.status === 'ok') check(hex.test(row.render), 'missing render ' + k);
    rows.set(k, row);
  }
  check(!remaining.size, remaining.size + ' missing attempts, first ' + remaining.keys().next().value);
  check(counts.ok, 'no successful attempts');
  for (const save of saves) {
    const base = save.replace(/-(second|undo|redo)\//, '/');
    check(rows.has(base), 'unexpected save ' + save);
  }
  return { rows, counts, saves: saves.size };
}

export function changes(left, right) {
  const differences = [];
  for (const [file, a] of left) {
    const b = right.get(file);
    if (!b) { differences.push({ file, missing: true }); continue; }
    const fields = ['status', 'phase', 'sha256', 'model', 'losses', 'changed', 'slides', 'expectedSlides', 'render', 'pages'];
    const changed = fields.filter(f => !isDeepStrictEqual(a[f], b[f]));
    // Locations in a stack trace move when code moves.
    if (a.error?.split('\n')[0] !== b.error?.split('\n')[0]) changed.push('error');
    if (changed.length) differences.push({ file, changed });
  }
  for (const file of right.keys()) if (!left.has(file)) differences.push({ file, added: true });
  return differences;
}

function timings(files, rows) {
  const largest = files.slice().sort((a, b) => b.size - a.size).find(f => rows.get('save/' + f.file)?.status === 'ok');
  const starts = [...rows.values()].map(r => r.startMs).filter(Number.isFinite).sort((a, b) => a - b);
  if (!largest) return;
  const { readMs, saveMs } = rows.get('save/' + largest.file);
  return { medianStartMs: starts[Math.floor(starts.length / 2)], largest: largest.file, bytes: largest.size, readMs, saveMs };
}

// Cache only complete baselines. Sampling, scenario sets, changed input bytes, driver code
// or a different execution environment cannot silently reuse an unrelated baseline.
export async function signature(sha, app, mode, files) {
  const drivers = ['tools/ooxml/scenarios.js', 'tools/ooxml/repeatable.js', 'tools/ooxml/run-saves.mjs',
    'tools/ooxml/corpus.mjs', 'tools/ooxml/cdp.mjs', 'tests/ledger/load.js', 'tests/ledger/corpus.js', apps[app][2]];
  if (mode === 'render') drivers.push('tools/ooxml/render-digests.mjs', 'tests/lib/lines.mjs');
  let chromium;
  if (app !== 'ledger' || mode === 'render') {
    await ensureChromium();
    chromium = (await (await fetch((process.env.CDP || 'http://127.0.0.1:9222') + '/json/version')).json()).Browser;
  }
  return hash(JSON.stringify([sha, app, mode, process.version, chromium, Intl.DateTimeFormat().resolvedOptions(),
    files.map(f => [f.file, f.sha256]), drivers.map(f => hash(fs.readFileSync(f)))]));
}

async function compare({ sha, app, every, mode, jobs, cache, output }) {
  const files = inputs(app, every), cases = mode === 'render' ? ['render'] : scenarios(app, mode === 'edit');
  const name = mode + (every > 1 ? '-every-' + every : '');
  const parent = path.join(cache, app);
  fs.mkdirSync(parent, { recursive: true });
  const stamp = await signature(sha, app, mode, files);
  let old = path.join(parent, name), current = path.join(output, app, name);
  const worker = dir => ['tools/ooxml/run-saves.mjs', dir, app, String(every), mode, String(jobs)];
  const reuse = dir => fs.existsSync(path.join(dir, 'signature')) && fs.readFileSync(path.join(dir, 'signature'), 'utf8') === stamp;
  if (fs.existsSync(old) && !reuse(old)) old += '-' + stamp.slice(0, 12);
  if (!reuse(old)) {
    const temp = fs.mkdtempSync(path.join(parent, name + '-partial-'));
    await run(['tools/older.mjs', sha, '--exec', process.execPath, ...worker(temp)]);
    checkRun(temp, files, cases);
    fs.writeFileSync(path.join(temp, 'signature'), stamp);
    fs.renameSync(temp, old);
  }
  console.log(app, mode, 'baseline', old);
  const before = checkRun(old, files, cases);
  await run(worker(current));
  const after = checkRun(current, files, cases);
  const rows = changes(before.rows, after.rows);
  const parts = mode === 'render' ? null : compareSaves(path.join(old, 'saved'), path.join(current, 'saved'));
  const differences = rows.length + (parts?.differences || 0);
  const summary = { app, mode, files: files.length, attempts: after.rows.size, saved: after.saves,
    before: before.counts, after: after.counts, differences };
  console.log(summary);
  return { ...summary, old, current, timings: { before: timings(files, before.rows), after: timings(files, after.rows) }, rows, parts };
}

async function main() {
  const args = process.argv.slice(2);
  const option = (name, fallback) => {
    const i = args.indexOf(name);
    const value = i < 0 ? fallback : Number(args.splice(i, 2)[1]);
    if (!Number.isSafeInteger(value) || value < 1) throw new Error(name + ' needs a positive integer');
    return value;
  };
  const every = option('--every', 1), jobs = option('--jobs', 3);
  const flag = name => args.includes(name) && !!args.splice(args.indexOf(name), 1);
  const edit = flag('--edit'), render = flag('--render');
  const app = Object.hasOwn(apps, args.at(-1)) ? args.pop() : null;
  if (args.length > 1 || args[0]?.startsWith('-')) throw new Error('Usage: node tools/unchanged.mjs [REV] [app] [--edit] [--render] [--every N] [--jobs N]');
  const revision = args[0] || (git('status', '--porcelain', '--', 'public') ? 'HEAD' : 'HEAD~1');
  const sha = git('rev-parse', '--short', revision + '^{commit}');
  const root = path.resolve(corpora, 'results'), cache = path.join(root, 'refactor-' + sha);
  fs.mkdirSync(root, { recursive: true });
  const output = fs.mkdtempSync(path.join(root, 'refactor-work-')), reportFile = path.join(output, 'report.json');
  console.log('Report:', reportFile);
  const report = { revision: sha, every, runs: [], differences: 0 };
  const tree = () => execFileSync('tools/ui-tested.sh', ['--hash'], { encoding: 'utf8' }).trim();
  report.public = tree();
  const archive = path.join('tmp', 'older', sha, 'public');
  if (!fs.existsSync(archive)) await run(['tools/older.mjs', sha, '--exec', process.execPath, '--version']);
  const previous = scripts(archive), now = scripts('public');
  if (now.problems.length) throw new Error(now.problems.join('\n'));
  report.namespace = {};
  for (const id of app ? [app] : Object.keys(apps)) {
    const a = previous.names[id], b = now.names[id];
    if (!isDeepStrictEqual(a, b)) {
      report.namespace[id] = { removed: a.filter(k => !b.includes(k)), added: b.filter(k => !a.includes(k)) };
      report.differences++;
    }
    for (const mode of [edit ? 'edit' : 'save', ...render ? ['render'] : []]) {
      const result = await compare({ sha, app: id, every, mode, jobs, cache, output });
      report.runs.push(result);
      report.differences += result.differences;
      json(reportFile, report);
    }
  }
  if (tree() !== report.public) throw new Error('public/ changed during the run');
  report.complete = true;
  json(reportFile, report);
  console.log(report.differences + ' differences. Report: ' + reportFile);
  if (report.differences) process.exitCode = 1;
}
if (import.meta.main) await main();
