// Time application startup and the Ledger reader/writer on a workbook with an uncompressed
// 30 MiB worksheet. Run through tools/older.mjs REV --exec node tools/ooxml/benchmark.mjs
// for an older revision. The corpus report separately times the largest real input per app.
import { ensureServer, openPage } from './cdp.mjs';
import { ensureChromium } from '../../tests/lib/input.mjs';
import { createRequire } from 'node:module';
import { createHash } from 'node:crypto';
import fs from 'node:fs';

async function workbook(L) {
  const wb = new L.model.Workbook();
  wb.addSheet('Benchmark').cell(0, 0).v = 1;
  const files = await L.zip.read(await L.xlsxWrite.bytes(wb, { type: 'xlsx' }));
  const parts = [], limit = 30 * 1024 * 1024;
  const text = 'The quick brown fox jumps over the lazy dog. '.repeat(5);
  const end = '</sheetData></worksheet>';
  const rows = ['<worksheet xmlns="' + L.opc.NS.s + '"><sheetData>'];
  let length = rows[0].length + end.length;
  for (let i = 1; ; i++) {
    const row = `<row r="${i}"><c r="A${i}" t="inlineStr"><is><t>${text}${i}</t></is></c></row>`;
    if (length + row.length > limit) break;
    rows.push(row);
    length += row.length;
  }
  const count = rows.length - 1;
  rows.push(' '.repeat(limit - length), end);
  for (const [name, entry] of files) {
    const data = name === 'xl/worksheets/sheet1.xml' ? rows.join('') : await entry.bytes();
    parts.push({ name, data, store: true });
  }
  return { count, xmlBytes: limit, bytes: new Uint8Array(await (await L.zip.write(parts)).arrayBuffer()) };
}

await ensureChromium();
const stop = await ensureServer();
const startup = {};
try {
  for (const app of ['quire', 'ledger', 'lectern']) {
    const start = performance.now();
    const page = await openPage(app, { persistence: false, automated: true });
    startup[app] = performance.now() - start;
    await page.close();
  }
} finally { stop(); }

const require = createRequire(import.meta.url);
const reset = require('./repeatable.js').install();
const L = require('../../tests/ledger/load.js');
reset('benchmark');
const { bytes, count, xmlBytes } = await workbook(L);
const start = performance.now();
const wb = await L.xlsxRead.read(bytes);
const read = performance.now();
const output = await L.xlsxWrite.bytes(wb, { type: 'xlsx' });
const saved = performance.now();
if (wb.sheets[0].maxR !== count - 1) throw new Error('Incomplete input');
const report = { startupMs: startup, workbook: { rows: count, xmlBytes, bytes: bytes.length,
  sha256: createHash('sha256').update(bytes).digest('hex'), readMs: read - start, saveMs: saved - read,
  savedBytes: output.length, peakRSSKiB: process.resourceUsage().maxRSS } };
console.log(JSON.stringify(report, null, 2));
if (process.argv[2]) fs.writeFileSync(process.argv[2], JSON.stringify(report, null, 2) + '\n');
