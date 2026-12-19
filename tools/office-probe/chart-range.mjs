// Asks Excel on the test VM how it reads a range into chart series, for every range of
// tests/ledger/chart-range.cases.js, and says where its answers differ from that file: the reference the Chart
// Wizard is held to (tests/ledger/chart-range.test.js) can be measured again, or on another Excel.
// Each case gets a workbook of its own; the cells are entered as typed (Range.Formula, so "2026-01-01" is a date and
// "TRUE" a logical value in any UI language), a chart of the case's type is given the range with
// Chart.SetSourceData, and its PlotBy and SERIES formulas are read back.
//
//   node tools/office-probe/chart-range.mjs [--host win10] [--dir C:/vo] [--keep]
//
// The VM is the one of docs/testing.md (Office 2016 VM): signed in, reachable with `ssh win10`, Excel not running.
import { execFileSync } from 'node:child_process';
import { createRequire } from 'node:module';
import fs from 'node:fs';
import path from 'node:path';

const here = path.dirname(new URL(import.meta.url).pathname), repo = path.resolve(here, '../..');
const { CASES } = createRequire(import.meta.url)(path.join(repo, 'tests/ledger/chart-range.cases.js'));
const args = process.argv.slice(2);
const opt = (name, def) => { const i = args.indexOf(name); return i >= 0 ? args[i + 1] : def; };
const host = opt('--host', 'win10'), dir = opt('--dir', 'C:/vo').replace(/\/$/, '');
const TYPES = { col: 51, scatter: -4169 };   // xlColumnClustered, xlXYScatter

const q = (s) => "'" + String(s).replace(/'/g, "''") + "'";
const lines = [
  "$ErrorActionPreference = 'Stop'",
  '$xl = New-Object -ComObject Excel.Application',
  '$xl.Visible = $false',
  '$xl.DisplayAlerts = $false',
  'function Enter($ws, $r, $c, $text) { $ws.Cells.Item($r, $c).Formula = $text }',
  'function Read($n, $ws, $address, $type) {',
  '  $chart = $ws.ChartObjects().Add(300, 10, 300, 200).Chart',
  '  $chart.ChartType = $type',
  '  $chart.SetSourceData($ws.Range($address))',
  '  Write-Output ("== " + $n + " " + $chart.PlotBy)',
  '  foreach ($s in $chart.SeriesCollection()) { Write-Output ("   " + $s.Formula) }',
  '}',
  'try {',
  '  Write-Output ("Excel " + $xl.Version + " build " + $xl.Build)',
];
CASES.forEach(([, rows, address, , , kind], n) => {
  lines.push('  $wb = $xl.Workbooks.Add()', '  try {', '    $ws = $wb.Worksheets.Item(1)');
  rows.forEach((row, r) => row.forEach((v, c) => { if (v !== '') lines.push(`    Enter $ws ${r + 1} ${c + 1} ${q(v)}`); }));
  lines.push(`    Read ${n} $ws ${q(address)} (${TYPES[kind || 'col']})`,   // in parentheses: a number, also when negative
    `  } catch { Write-Output ("== ${n} FAILED " + $_.Exception.Message) } finally { $wb.Close($false) }`);
});
lines.push('} finally {', '  $xl.Quit()', '  [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)', '  [GC]::Collect(); [GC]::WaitForPendingFinalizers()', '}');

const tmp = path.join(repo, 'tmp/office-probe');
fs.mkdirSync(tmp, { recursive: true });
const script = path.join(tmp, 'chart-range.ps1');
fs.writeFileSync(script, lines.join('\r\n') + '\r\n');
const remote = (name) => `${dir}/probe-${name}`;
const ssh = (...cmd) => execFileSync('ssh', [host, ...cmd], { encoding: 'utf8', timeout: 300000 });
execFileSync('scp', ['-q', path.join(here, 'run.ps1'), `${host}:${remote('run.ps1')}`]);
execFileSync('scp', ['-q', script, `${host}:${remote('chart-range.ps1')}`]);
let out;
try { out = ssh('powershell.exe', '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', remote('run.ps1'), '-Script', remote('chart-range.ps1'), '-Timeout', '240'); }
finally { if (!args.includes('--keep')) { try { ssh('cmd.exe', '/c', `del ${['run.ps1', 'chart-range.ps1', 'chart-range.out'].map((f) => remote(f).replace(/\//g, '\\')).join(' ')}`); } catch (e) { /* nothing left to remove */ } } }
fs.writeFileSync(path.join(tmp, 'chart-range.out'), out);

/* Excel's answers, by case */
const answers = new Map();
let cur = null, version = '';
for (const line of out.split(/\r?\n/)) {
  const head = /^== (\d+) (.*)$/.exec(line);
  if (head) { cur = { plotBy: head[2], series: [] }; answers.set(+head[1], cur); }
  else if (/^ {3}=SERIES/.test(line) && cur) cur.series.push(line.trim());
  else if (/^Excel /.test(line)) version = line.trim();
}
let differ = 0;
CASES.forEach(([what, , address, plotBy, series], n) => {
  const a = answers.get(n);
  const same = a && a.plotBy === String(plotBy) && JSON.stringify(a.series) === JSON.stringify(series);
  if (same) return;
  differ++;
  console.log(`${what} (${address})`);
  console.log(`  the cases: PlotBy ${plotBy}\n    ${series.join('\n    ')}`);
  console.log(a ? `  Excel:     PlotBy ${a.plotBy}\n    ${a.series.join('\n    ')}` : '  Excel:     no answer');
});
console.log(`${version || 'Excel (version not read)'}: ${CASES.length - differ} of ${CASES.length} ranges read as the cases say${differ ? `, ${differ} differ` : ''} (answers in tmp/office-probe/chart-range.out)`);
process.exit(differ ? 1 : 0);
