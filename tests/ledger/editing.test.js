// Range metadata through the same operations used by the grid, including undo and redo.
const { test } = require('node:test');
const assert = require('node:assert/strict');
const path = require('node:path');
const L = require('./load');
const root = process.env.VO_TEST_PUBLIC || path.resolve(__dirname, '../../public');
L.N = s => s;
L.t = (s, ...args) => s.replace(/\{(\d+)\}/g, (_, n) => args[n]);
for (const script of ['layout', 'xchart', 'ops', 'clipboard']) require(path.join(root, 'ledger/js', script));
const { model: M, formula: F, ops: O, clip: CL } = L;
const range = F.parseRange;
const refs = entries => entries.flatMap(x => x.ranges || [x.ref]).map(F.rangeName);
function book() {
  const wb = new M.Workbook(), sh = wb.addSheet('Data'), other = wb.addSheet('Report');
  let sheet = sh, sel;
  const select = (s, rg) => { sheet = s; sel = { r: rg.r1, c: rg.c1, active: 0, ranges: [rg] }; };
  L.grid = { sheet: () => sheet, sel: () => sel, selectedObject() {}, state: {}, paint() {}, guardProtect() {}, selectRange: rg => select(sheet, rg) };
  L.app = { status() {} };
  const copy = (s, rg, cut) => {
    const data = {};
    select(s, rg); CL.copy({ clipboardData: { setData: (k, v) => { data[k] = v; } } }, cut);
    CL.clearMarquee(); return data;
  };
  return { wb, sh, other, select, copy };
}
function chart(sh, ref) {
  sh.drawings.push({ kind: 'chart', anchor: { type: 'abs' }, chart: { refs: [ref], series: [{ valRef: ref }] } });
}
test('Sort Warning finds the whole list, ignoring formatting and stopping at empty rows and columns', () => {
  const { sh } = book();
  sh.cell(0, 1).v = 'Weekly report';
  sh.cell(2, 1).v = 'Hours';
  for (let r = 3; r < 1505; r++) sh.cell(r, 1).v = r;
  sh.cell(4, 2).s = 1;
  sh.cell(4, 4).v = 'Separate list';
  sh.cell(1506, 1).v = 'Total';
  assert.equal(O.sortExpansion(sh, range('B:B')), null);
  sh.cell(10, 2).f = 'B11*2';
  assert.deepEqual(O.sortExpansion(sh, range('B:B')), { range: range('B3:C1505'), header: true });
  assert.deepEqual(O.sortExpansion(sh, range('B4:B1505')), { range: range('B3:C1505'), header: true });
  assert.equal(O.sortExpansion(sh, range('B4')), null);
  assert.equal(O.sortExpansion(sh, range('B4:C1505')), null);
});

test('Sort Warning respects list headers, totals and AutoFilter boundaries', () => {
  const { wb, sh } = book();
  for (let r = 0; r < 6; r++) for (let c = 0; c < 4; c++) sh.cell(r, c).v = 'Text';
  sh.autoFilter = { ref: range('A1:C5'), cols: [] };
  assert.deepEqual(O.sortExpansion(sh, range('B2:B5')), { range: range('A1:C5'), header: true });
  sh.autoFilter = null;
  assert.deepEqual(O.sortExpansion(sh, range('B2:B6')), { range: range('A1:D6'), header: true });
  wb.tables.push({ sheet: sh, ref: range('A1:C6'), totals: true, header: false });
  assert.deepEqual(O.sortExpansion(sh, range('C1:C5')), { range: range('A1:C5'), header: false });
});

test('Sort moves hyperlink destinations in rows and columns, including a link crossing the selection', () => {
  for (const byCols of [false, true]) {
    const { wb, sh } = book();
    for (let i = 0; i < 3; i++) sh.cell(byCols ? 0 : i, byCols ? i : 0).v = [2, 3, 1][i];
    const link = (ref, target) => ({ ref: range(ref), target, display: 'stale' });
    sh.links = [link(byCols ? 'A2:A3' : 'B1:C1', 'two'), link(byCols ? 'C2' : 'B3', 'one')];
    O.sort(sh, range(byCols ? 'A1:C2' : 'A1:B3'), [{ index: 0 }], { byCols });
    const dest = addr => sh.links.find(l => M.rangeContains(l.ref, range(addr).r1, range(addr).c1));
    assert.equal(dest(byCols ? 'A2' : 'B1').target, 'one');
    assert.equal(dest('B2').target, 'two');
    assert.equal(dest('B2').display, undefined);
    assert.equal(dest(byCols ? 'A3' : 'C1').target, 'two');
    wb.undo.undo(); assert.equal(sh.links[0].display, 'stale');
  }
});
test('Copy/Paste takes a snapshot of a ranged link and replaces only the covered destination', () => {
  const { wb, sh, other, select, copy } = book();
  sh.cell(0, 0).v = 'Open'; sh.links.push({ ref: range('A1:B2'), target: 'source' });
  copy(sh, range('A1:A2')); sh.links[0].target = 'changed later';
  other.links.push({ ref: range('D4:F4'), target: 'original' });
  select(other, range('E4')); CL.pasteInternal({});
  assert.deepEqual(other.links.map(l => [F.rangeName(l.ref), l.target]), [['D4', 'original'], ['F4', 'original'], ['E4:E5', 'source']]);
  wb.undo.undo(); assert.deepEqual(refs(other.links), ['D4:F4']);
});
test('Cut and drag move ranges, names and chart series between sheets, and invalidate overwritten cell references', () => {
  const { wb, sh, other } = book(), report = wb.addSheet('Summary');
  sh.cell(0, 0).v = 1; sh.cell(1, 0).v = 2;
  sh.links = [{ ref: range('A1:A3'), target: 'keep' }];
  sh.dv = [{ ranges: [range('A1:A2')], type: 'whole', f1: '1' }];
  sh.cf = [{ ranges: [range('A1:A3')], rules: [{ type: 'expression', f: ['1'] }] }];
  other.dv = [{ ranges: [range('C1:C4')], type: 'whole', f1: '9' }];
  wb.names.push({ name: 'Total', ref: 'Data!$A$1:$A$2' });
  chart(report, 'Data!$A$1:$A$2'); report.cell(0, 0).f = 'Report!C2*2';
  CL.moveRange(sh, range('A1:A2'), range('C2:C3'), false, other);
  assert.deepEqual(refs(sh.links), ['A3']); assert.deepEqual(refs(other.links), ['C2:C3']);
  assert.deepEqual(refs(sh.cf), ['A3']); assert.deepEqual(refs(other.cf), ['C2:C3']);
  assert.deepEqual(refs(sh.dv), []); assert.deepEqual(refs(other.dv), ['C1', 'C4', 'C2:C3']);
  assert.equal(wb.names[0].ref, 'Report!$C$2:$C$3');
  assert.equal(report.drawings[0].chart.series[0].valRef, wb.names[0].ref);
  assert.match(report.get(0, 0).f, /#REF!/);
  wb.undo.undo(); assert.deepEqual(refs(sh.cf), ['A1:A3']); assert.equal(report.drawings[0].chart.refs[0], 'Data!$A$1:$A$2');
  wb.undo.redo(); assert.deepEqual(refs(other.links), ['C2:C3']); assert.equal(report.drawings[0].chart.refs[0], wb.names[0].ref);
});
test('Insert and Delete Cells move links, validation, CF, names and chart ranges beyond the last used cell', () => {
  const { wb, sh, other } = book(); sh.cell(0, 0).v = 1;
  sh.links = [{ ref: range('C2'), location: 'A1' }];
  sh.cf = [{ ranges: [range('C2')], rules: [] }]; sh.dv = [{ ranges: [range('C2')] }];
  wb.names.push({ name: 'Price', ref: 'Data!$C$2' }); chart(other, 'Data!$C$2:$D$2');
  O.shiftCells(sh, range('B2'), 'right', true);
  for (const records of [sh.links, sh.cf, sh.dv]) assert.deepEqual(refs(records), ['D2']);
  assert.equal(wb.names[0].ref, 'Data!$D$2'); assert.equal(other.drawings[0].chart.refs[0], 'Data!$D$2:$E$2');
  O.shiftCells(sh, range('D2'), 'left', false);
  for (const records of [sh.links, sh.cf, sh.dv]) assert.deepEqual(refs(records), []);
  assert.match(wb.names[0].ref, /#REF!/); wb.undo.undo(); assert.deepEqual(refs(sh.cf), ['D2']);
});
test('Undo and redo restore chart references on the edited sheet and on another sheet', () => {
  const { wb, sh, other } = book();
  chart(sh, 'Data!$B$1:$B$4'); chart(other, 'Data!$B$1:$B$4');
  for (const [axis, at, n, changed] of [['r', 1, 1, 'Data!$B$1:$B$5'], ['c', 0, -1, 'Data!$A$1:$A$4']]) {
    const check = expected => { for (const s of [sh, other]) { const ch = s.drawings[0].chart; assert.deepEqual(ch.refs, [expected]); assert.equal(ch.series[0].valRef, expected); } };
    O.insertLines(sh, axis, at, n); check(changed);
    wb.undo.undo(); check('Data!$B$1:$B$4'); wb.undo.redo(); check(changed); wb.undo.undo();
  }
});
test('Filtered clipboard compresses rows in every flavour and preserves formula origins and attached metadata', () => {
  const { sh, other, copy, select } = book();
  for (const [r, value] of ['Ready', 'Waitlist', 'Hand-hidden', 'Delivery'].entries()) sh.cell(r, 0).v = value;
  Object.assign(sh.rows[1], { filtered: true, hidden: true }); sh.rows[2].hidden = true; sh.rows[3].ht = 37;
  sh.cell(3, 1).f = 'A4'; sh.comments.set(M.key(3, 0), { r: 3, c: 0, text: 'last' });
  sh.dv.push({ type: 'list', ranges: [range('B2:B4')] }); sh.merges.push(range('C1:C3')); sh.cell(0, 2).v = 'Merged';
  const data = copy(sh, { r1: 0, c1: 0, r2: 3, c2: M.MAXC - 1 });
  for (const mime of ['text/plain', 'text/html']) { assert.ok(data[mime]?.includes('Hand-hidden'), mime); assert.ok(!data[mime].includes('Waitlist')); }
  assert.match(data['text/html'], /rowspan="2"/); select(other, range('A8')); CL.pasteInternal({});
  assert.deepEqual([7, 8, 9].map(r => other.val(r, 0)), ['Ready', 'Hand-hidden', 'Delivery']);
  assert.equal(other.get(9, 1).f, 'A10'); assert.equal(other.comments.get(M.key(9, 0)).text, 'last');
  assert.deepEqual(refs(other.dv), ['B9:B10']); assert.equal(F.rangeName(other.merges[0]), 'C8:C9'); assert.equal(other.rows[9].ht, 37);
});
test('Filtered destinations: Delete, text paste and Undo use the same rows as Copy', () => {
  const { wb, sh, select, copy } = book();
  const area = range('C3:C9'), names = ['Grace','Eli','Cara','Henry','Amy','Dana','Finn'];
  names.forEach((name, i) => { sh.cell(i + 2, 2).v = name; });
  for (const r of [3,5]) Object.assign(sh.rows[r], { hidden: true, filtered: true });
  sh.rows[7].hidden = true; // Hand-hidden rows remain part of the selection.
  const values = () => names.map((_, i) => sh.val(i + 2, 2) ?? null);
  const data = copy(sh, area);
  assert.equal(data['text/plain'], 'Grace\r\nCara\r\nAmy\r\nDana\r\nFinn\r\n');
  O.clear(sh, [area], 'contents');
  assert.deepEqual(values(), [null,'Eli',null,'Henry',null,null,null]);
  wb.undo.undo(); assert.deepEqual(values(), names);
  select(sh, area); CL.pasteText('Kelly\nLin\nMarvin\nNoah\nOlivia');
  const expected = ['Kelly','Eli','Lin','Henry','Marvin','Noah','Olivia'];
  assert.deepEqual(values(), expected);
  wb.undo.undo(); assert.deepEqual(values(), names);
  wb.undo.redo(); assert.deepEqual(values(), expected);
  select(sh, area); CL.pasteText('New');
  assert.deepEqual(values(), ['New','Eli','New','Henry','New','New','New']);
});

test('Filtered destinations: internal paste maps formulas, links and validation to visible rows only', () => {
  const { wb, sh, other, select, copy } = book();
  for (let r = 0; r < 3; r++) sh.cell(r, 0).f = 'B' + (r + 1);
  sh.links = [{ ref: range('A1:A3'), target: 'source' }];
  sh.dv = [{ type: 'whole', ranges: [range('A1:A3')] }];
  other.cell(3, 2).v = 'Hidden'; Object.assign(other.rows[3], { filtered: true, hidden: true });
  other.links = [{ ref: range('C3:C6'), target: 'existing' }];
  other.dv = [{ type: 'list', ranges: [range('C3:C6')] }];
  copy(sh, range('A1:A3')); select(other, range('C3')); CL.pasteInternal({});
  assert.deepEqual([2,3,4,5].map(r => other.get(r, 2)?.f || other.val(r, 2)), ['D3','Hidden','D5','D6']);
  assert.deepEqual(refs(other.links), ['C4','C3','C5:C6']);
  assert.equal(other.links[0].target, 'existing');
  assert.deepEqual(refs(other.dv), ['C4','C3','C5:C6']);
  wb.undo.undo(); assert.deepEqual(refs(other.links), ['C3:C6']);
  assert.deepEqual(refs(other.dv), ['C3:C6']);
});

test('Filtered destinations: an oversized paste, split merge or move cannot overwrite the next record', () => {
  const { sh, other, select, copy } = book();
  for (let r = 0; r < 4; r++) other.cell(r, 0).v = 'Row ' + r;
  Object.assign(other.rows[1], { filtered: true, hidden: true });
  other.autoFilter = { ref: range('A1:A3'), cols: [] };
  sh.cell(0, 0).v = 'Merged'; sh.merges = [range('A1:A2')];
  const messages = [], ui = L.ui;
  L.ui = { msg: s => messages.push(s) };
  try {
    select(other, range('A1')); CL.pasteText('A\nB\nC');
    copy(sh, range('A1:A2')); select(other, range('A1:A3')); CL.pasteInternal();
    CL.moveRange(sh, range('A1:A2'), range('A1:A2'), false, other);
  } finally { L.ui = ui; }
  assert.deepEqual([0,1,2,3].map(r => other.val(r, 0)), ['Row 0','Row 1','Row 2','Row 3']);
  assert.equal(sh.val(0, 0), 'Merged');
  assert.deepEqual(other.merges, []);
  assert.equal(messages.length, 3);
});

test('Filtered destinations: a paste starting below the last hidden row stops before totals', () => {
  const { sh, select } = book();
  for (let r = 0; r < 5; r++) sh.cell(r, 0).v = 'Item ' + r;
  sh.cell(5, 0).v = 'Total';
  sh.autoFilter = { ref: range('A1:A5'), cols: [] };
  Object.assign(sh.rows[1], { filtered: true, hidden: true });
  const ui = L.ui;
  L.ui = { msg() {} };
  try {
    select(sh, range('A4:A5')); CL.pasteText('A\nB\nC');
    assert.deepEqual([3,4,5].map(r => sh.val(r, 0)), ['Item 3','Item 4','Total']);
    select(sh, range('A5')); CL.pasteText('A\nB');
    assert.equal(sh.val(5, 0), 'Total');
  } finally { L.ui = ui; }
});

test('Filtered rows also bound a paste beside the filter and protect the totals formula', () => {
  const { wb, sh, other, select, copy } = book();
  [10, 20, 30, 40].forEach((value, i) => { sh.cell(i + 1, 1).v = value; other.cell(i, 0).v = value + 1; });
  sh.cell(5, 1).f = 'SUM(B2:B5)';
  Object.assign(sh.rows[2], { filtered: true, hidden: true });
  const values = () => [1, 2, 3, 4].map(r => sh.val(r, 1)).concat(sh.get(5, 1).f);
  const before = values(), messages = [], ui = L.ui;
  L.ui = { msg: text => messages.push(text) };
  try {
    sh.autoFilter = { ref: range('A1:A5'), cols: [] };
    wb.tables.push({ sheet: sh, ref: range('E1:F4'), filter: { cols: [] } });
    select(sh, range('B2')); CL.pasteText('11\n22\n33\n44');
    assert.deepEqual(values(), before);
    select(sh, range('B2')); CL.pasteText('11\n22\n33');
    assert.deepEqual(values(), [11, 20, 22, 33, 'SUM(B2:B5)']);
    wb.undo.undo();
    assert.deepEqual(values(), before);

    // A table to the right. Even below the last excluded row the totals row is off limits.
    sh.autoFilter = null;
    wb.tables.push({ sheet: sh, ref: range('C1:D6'), totals: true, filter: { cols: [{ col: 0, values: ['Open'] }] } });
    copy(other, range('A1:A3')); select(sh, range('B4')); CL.pasteInternal();
    assert.deepEqual(values(), before);
    assert.equal(messages.length, 2);
    assert.equal(wb.undo.stack.length, 0);
    assert.equal(wb.undo.redoStack.length, 1);
    delete sh.rows[2].filtered; // Manually hidden rows still count.
    select(sh, range('B2')); CL.pasteText('11\n22\n33\n44');
    assert.deepEqual(values(), [11, 22, 33, 44, 'SUM(B2:B5)']);
  } finally { L.ui = ui; }
});

test('CSV and text same-format settings retain delimiter, text qualifier and BOM, including UTF-16', async () => {
  for (const [name, enc, bom] of [['stock.csv', 'utf8', ''], ['stock.txt', 'utf16le', '\ufeff']]) {
    const text = "Item;Place\r\nBolts;'North;West'\r\n";
    const wb = L.csv.importBytes(Buffer.from(bom + text, enc), name, { quote: "'" });
    const bytes = await L.csv.write(wb, wb.sheets[0], name.endsWith('.csv') ? ',' : '\t', wb.textImport).arrayBuffer();
    assert.equal(Buffer.from(bytes).toString(enc), bom + text);
    const fresh = Buffer.from(await L.csv.write(wb, wb.sheets[0], ',').arrayBuffer()).toString();
    assert.ok(fresh.startsWith('\ufeffItem,Place'));
  }
});
test('Cross-workbook copy renews sheet-owned data and reports unsupported features and incoming references on move', () => {
  const { wb, sh, other } = book(), dest = new M.Workbook(); dest.addSheet('Data');
  sh.comments.set(M.key(1, 1), { r: 1, c: 1, text: 'For review' });
  wb.dxfs = [{ nf: '0.00' }]; dest.dxfs = [{ nf: 'General' }];
  sh.cf = [{ ranges: [range('A1:B2')], rules: [{ type: 'expression', dxf: 0, f: ['1'] }] }];
  sh.dv = [{ type: 'list', ranges: [range('A2')] }]; sh.links = [{ ref: range('A2'), target: 'example' }];
  sh.defRowH = 28; sh.defColW = 16; sh.outline.below = false;
  wb.names.push({ name: 'OriginalRate', ref: 'Report!A1' });
  sh.cell(0, 0).f = 'OriginalRate+Report!A1'; other.cell(1, 0).f = 'Data!A1';
  chart(sh, 'Data!A1'); sh.drawings.push({ kind: 'picture' }); sh.sparklines = [{ items: [] }]; wb.tables.push({ sheet: sh, name: 'DataTable' });
  assert.match(O.sheetTransferWarnings([sh], false).join(' '), /Charts.*Pictures.*Tables.*Sparklines.*OriginalRate.*other sheets/);
  assert.ok(!O.sheetTransferWarnings([sh], false).join(' ').includes('#REF!'));
  assert.match(O.sheetTransferWarnings([sh], true).join(' '), /#REF!/);
  const copied = O.copyToWorkbook(sh, dest, 1);
  assert.deepEqual(copied.links, sh.links); assert.deepEqual(copied.dv, sh.dv);
  assert.equal(dest.dxfs[copied.cf[0].rules[0].dxf].nf, '0.00');
  assert.equal(copied.defRowH, 28); assert.equal(copied.defColW, 16); assert.equal(copied.outline.below, false);
  assert.equal(copied.comments.get(M.key(1, 1)).text, 'For review'); assert.notEqual(copied.comments.get(M.key(1, 1)), sh.comments.get(M.key(1, 1)));
});
test('Moved conditional and validation formulas, including thresholds on other sheets, follow their source and undo', () => {
  const { wb, sh, other } = book();
  for (let r = 0; r < 3; r++) sh.cell(r, 0).v = r * 5;
  sh.cf = [{ ranges: [range('A1:A3')], rules: [{ type: 'expression', f: ['A1>5'] }] }];
  sh.dv = [{ ranges: [range('A1:A3')], type: 'custom', f1: 'A1<100', f2: 'C1+1' }];
  other.cf = [{ ranges: [range('B1')], rules: [{ type: 'dataBar', bar: { cfvo: [{ type: 'formula', val: 'Data!A1' }] } }] }];
  other.dv = [{ ranges: [range('B1')], type: 'custom', f1: 'Data!C1', f2: 'Data!$A$2' }];
  CL.moveRange(sh, range('A1:A3'), range('C1:C3'), false);
  assert.equal(sh.cf[0].rules[0].f[0], 'C1>5'); assert.equal(sh.dv[0].f1, 'C1<100');
  assert.match(sh.dv[0].f2, /#REF!/);
  assert.equal(other.cf[0].rules[0].bar.cfvo[0].val, 'Data!C1');
  assert.match(other.dv[0].f1, /#REF!/); assert.equal(other.dv[0].f2, 'Data!$C$2');
  wb.undo.undo(); assert.equal(other.dv[0].f1, 'Data!C1'); assert.equal(other.cf[0].rules[0].bar.cfvo[0].val, 'Data!A1');
  wb.undo.redo(); assert.equal(sh.dv[0].f1, 'C1<100');
});
test('Inserting inside a validation, conditional format or hyperlink expands its range in either direction', () => {
  for (const [at, dir, area, expected] of [['A3', 'down', 'A1:A5', 'A1:A6'], ['C1', 'right', 'A1:E1', 'A1:F1']]) {
    const { sh } = book();
    sh.cf = [{ ranges: [range(area)], rules: [{ type: 'expression', f: ['A1>2'] }] }];
    sh.dv = [{ type: 'custom', ranges: [range(area)], f1: 'A1<100' }];
    sh.links = [{ ref: range(area), target: 'https://example.org' }];
    O.shiftCells(sh, range(at), dir, true);
    for (const entries of [sh.cf, sh.dv, sh.links]) assert.deepEqual(refs(entries), [expected]);
  }
});
test('Insert Cells above a conditional format shifts the formula with its first cell', () => {
  const { sh } = book();
  sh.cf = [{ ranges: [range('A2:A4')], rules: [{ type: 'expression', f: ['A2>2'] }] }];
  O.shiftCells(sh, range('A1'), 'down', true);
  assert.deepEqual(refs(sh.cf), ['A3:A5']); assert.equal(sh.cf[0].rules[0].f[0], 'A3>2');
});
test('Windows-1252 CSV preserves every representable byte and uses a UTF-8 BOM for new Unicode text', async () => {
  const input = Buffer.concat([Buffer.from('Name;Ort\r\nMüller;Köln\r\nEuro;', 'latin1'), Buffer.from([0x80, 0x91, 0x92, 13, 10])]);
  const wb = L.csv.importBytes(input, 'kunden.csv'), sh = wb.sheets[0];
  const save = async () => Buffer.from(await L.csv.write(wb, sh, ',', wb.textImport).arrayBuffer());
  assert.deepEqual(await save(), input);
  sh.cell(1, 0).v = '東京'; const bytes = await save(); assert.deepEqual([...bytes.subarray(0, 3)], [239, 187, 191]); assert.ok(bytes.toString().includes('東京;Köln'));
});
test('Automatic CSV import keeps apostrophes as data and a qualifier-free export protects delimiters', () => {
  const text = "id,note\r\n1,'N/A'\r\n2,'Tis the season, said Bob\r\n3,plain\r\n";
  const sh = L.csv.importBytes(Buffer.from(text), 'notes.csv').sheets[0];
  assert.equal(sh.maxR, 3); assert.equal(sh.val(1, 1), "'N/A'"); assert.equal(sh.val(2, 1), "'Tis the season");
  sh.cell(3, 1).v = 'use "a,b"'; assert.ok(L.csv.text(sh, ',', { quote: '' }).includes('"use ""a,b"""'));
});
test('Cross-workbook warnings identify sheet-owned PivotTables and slicers', () => {
  const { wb, sh, other } = book();
  wb.extra.pivots = { tables: [{ sheet: sh.id, name: 'Orders' }] }; sh.drawings = [{ slicerKeep: {} }];
  assert.deepEqual(O.sheetTransferWarnings([other], false), []);
  const message = O.sheetTransferWarnings([sh], false).join(' '); assert.match(message, /PivotTables/); assert.match(message, /Slicers/);
});

test('the undo history numbers each state: Undo and Redo come back to the same numbers, an edit makes a new one', () => {
  const { wb, sh } = book(), u = wb.undo, start = u.rev;
  const edit = v => { u.begin('Edit'); u.note(sh, 0, 0); sh.cell(0, 0).v = v; u.end(); return u.rev; };
  const one = edit(1), two = edit(2);
  assert.equal(new Set([start, one, two]).size, 3);
  u.undo(); assert.equal(u.rev, one);
  u.undo(); assert.equal(u.rev, start);
  u.redo(); assert.equal(u.rev, one);
  const three = edit(3);
  assert.ok(![start, one, two].includes(three), 'an edit after Undo is a state of its own');
  u.undo(); assert.equal(u.rev, one);
  u.redo(); assert.equal(u.rev, three);
  u.begin('Nothing'); u.end();
  assert.equal(u.rev, three, 'a transaction that changed nothing is no new state');
});
