// How the Chart Wizard reads a selected range into series: as Excel 2016 does, for every range of
// chart-range.cases.js (what Excel made of the same cells with Chart.SetSourceData).
//
//   node --test tests/ledger/chart-range.test.js
const { test } = require('node:test');
const assert = require('node:assert/strict');
const path = require('node:path');
const L = require('./load');
const root = process.env.VO_TEST_PUBLIC || path.resolve(__dirname, '../../public');
L.N = (s) => s;
L.t = (s, ...args) => s.replace(/\{(\d+)\}/g, (_, n) => args[n]);
for (const script of ['layout', 'xchart', 'ops']) require(path.join(root, 'ledger/js', script));
const { model: M, formula: F, ops: O, xchart: XC } = L;

const { ROWS, COLS, CASES } = require('./chart-range.cases');
const S = (...parts) => `=SERIES(${parts.join(',')})`;
const SALES = CASES[0][1];

function sheetOf(rows) {
  const wb = new M.Workbook(), sh = wb.addSheet('Sheet1');
  rows.forEach((row, r) => row.forEach((v, c) => { if (v !== '') O.enter(sh, r, c, String(v)); }));
  L.calc.recalcAll(wb);
  return sh;
}
/* whole columns end with the sheet's last used row, as in Excel (the wizard cuts every selection there) */
const areasOf = (sh, address) => address.split(',').map((a) => (/\d/.test(a) ? F.parseRange(a) : O.clip(sh, F.parseRange(a))));
const formulas = (series) => series.map((s, i) => S(s.nameRef || '', s.catRef || '', s.valRef, i + 1));

test('the Chart Wizard reads a range into series as Excel 2016 does', () => {
  for (const [what, rows, address, plotBy, series, kind] of CASES) {
    const sh = sheetOf(rows), got = XC.fromRange(sh, areasOf(sh, address), null, kind || 'col');
    assert.deepEqual(formulas(got.series), series, `${what} (${address}): the series`);
    assert.equal(got.byRows ? ROWS : COLS, plotBy, `${what} (${address}): series in rows or columns`);
  }
});

test('series in rows or columns as asked keeps the labels the data gave', () => {
  const sh = sheetOf(SALES);
  assert.deepEqual(formulas(XC.fromRange(sh, areasOf(sh, 'A1:E5'), true, 'col').series).slice(0, 2),
    [S('Sheet1!$A$2:$B$2', 'Sheet1!$C$1:$E$1', 'Sheet1!$C$2:$E$2', 1), S('Sheet1!$A$3:$B$3', 'Sheet1!$C$1:$E$1', 'Sheet1!$C$3:$E$3', 2)]);
  /* a multiple selection with a gap, by rows: each series is a union of the areas' cells */
  assert.deepEqual(formulas(XC.fromRange(sh, areasOf(sh, 'A1:A3,C1:C3,E1:E3'), true, 'col').series),
    [S('Sheet1!$A$2', '(Sheet1!$C$1,Sheet1!$E$1)', '(Sheet1!$C$2,Sheet1!$E$2)', 1), S('Sheet1!$A$3', '(Sheet1!$C$1,Sheet1!$E$1)', '(Sheet1!$C$3,Sheet1!$E$3)', 2)]);
  /* areas that make no table: the first one alone */
  assert.deepEqual(formulas(XC.fromRange(sh, areasOf(sh, 'E1:E5,A1:B2'), null, 'col').series), [S('Sheet1!$E$1', '', 'Sheet1!$E$2:$E$5', 1)]);
});

test('labels of several levels: drawn joined, a point for each row, and written as Excel writes them', () => {
  const sh = sheetOf([['Year', 'Quarter', 'Sales', 'Cost'], [2025, 'Q1', 10, 5], ['', 'Q2', 30, 6], [2026, 'Q1', 50, 7], ['', 'Q2', 70, 8]]);
  const chart = { kind: 'col', series: XC.fromRange(sh, areasOf(sh, 'A1:D5'), null, 'col').series };
  const m = XC.resolve(chart, sh.wb, sh);
  assert.deepEqual(m.cats, ['2025 Q1', 'Q2', '2026 Q1', 'Q2']);
  assert.deepEqual(m.series.map((s) => [s.name, s.vals]), [['Sales', [10, 30, 50, 70]], ['Cost', [5, 6, 7, 8]]]);
  const xml = XC.toXml(chart, sh.wb, { sheet: sh });
  const cat = /<c:cat>(.*?)<\/c:cat>/.exec(xml)[1];
  assert.equal(cat, '<c:multiLvlStrRef><c:f>Sheet1!$A$2:$B$5</c:f><c:multiLvlStrCache><c:ptCount val="4"/>' +
    '<c:lvl><c:pt idx="0"><c:v>Q1</c:v></c:pt><c:pt idx="1"><c:v>Q2</c:v></c:pt><c:pt idx="2"><c:v>Q1</c:v></c:pt><c:pt idx="3"><c:v>Q2</c:v></c:pt></c:lvl>' +
    '<c:lvl><c:pt idx="0"><c:v>2025</c:v></c:pt><c:pt idx="2"><c:v>2026</c:v></c:pt></c:lvl></c:multiLvlStrCache></c:multiLvlStrRef>');
  /* heading rows of two levels over series in rows: the categories run along the rows */
  const wide = sheetOf([['Item', 'H1', 'H1', 'H2'], ['Kind', 'a', 'b', 'a'], ['Pens', 1, 2, 3]]);
  const across = { kind: 'col', series: XC.fromRange(wide, areasOf(wide, 'A1:D3'), null, 'col').series };
  assert.deepEqual(formulas(across.series), [S('Sheet1!$A$3', 'Sheet1!$B$1:$D$2', 'Sheet1!$B$3:$D$3', 1)]);
  assert.deepEqual(XC.resolve(across, wide.wb, wide).cats, ['H1 a', 'H1 b', 'H2 a']);
  assert.match(XC.toXml(across, wide.wb, { sheet: wide }), /<c:ptCount val="3"\/><c:lvl><c:pt idx="0"><c:v>a<\/c:v><\/c:pt><c:pt idx="1"><c:v>b<\/c:v><\/c:pt><c:pt idx="2"><c:v>a<\/c:v><\/c:pt><\/c:lvl><c:lvl><c:pt idx="0"><c:v>H1<\/c:v>/);
});

test('XY (Scatter): X values that are text count 1, 2, 3 and are written as text', () => {
  const sh = sheetOf([['Item', 'X', 'Y'], ['a', 1, 10], ['b', 2, 30], ['c', 3, 50]]);
  const chart = { kind: 'scatter', series: XC.fromRange(sh, areasOf(sh, 'A1:C4'), null, 'scatter').series };
  assert.deepEqual(XC.resolve(chart, sh.wb, sh).cats, [1, 2, 3]);
  assert.match(XC.toXml(chart, sh.wb, { sheet: sh }), /<c:xVal><c:strRef><c:f>Sheet1!\$A\$2:\$A\$4<\/c:f><c:strCache><c:ptCount val="3"\/><c:pt idx="0"><c:v>a<\/c:v>/);
  const nums = sheetOf([[1, 10], [2, 30], [4, 50]]);
  const xy = { kind: 'scatter', series: XC.fromRange(nums, areasOf(nums, 'A1:B3'), null, 'scatter').series };
  assert.deepEqual(XC.resolve(xy, nums.wb, nums).cats, [1, 2, 4]);
  assert.match(XC.toXml(xy, nums.wb, { sheet: nums }), /<c:xVal><c:numRef><c:f>Sheet1!\$A\$1:\$A\$3<\/c:f>/);
});

test('a series over a gap in a multiple selection is a union of ranges: it has its values, and follows a renamed sheet', () => {
  const sh = sheetOf(SALES);
  const chart = { kind: 'col', series: XC.fromRange(sh, areasOf(sh, 'A1:A3,C1:C3,E1:E3'), true, 'col').series };
  assert.deepEqual(chart.series.map((s) => s.valRef), ['(Sheet1!$C$2,Sheet1!$E$2)', '(Sheet1!$C$3,Sheet1!$E$3)']);
  const m = XC.resolve(chart, sh.wb, sh);
  assert.deepEqual(m.series.map((s) => [s.name, s.vals]), [['Pens', [120, 180]], ['Paper', [80, 340]]], 'the cells of both areas');
  assert.deepEqual(m.cats, ['Units', 'Sales']);
  const renamed = XC.rename(chart, 'Sheet1', 'Year 1');
  assert.deepEqual([renamed.series[0].valRef, renamed.series[0].catRef, renamed.series[0].nameRef], ["('Year 1'!$C$2,'Year 1'!$E$2)", "('Year 1'!$C$1,'Year 1'!$E$1)", "'Year 1'!$A$2"]);
  /* by columns over rows picked apart: the values and their labels come from the same rows */
  const rows = { kind: 'col', series: XC.fromRange(sh, areasOf(sh, 'A1:E2,A4:E5'), false, 'col').series };
  const r = XC.resolve(rows, sh.wb, sh);
  assert.deepEqual([r.cats, r.series.map((s) => [s.name, s.vals])], [['Pens North', 'Ink North', 'Clips East'], [['Units', [120, 15, 300]], ['Price', [1.5, 22, 0.4]], ['Sales', [180, 330, 120]]]]);
  /* one value under two heading cells: one point, its label of two levels (Excel's reading of this range, in the cases) */
  const one = sheetOf([['Item', 'Q1', 'Q2'], ['Pens', 10, 20], ['Paper', 30, 'n/a']]);
  const single = { kind: 'col', series: XC.fromRange(one, areasOf(one, 'A1:C3'), null, 'col').series };
  const o = XC.resolve(single, one.wb, one);
  assert.deepEqual([o.cats, o.series.map((s) => [s.name, s.vals])], [['Q2 20'], [['Paper 30', [0]]]]);
  /* labels beside a series of one value that don't lead to it (a chart from a file) are one for each point, as ever */
  const beside = XC.resolve({ kind: 'col', series: [{ name: 'Sales', catRef: 'Sheet1!$A$2:$A$4', valRef: 'Sheet1!$E$2', vals: [] }] }, sh.wb, sh);
  assert.deepEqual([beside.cats, beside.catLevels, beside.series[0].vals], [['Pens', 'Paper', 'Ink'], undefined, [180]]);
});

test('hidden rows and columns are left out: a point in a hidden row, a level of the labels in a hidden column', () => {
  const sh = sheetOf([['Year', 'Quarter', 'Sales'], [2025, 'Q1', 10], ['', 'Q2', 30], [2026, 'Q1', 50], ['', 'Q2', 70]]);
  const chart = { kind: 'col', series: XC.fromRange(sh, areasOf(sh, 'A1:C5'), null, 'col').series };
  const read = () => { const m = XC.resolve(chart, sh.wb, sh); return [m.cats, m.catLevels, m.series[0].vals]; };
  assert.deepEqual(read(), [['2025 Q1', 'Q2', '2026 Q1', 'Q2'], [['Q1', 'Q2', 'Q1', 'Q2'], ['2025', '', '2026', '']], [10, 30, 50, 70]], 'setup: two levels');
  sh.rows[2] = Object.assign(sh.rows[2] || { cells: [] }, { hidden: true });
  assert.deepEqual(read(), [['2025 Q1', '2026 Q1', 'Q2'], [['Q1', 'Q1', 'Q2'], ['2025', '2026', '']], [10, 50, 70]], 'a hidden row: its point is gone from the labels and the values alike');
  sh.rows[2].hidden = false;
  sh.cols[0] = Object.assign(sh.cols[0] || {}, { hidden: true });
  assert.deepEqual(read(), [['Q1', 'Q2', 'Q1', 'Q2'], undefined, [10, 30, 50, 70]], 'the years\' column hidden: the quarters are the labels, every point stays');
  sh.cols[1] = Object.assign(sh.cols[1] || {}, { hidden: true });
  assert.deepEqual(read(), [['1', '2', '3', '4'], undefined, [10, 30, 50, 70]], 'both hidden: the points are numbered');
  assert.match(XC.toXml(chart, sh.wb, { sheet: sh }), /<c:cat><c:numRef><c:f>Sheet1!\$A\$2:\$B\$5<\/c:f><c:numCache><c:formatCode>General<\/c:formatCode><c:ptCount val="0"\/>/, 'and the file keeps the reference, with no labels cached');
});
