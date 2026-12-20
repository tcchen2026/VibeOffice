// What the shared chart writer (common/chart-write.js) keeps of a chart from a file when the chart is edited and
// written from its model (Quire and Lectern): read, written and read again here, without a browser.
//   node --test tests/chart-write.test.mjs
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import path from 'node:path';

const require = createRequire(import.meta.url);
const L = require('./ledger/load.js');
const root = process.env.VO_TEST_PUBLIC || path.resolve(import.meta.dirname, '../public');
L.N = L.N || ((s) => s);
L.t = L.t || ((s) => s);
for (const f of ['dml', 'charts', 'chart-read', 'chart-write']) require(path.join(root, 'common', f));

const NS = 'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
const COLORS = ['FFFFFF', '000000', 'EEECE1', '1F497D', '4F81BD', 'C0504D', '9BBB59', '8064A2', '4BACC6', 'F79646', '0000FF', '800080'];
/* the readers and writers an app gives the shared chart code */
const X = L.dml;
const readers = { kid: X.kid, kids: X.kids, at: X.at, num: X.num, path: X.path, desc: X.desc, fillIn: X.fillIn, line: X.line, runProps: X.runProps };
const ctx = () => {
  const colors = {};
  ['lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'].forEach((n, i) => { colors[n] = '#' + COLORS[i]; });
  return { theme: { colors }, accent: (k) => colors['accent' + k], fonts: { mj: 'Cambria', mn: 'Calibri' }, chartArea: L.chart.OFFICE_AREA };
};
const hex = (c) => String((c && (c.c || c.color)) || c || '#000000').replace('#', '').toUpperCase();
const writers = {
  clr: (c) => `<a:srgbClr val="${hex(c)}"/>`,
  fill: (f) => (f && f.t === 'none' ? '<a:noFill/>' : `<a:solidFill><a:srgbClr val="${hex(f)}"/></a:solidFill>`),
  line: (ln) => `<a:ln w="${Math.round(((ln && ln.w) || 0.75) * 12700)}"><a:solidFill><a:srgbClr val="${hex(ln)}"/></a:solidFill></a:ln>`,
};
const read = (xml) => L.chart.read(L.opc.parse(xml), readers, ctx());
const rich = (text, sz, attrs, color) => `<c:tx><c:rich><a:bodyPr${attrs || ''}/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="${sz}" b="0"/></a:pPr><a:r><a:rPr lang="en-US" sz="${sz}" b="0">${color ? `<a:solidFill><a:srgbClr val="${color}"/></a:solidFill>` : ''}</a:rPr><a:t>${text}</a:t></a:r></a:p></c:rich></c:tx>`;
const ser = (i, name, vals) => `<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:tx><c:strRef><c:f>Sheet1!$${'BC'[i]}$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>${name}</c:v></c:pt></c:strCache></c:strRef></c:tx>` +
  `<c:cat><c:strRef><c:f>Sheet1!$A$2:$A$4</c:f><c:strCache><c:ptCount val="3"/>${['Q1', 'Q2', 'Q3'].map((t, k) => `<c:pt idx="${k}"><c:v>${t}</c:v></c:pt>`).join('')}</c:strCache></c:strRef></c:cat>` +
  `<c:val><c:numRef><c:f>Sheet1!$${'BC'[i]}$2:$${'BC'[i]}$4</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="3"/>${vals.map((v, k) => `<c:pt idx="${k}"><c:v>${v}</c:v></c:pt>`).join('')}</c:numCache></c:numRef></c:val></c:ser>`;
/** a chart as Excel writes one: `plot` its chart type element's name and inner start, the axes with titles */
const chartXML = ({ bar, catTitle, valTitle }) => `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><c:chartSpace ${NS}><c:chart><c:title>${rich('Sales and cost', 1400)}<c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/><c:plotArea><c:layout/>` +
  `<c:barChart><c:barDir val="${bar ? 'bar' : 'col'}"/><c:grouping val="clustered"/><c:varyColors val="0"/>${ser(0, 'Sales', [10, 30, 50])}${ser(1, 'Cost', [5, 6, 7])}<c:gapWidth val="150"/><c:axId val="111"/><c:axId val="222"/></c:barChart>` +
  `<c:catAx><c:axId val="111"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="${bar ? 'l' : 'b'}"/>${catTitle || ''}<c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="222"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>` +
  `<c:valAx><c:axId val="222"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="${bar ? 'b' : 'l'}"/><c:majorGridlines/>${valTitle || ''}<c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="111"/><c:crosses val="autoZero"/><c:crossBetween val="between"/></c:valAx>` +
  `</c:plotArea><c:legend><c:legendPos val="r"/><c:overlay val="0"/></c:legend><c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart></c:chartSpace>`;
const title = (text, sz, attrs, color) => `<c:title>${rich(text, sz, attrs, color)}<c:overlay val="0"/></c:title>`;
const axisTitles = (m) => ({ c: m.ax.c && m.ax.c.title, cTx: m.ax.c && m.ax.c.titleTx, v: m.ax.v && m.ax.v.title, vTx: m.ax.v && m.ax.v.titleTx, x: m.axTitleX, y: m.axTitleY });
/** the title element of an axis in written XML, or '' */
const titleOf = (xml, axis) => { const a = new RegExp(`<c:${axis}>.*?</c:${axis}>`, 's').exec(xml)[0]; const t = /<c:title>.*?<\/c:title>/s.exec(a); return t ? t[0] : ''; };

test('axis titles of a chart from a file are written again: text, size, colour and direction', () => {
  const before = read(chartXML({ catTitle: title('Quarter', 900), valTitle: title('Thousands of units', 1100, ' rot="-5400000" vert="horz"', 'C0504D') }));
  assert.equal(before.v, 2);
  assert.deepEqual([before.ax.c.title, before.ax.v.title, before.axTitleX, before.axTitleY], ['Quarter', 'Thousands of units', 'Quarter', 'Thousands of units']);
  const xml = L.chart.xml(before, writers), after = read(xml);
  assert.deepEqual(axisTitles(after), axisTitles(before), 'the model read from the written chart has the same axis titles');
  /* in the order of the schema: after the gridlines, before the number format */
  assert.match(xml, /<c:catAx>.*?<c:axPos val="b"\/><c:title>.*?<a:t>Quarter<\/a:t>.*?<\/c:title><c:numFmt/s);
  assert.match(xml, /<c:valAx>.*?<c:majorGridlines.*?<c:title>.*?<a:t>Thousands of units<\/a:t>.*?<\/c:title><c:numFmt/s);
  assert.match(titleOf(xml, 'valAx'), /<a:bodyPr rot="-5400000" vert="horz"\/>.*sz="1100".*<a:srgbClr val="C0504D"\/>/s);
  assert.doesNotMatch(titleOf(xml, 'catAx'), /rot=/, 'a title along a horizontal axis is not turned');
});

test('a bar chart keeps each title with its axis, and a chart without axis titles gets none', () => {
  const before = read(chartXML({ bar: true, catTitle: title('Quarter', 1000, ' rot="-5400000" vert="horz"'), valTitle: title('Units', 1000) }));
  assert.deepEqual([before.axTitleX, before.axTitleY], ['Units', 'Quarter'], 'the horizontal axis of a bar chart is its value axis');
  const xml = L.chart.xml(before, writers);
  assert.deepEqual(axisTitles(read(xml)), axisTitles(before));
  assert.match(titleOf(xml, 'catAx'), /rot="-5400000".*<a:t>Quarter<\/a:t>/s);
  assert.match(titleOf(xml, 'valAx'), /<a:t>Units<\/a:t>/);
  const plain = L.chart.xml(read(chartXML({})), writers);
  assert.equal(titleOf(plain, 'catAx') + titleOf(plain, 'valAx'), '');
});

test('a chart in the simple model writes its axis titles too, the vertical axis\'s one turned unless the file left it level', () => {
  const simple = (more) => Object.assign({ kind: 'col', title: '', legend: 'r', gridY: true, cats: ['Q1', 'Q2'], series: [{ name: 'Sales', vals: [10, 30] }], axTitleX: 'Quarter', axTitleY: 'Units' }, more);
  const turned = L.chart.xml(simple(), writers), level = L.chart.xml(simple({ axTitleYHoriz: true }), writers);
  assert.match(titleOf(turned, 'catAx'), /<a:bodyPr\/>.*<a:t>Quarter<\/a:t>/s);
  assert.match(titleOf(turned, 'valAx'), /<a:bodyPr rot="-5400000" vert="horz"\/>.*<a:t>Units<\/a:t>/s);
  assert.match(titleOf(level, 'valAx'), /<a:bodyPr rot="0" vert="horz"\/>.*<a:t>Units<\/a:t>/s);
});

test('An XY series without an X range keeps its implicit positions alongside explicit X values', () => {
  const chart = { kind: 'scatter', cats: ['30', '40'], series: [
    { name: 'Implicit', vals: [60, 70] }, { name: 'Measured', xs: [30, 40], vals: [80, 90] },
  ] };
  const m = read(L.chart.xml(chart, writers).replace(/<c:xVal>.*?<\/c:xVal>/s, ''));
  assert.deepEqual(m.catNums, [30, 40]);
  assert.equal(m.series[0].xs, undefined);
  m.title = 'New title';
  L.chart.syncV2(m);
  const saved = read(L.chart.xml(m, writers));
  assert.deepEqual(saved.series.map(s => s.xs), [[1, 2], [30, 40]]);
});
