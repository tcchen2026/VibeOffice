// Issue #38: a small sheet is enough to detect the tree that exhausts memory on a dense one.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import L from '../../ledger/load.js';

const K = L.opc, XML = L.xmlTree;
const sheet = 'xl/worksheets/sheet1.xml';

function workbook() {
  const wb = new L.model.Workbook(), sh = wb.addSheet('Measurements');
  for (let r = 0; r < 8; r++) for (let c = 0; c < 117; c++) sh.cell(r, c).v = r * 117 + c;
  return wb;
}

async function saveWithoutRowTrees(wb) {
  const parse = XML.parse, trees = [];
  XML.parse = function (text, options) {
    if (/<(?:[\w.-]+:)?sheetData\b/.test(text) && /<(?:[\w.-]+:)?row\b/.test(text)) trees.push(text.length);
    return parse(text, options);
  };
  try {
    const bytes = await L.xlsxWrite.bytes(wb);
    assert.deepEqual(trees, [], 'worksheet trees built during save (XML lengths)');
    return bytes;
  } finally { XML.parse = parse; }
}

test('Issue 38: new worksheets keep cells, shared strings and formulas out of XML tree processing', async () => {
  const wb = workbook(), sh = wb.sheets[0];
  sh.cell(0, 0).v = 'Shared';
  Object.assign(sh.cell(0, 1), { f: 'SUM(C1:D1)', v: 5 });
  wb.addSheet('Other').cell(0, 0).v = 'Shared';
  wb.addSheet('Empty');
  const copy = await L.xlsxRead.read(await saveWithoutRowTrees(wb));
  assert.equal(copy.sheets[0].get(7, 116).v, 935);
  assert.equal(copy.sheets[0].get(0, 1).f, 'SUM(C1:D1)');
  assert.equal(copy.sheets[0].get(0, 0).v, 'Shared');
  assert.equal(copy.sheets[1].get(0, 0).v, 'Shared');
  assert.equal(copy.sheets[2].get(0, 0), undefined);
});

async function input(edit) {
  const zip = await L.zip.read(await L.xlsxWrite.bytes(workbook())), parts = [];
  for (const [name, entry] of zip) parts.push(edit(name, XML.decode(await entry.bytes())));
  return L.xlsxRead.read(await (await L.zip.write(parts)).arrayBuffer());
}

test('Issue 38: preserve scoped namespaces on both sides of the rows through Strict conversion', async () => {
  const wb = await input((name, xml) => {
    if (name === sheet) xml = xml
      .replace('<sheetFormatPr ', '<sheetFormatPr xmlns:p="urn:before" mc:Ignorable="p" mc:PreserveAttributes="p:a" p:a="1" ')
      .replace('<pageSetup ', '<pageSetup xmlns:p="urn:after" mc:Ignorable="p" mc:PreserveAttributes="p:b" p:b="2" ');
    return { name: name.replace('sheet1.xml', 'my%20sheet.xml'), data: K.strictXML(xml.replaceAll('sheet1.xml', 'my%20sheet.xml')) };
  });
  const sh = wb.sheets[0];
  // A preserved comment before the actual cells must never be mistaken for the insertion point.
  const format = sh.extra.formatKeep.fragment;
  format.xml = format.xml.replace('/>', '><!--<sheetData/>--></sheetFormatPr>');
  sh.cell(0, 0).v = 42;
  const bytes = await saveWithoutRowTrees(wb), pkg = await K.open(bytes);
  const part = 'xl/worksheets/my sheet.xml', root = pkg.xml(part);
  assert.ok(pkg.text(part).includes('<!--<sheetData/>-->'));
  const ignored = root.getAttributeNS(K.NS.mc, 'Ignorable').split(/\s+/).map(p => root.lookupNamespaceURI(p));
  for (const [tag, ns, key, value] of [['sheetFormatPr', 'urn:before', 'a', '1'], ['pageSetup', 'urn:after', 'b', '2']]) {
    const el = root.children.find(e => e.localName === tag);
    assert.equal(el.namespaceURI, K.NS.s);
    assert.ok(ignored.includes(ns));
    assert.equal(el.getAttributeNS(ns, key), value);
    assert.equal(el.getAttributeNS(K.NS.mc, 'PreserveAttributes'), 'p:' + key);
    assert.ok(el.getAttributeNS(K.NS.mc, 'Ignorable').split(/\s+/).includes('p'));
  }
  const rows = root.children.find(el => el.localName === 'sheetData').children;
  assert.equal(rows.length, 8);
  assert.equal(rows[0].children[0].firstElementChild.textContent, '42');
  assert.equal(rows[7].children[116].firstElementChild.textContent, '935');
  const copy = await L.xlsxRead.read(bytes);
  assert.equal(copy.sheets[0].get(7, 116)?.v, 935);
});

test('Issue 38: conditional formatting can reserve style IDs without parsing the original rows', async () => {
  const wb = await input((name, data) => {
    if (name === sheet) data = data.replace('</sheetData>', '</sheetData>' +
      '<conditionalFormatting sqref="A1:A8"><cfRule type="cellIs" dxfId="0" priority="1" operator="greaterThan">' +
      '<formula>1</formula></cfRule></conditionalFormatting>');
    if (name === 'xl/styles.xml') data = data.replace(/<dxfs count="0"(?:\/>|><\/dxfs>)/,
      '<dxfs count="1"><dxf><font><b/></font></dxf></dxfs>');
    return { name, data: K.strictXML(data) };
  });
  wb.sheets[0].cell(1, 1).v = 99;
  const saved = await saveWithoutRowTrees(wb);
  const copy = await L.xlsxRead.read(saved);
  assert.equal(copy.sheets[0].cf[0].rules[0].dxf, 0);
  assert.equal(copy.sheets[0].get(1, 1).v, 99);
  await saveWithoutRowTrees(copy);
});

test('Issue 38: ID keywords in a formula do not require a worksheet tree', async () => {
  const wb = workbook();
  wb.sheets[0].cell(0, 0).f = 'LEN("dxf sheetId xmlns Ignorable http://purl.oclc.org/ooxml/")';
  const copy = await L.xlsxRead.read(await L.xlsxWrite.bytes(wb));
  const saved = await saveWithoutRowTrees(copy);
  assert.equal((await L.xlsxRead.read(saved)).sheets[0].get(0, 0).f, wb.sheets[0].get(0, 0).f);
});

test('Issue 38: an identity in a cell extension still reserves its original number', async () => {
  const wb = await input((name, data) => {
    if (name === sheet) data = data.replace('</c>', '<extLst><ext uri="urn:test">' +
      '<xdr:cNvPr xmlns:xdr="' + K.KNOWN_NS.xdr + '" id="812" name="Preview"/></ext></extLst></c>');
    return { name, data };
  });
  const pack = K.begin(wb, K.format(wb, 'xlsx'), L.preserve.ownership(wb));
  assert.equal(pack.writer.ids.fresh(sheet, 'shape'), '813');
  await saveWithoutRowTrees(wb);
});
