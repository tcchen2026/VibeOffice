// The editable model and the writer must use the same parts, even in a
// nonstandard package. Inspect the saved ZIP as well as the reopened model.
import test from 'node:test';
import assert from 'node:assert/strict';
import L from '../ledger/load.js';
import { ensureServer, openPage } from '../../tools/ooxml/cdp.mjs';

const K = L.opc, N = K.NS;
const zip = async files => new Uint8Array(await (await L.zip.write(Object.entries(files).map(([name, data]) => ({ name, data })))).arrayBuffer());
const list = xml => `<Relationships xmlns="${N.pkg}">${xml}</Relationships>`;
const rel = (id, type, target) => `<Relationship Id="${id}" Type="${N.rel}/${type}" Target="${target}"/>`;
const types = `<Types xmlns="${N.ct}"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/></Types>`;

test('part lookup prefers exact names, folds only unambiguous names and decodes a URI once', async () => {
  const p = await K.open(await zip({
    '[Content_Types].xml': types.replace('</Types>', '<Override PartName="/folder/a%2520b.xml" ContentType="application/example"/></Types>'),
    '_rels/.rels': list(rel('__proto__', 'officeDocument', '/folder/a%2520b.xml#item')),
    'Folder/a%2520b.xml': '<r/>', 'a.xml': '<a/>', 'A.xml': '<A/>',
  }));
  assert.equal(p.find('folder/a%20b.xml'), 'Folder/a%20b.xml');
  assert.equal(p.find('a.xml'), 'a.xml');
  assert.equal(p.find('A.xml'), 'A.xml');
  assert.ok(!p.find('A.XML'));
  assert.equal(p.main, 'Folder/a%20b.xml');
  assert.equal(p.type(p.main), 'application/example');
  assert.equal(p.rel('', '__proto__'), p.rels('')[0]);
  assert.equal(p.readLinks('').__proto__, p.rels('')[0]);
  assert.ok(Object.isFrozen(p.readLinks('')));
  assert.equal(p.rel('', '__proto__').fragment, '#item');
  assert.equal(p.rel('', 'constructor'), undefined);
});

test('recovery can read an intact part without registering a damaged archive for preservation', async () => {
  const files = new Map([
    ['ok.xml', { name: 'ok.xml', bytes: async () => new TextEncoder().encode('<r/>') }],
    ['bad.bin', { name: 'bad.bin', bytes: async () => { throw new Error('Bad entry'); } }],
  ]);
  await assert.rejects(K.open(files), /Bad entry/);
  const pkg = await K.open(files, { recover: true });
  assert.equal(pkg.text('ok.xml'), '<r/>');
  assert.throws(() => pkg.bytes('bad.bin'), /Bad entry/);
  assert.throws(() => K.attach({}, pkg), /Bad entry/);
  assert.equal(pkg.id, null);
});

test('a recovered relationship in a nonstandard namespace cannot be copied into a new package', async () => {
  const input = await zip({
    '_rels/.rels': list(rel('rId1', 'officeDocument', 'old.xml')).replace(N.pkg, 'urn:preview'),
    'old.xml': '<r/>',
  });
  const pkg = await K.open(input, { recover: true });
  assert.equal(pkg.readLinks('').rId1.part, 'old.xml');
  assert.equal(pkg.rel('', 'rId1'), undefined);
  assert.deepEqual(pkg.rels(''), []);
  assert.ok(pkg.problems().some(p => p.part === '_rels/.rels'));
});

test('the explicit picture keeps its reference when it shares an ID with an implicit font table', async () => {
  const part = 'word/document.xml';
  const xml = `<v:imagedata xmlns:v="${K.KNOWN_NS.v}" xmlns:r="${N.rel}" r:id="rId5"/>`;
  const font = rel('rId5', 'fontTable', 'fontTable.xml'), image = rel('rId5', 'image', 'image.xml');
  for (const links of [font + image, image + font]) {
    const p = await K.open(await zip({ '[Content_Types].xml': types,
      '_rels/.rels': list(rel('rId1', 'officeDocument', part)), [part]: xml, [K.relsPath(part)]: list(links),
      'word/fontTable.xml': '<fonts/>', 'word/image.xml': '<pic/>' }));
    const f = K.fragment(p.xml(part), { pkg: p, part });
    assert.equal(f.deps[0].part, 'word/image.xml');
    assert.equal(new Set(p.rels(part).map(r => r.id)).size, 2);
    assert.ok(p.problems().some(e => e.part === K.relsPath(part) && e.why.includes('rId5')));
    const w = new K.Writer(p);
    w.carryRels(p, '', '');
    const saved = (await L.zip.write(w.finish().files));
    const next = await K.open(new Uint8Array(await saved.arrayBuffer()));
    assert.equal(next.problems().length, 0);
    assert.equal(next.rel(part, next.xml(part).getAttribute('r:id')).part, 'word/image.xml');
    assert.ok(next.rels(part).some(r => r.type === N.rel + '/fontTable' && r.part === 'word/fontTable.xml'));
  }
});

async function workbook(change) {
  const wb = new L.model.Workbook();
  wb.addSheet('Orders').cell(0, 0).v = 42;
  wb.addSheet('Notes').cell(0, 0).v = 7;
  const files = {};
  for (const [name, entry] of await L.zip.read(await L.xlsxWrite.bytes(wb))) files[name] = await entry.text();
  change(files);
  return L.xlsxRead.read(await zip(files));
}

const sheet = 'xl/worksheets/sheet1.xml', links = 'xl/_rels/workbook.xml.rels';
for (const [label, target, name, logical] of [
  ['case', 'worksheets/Sheet1.xml', sheet, sheet],
  ['fragment', 'worksheets/sheet1.xml#A1', sheet, sheet],
  ['escaped absolute path', '/xl/worksheets/A%20B.xml', 'xl/worksheets/A%20B.xml', 'xl/worksheets/A B.xml'],
  ['literal percent', 'worksheets/100%.xml', 'xl/worksheets/100%.xml', 'xl/worksheets/100%.xml'],
  ['backslashes', 'worksheets/sheet1.xml', sheet, sheet],
]) test('Ledger reads, edits and preserves the same worksheet with ' + label, async () => {
  const wb = await workbook(files => {
    files[links] = files[links].replace('worksheets/sheet1.xml', target);
    if (name !== sheet) {
      files[name] = files[sheet]; delete files[sheet];
      files['[Content_Types].xml'] = files['[Content_Types].xml'].replace(sheet, name);
    }
    if (label === 'backslashes') for (const k of Object.keys(files)) {
      files[k.toLowerCase().replaceAll('/', '\\')] = files[k]; delete files[k];
    }
  });
  const sh = wb.sheets[0];
  assert.equal(sh.get(0, 0)?.v, 42);
  assert.equal(sh.extra.ooxmlPart, logical);
  assert.equal(wb.pkg.main, 'xl/workbook.xml');
  sh.cell(0, 0).v++;
  const bytes = await L.xlsxWrite.bytes(wb), again = await L.xlsxRead.read(bytes);
  assert.equal(again.sheets[0].get(0, 0).v, 43);
  assert.equal(again.sheets[1].get(0, 0).v, 7);
  assert.equal(again.sheets[0].extra.ooxmlPart, logical);
  assert.deepEqual(wb.losses.filter(l => /^(deleted|orphan|unreferenced):/.test(l.id)), []);
  if (label === 'fragment') assert.equal(again.pkg.rels(again.pkg.main).find(r => r.part === logical).fragment, '#A1');
  if (label === 'literal percent') assert.match(again.pkg.text(links), /100%25\.xml/);
});

test('the worksheet takes precedence over a styles relationship with the same ID', async () => {
  const wb = await workbook(files => {
    const tree = K.parse(files[links]), get = name => tree.children.find(r => r.getAttribute('Type').endsWith('/' + name));
    const style = get('styles'), id = get('worksheet').getAttribute('Id');
    style.setAttribute('Id', id);
    style.remove(); tree.appendChild(style);
    files[links] = K.serialize(tree);
  });
  assert.equal(wb.sheets[0].get(0, 0)?.v, 42);
  const reopened = await L.xlsxRead.read(await L.xlsxWrite.bytes(wb));
  assert.equal(reopened.sheets[0].get(0, 0).v, 42);
  assert.equal(reopened.pkg.problems().length, 0);
});

async function browser(app, fn) {
  const stop = await ensureServer();
  try {
    const page = await openPage(app, { persistence: false, automated: true });
    try {
      const result = await page.evaluate(`(${fn})()`);
      assert.deepEqual([...page.errors, ...page.requests, ...page.windows, ...page.navigations], []);
      return result;
    } finally { await page.close(); }
  } finally { stop(); }
}

test('Quire resolves the relationships of a main part in the package root', async () => {
  const result = await browser('quire', async () => {
    const K = L.opc, N = K.NS;
    const files = [
      { name: '_rels/.rels', data: `<Relationships xmlns="${N.pkg}"><Relationship Id="r" Type="${N.rel}/officeDocument" Target="document.xml"/></Relationships>` },
      { name: 'document.xml', data: `<w:document xmlns:w="${N.w}" xmlns:r="${N.rel}"><w:body><w:p><w:hyperlink r:id="link"><w:r><w:t>Go</w:t></w:r></w:hyperlink></w:p></w:body></w:document>` },
      { name: '_rels/document.xml.rels', data: `<Relationships xmlns="${N.pkg}"><Relationship Id="link" Type="${N.rel}/hyperlink" Target="https://example.invalid/100%25#start" TargetMode="External"/></Relationships>` },
    ];
    const { doc } = await L.docx.read(await (await L.zip.write(files)).arrayBuffer());
    return doc.main.blocks[0].runs[0].rPr.link?.url;
  });
  assert.equal(result, 'https://example.invalid/100%25#start');
});

test('Lectern follows root presentation relationships to a slide with different path case', async () => {
  const result = await browser('lectern', async () => {
    const N = L.opc.NS;
    const files = [
      { name: '_rels/.rels', data: `<Relationships xmlns="${N.pkg}"><Relationship Id="r" Type="${N.rel}/officeDocument" Target="presentation.xml"/></Relationships>` },
      { name: 'presentation.xml', data: `<p:presentation xmlns:p="${N.p}" xmlns:r="${N.rel}"><p:sldIdLst><p:sldId id="256" r:id="slide"/></p:sldIdLst></p:presentation>` },
      { name: '_rels/presentation.xml.rels', data: `<Relationships xmlns="${N.pkg}"><Relationship Id="slide" Type="${N.rel}/slide" Target="slides/one%20slide.xml"/><Relationship Id="master" Type="${N.rel}/slideMaster" Target="master.xml"/></Relationships>` },
      { name: 'master.xml', data: `<p:sldMaster xmlns:p="${N.p}"><p:cSld><p:spTree/></p:cSld></p:sldMaster>` },
      { name: 'Slides/one%20slide.xml', data: `<p:sld xmlns:p="${N.p}"><p:cSld name="Example"><p:spTree/></p:cSld></p:sld>` },
    ];
    const pres = await L.pptx.read(await (await L.zip.write(files)).arrayBuffer());
    return pres.slides[0]?.keep?.part;
  });
  assert.equal(result, 'Slides/one slide.xml');
});
