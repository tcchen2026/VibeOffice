// A file-supplied name must behave like an otherwise identical harmless name. Read,
// draw or recalculate, write and reopen each fixture. The round trip includes
// an edit for each quoted attribute so the writer has to generate the changed XML.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { ensureServer, openPage } from '../../tools/ooxml/cdp.mjs';
import { ensureChromium } from '../lib/input.mjs';
import * as fixtures from './name-fixtures.mjs';

const keys = ['zzzz', 'constructor', '__proto__', 'toString', 'hasOwnProperty', 'valueOf'];
async function exercise(app, factory, keys) {
  const { cases, count, attributes } = await factory();
  const result = [];
  const own = () => [Object.prototype, Object, Array.prototype].map(o => Object.getOwnPropertyNames(o).sort().join()).join('#');
  const before = own();
  async function roundTrip(name, files, key, expected) {
    const attribute = typeof expected === 'string';
    const row = { name, key, attribute };
    try {
      const input = new Uint8Array(await (await L.zip.write(files)).arrayBuffer());
      let output;
      if (app === 'ledger') {
        const wb = await L.xlsxRead.read(input), sh = wb.sheets[0];
        L.calc.recalcAll(wb);
        const v = sh.get(0, 1)?.v;
        row.value = L.model.isErr(v) ? v.e : typeof v + ' ' + JSON.stringify(v);
        if (attribute) sh.cell(0, 0).s = wb.styles.derive(sh.cell(0, 0).s, { font: { b: true } });
        output = await L.xlsxWrite.bytes(wb, { type: 'xlsx' });
      } else if (app === 'quire') {
        const { doc } = await L.docx.read(input);
        if (attribute) {
          const rPr = doc.main.blocks[0].runs[0].rPr;
          // Apply the imported formatting afresh. Otherwise the original XML for
          // the unchanged underline, etc. can mask a broken generated attribute.
          delete rPr.x;
          rPr.b = true;
        }
        output = new Uint8Array(await (await L.docx.write(doc)).arrayBuffer());
      } else {
        const pres = await L.pptx.read(input);
        for (const [index, slide] of pres.slides.entries()) {
          if (attribute) slide.shapes.at(-1).line.w += 1;
          const html = L.render.slide(pres, slide, { mode: 'thumb', index }).outerHTML;
          if (/native code|\[object Object\]/.test(html)) throw new Error('Object drawn as text');
        }
        output = new Uint8Array(await (await L.pptx.write(pres)).arrayBuffer());
      }
      const parts = [];
      for (const [name, entry] of await L.zip.read(output)) if (/\.(xml|rels)$/.test(name)) {
        const data = await entry.text();
        if (/native code|\[object Object\]|"(?:undefined|NaN)"/.test(data)) throw new Error('Invalid value written to ' + name);
        parts.push({ name, data });
      }
      if (name === 'bookmark name') {
        const root = L.xmlTree.parse(parts.find(p => p.name === 'word/document.xml').data);
        const id = tag => root.getElementsByTagName('w:bookmark' + tag)[0].getAttribute('w:id');
        if (!/^\d+$/.test(id('Start')) || id('Start') !== id('End')) throw new Error('Broken bookmark ID');
      }
      if (!attribute) row.kept = count(parts, key);
      else {
        const [part, tag, attr] = app === 'ledger' ? ['xl/styles.xml', 'color', 'rgb'] :
          app === 'quire' ? ['word/document.xml', 'w:' + name, 'w:val'] : ['ppt/slides/slide1.xml', 'a:prstDash', 'val'];
        const root = L.xmlTree.parse(parts.find(p => p.name === part).data, { strict: true });
        for (const el of root.getElementsByTagName('*')) {
          if (el.attributes.some(a => a.name.toLowerCase() === 'probeattr')) throw new Error('Extra XML attribute in ' + part);
        }
        const values = root.getElementsByTagName(tag).map(el => el.getAttribute(attr));
        if (!values.includes(app === 'ledger' ? expected.toUpperCase() : expected))
          throw new Error('Lost ' + tag + ' value in ' + part + ': ' + JSON.stringify(values));
      }
      if (app === 'ledger') await L.xlsxRead.read(output);
      else if (app === 'quire') await L.docx.read(output);
      else await L.pptx.read(output);
    } catch (e) { row.error = String(e.message || e); }
    if (own() !== before) throw new Error('Prototype changed in ' + name + ' ' + key);
    result.push(row);
  }
  for (const [name, make] of Object.entries(cases)) for (const k of keys) await roundTrip(name, make(k), k);
  for (const [name, make] of Object.entries(attributes)) {
    const base = app === 'ledger' ? 'FFFF0000' : app === 'lectern' ? 'dash' : 'single';
    await roundTrip(name, make(base), 'control', base);
    await roundTrip(name, make(base + '&quot; probeAttr=&quot;1'), 'quote', base + '" probeAttr="1');
    await roundTrip(name, make(base + '&quot;&gt;&lt;'), 'markup', base + '"><');
  }
  return result;
}

async function run(app) {
  if (app === 'ledger') {
    await import('../ledger/load.js');
    return exercise(app, fixtures.ledger, keys);
  }
  await ensureChromium();
  const stop = await ensureServer();
  try {
    // A single evaluation includes every read, render, save and reopen for this app.
    const page = await openPage(app, { persistence: false, automated: true, timeout: 300000 });
    try {
      const out = await page.evaluate(`(${exercise})('${app}', ${fixtures[app]}, ${JSON.stringify(keys)})`);
      assert.deepEqual([...page.errors, ...page.requests, ...page.windows, ...page.navigations], []);
      return out;
    } finally { await page.close(); }
  } finally { stop(); }
}

for (const app of ['quire', 'lectern', 'ledger']) test(app + ' file names and attribute values', async t => {
  let control;
  for (const row of await run(app)) {
    const id = app + ' / ' + row.name + ' / ' + row.key;
    if (row.key === keys[0] || row.key === 'control') {
      assert.equal(row.error, undefined, id + ': ' + row.error);
      control = row;
    } else await t.test(id, () => {
      assert.equal(row.error, undefined, row.error);
      assert.equal(row.kept, control.kept);
      assert.equal(row.value, control.value);
    });
  }
});
