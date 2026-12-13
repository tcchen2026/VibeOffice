import { test } from 'node:test';
import assert from 'node:assert/strict';
import '../../public/common/core.js';
import '../../public/common/xml.js';
import '../../public/common/opc.js';

const { xmlTree: XML, opc: K } = L;
test('XML attributes share one escaper and keep quotes, tabs, newlines and supplementary characters as data', () => {
  assert.equal(K.esc, XML.esc);
  assert.equal(L.xesc, XML.esc);
  const value = `A & < > " ' \t\n\r 🐾 &quot;`;
  const bad = '\0\x0b\x1f\ufffe\uffff\ud800a\udfff';
  assert.equal(XML.esc(bad), 'a');
  assert.equal(XML.text(bad + '&<>'), 'a&amp;&lt;&gt;');
  assert.equal(XML.esc(0), '0');
  assert.equal(XML.esc(null), '');
  const escaped = XML.esc(value);
  assert.match(escaped, /&#9;&#10;&#13;/);
  assert.equal(K.parse('<r v="' + escaped + '"/>').getAttribute('v'), value);
  const el = K.parse('<r/>');
  el.setAttribute('key', bad + value);
  assert.equal(K.parse(K.serialize(el)).getAttribute('key'), 'a' + value);
});

test('a preserved single-quoted attribute stays one attribute when the value contains apostrophes', () => {
  const value = `one' extra='two & "three"\n`;
  const xml = K.attributes("<r v='old' keep='yes'/>", { v: value });
  const node = K.parse(xml);
  assert.equal(node.attributes.length, 2);
  assert.equal(node.getAttribute('v'), value);
  assert.equal(node.getAttribute('keep'), 'yes');
});

test('Excel text protects literal escape codes, illegal characters and isolated surrogates', () => {
  const value = 'A\r\n_x0041_\0 & <\t🐾>\ud800x\udfff';
  const escaped = XML.escText(value);
  assert.equal(escaped, 'A_x000D_\n_x005F_x0041__x0000_ &amp; &lt;\t🐾&gt;_xD800_x_xDFFF_');
  assert.equal(XML.unx(XML.unescape(escaped)), value);
  assert.equal(XML.escText('a\rb', true), 'a\rb');
});

test('SmartArt keeps the text of an item and skips characters forbidden in XML', async () => {
  globalThis.window = globalThis;
  L.N = s => s;
  L.ui = { cmd() {} };
  await import('../../public/common/smartart.js');
  await import('../../public/lectern/js/diagram.js');
  await import('../../public/lectern/js/smartart-io.js');
  const text = 'A\tB\n<& 🐾';
  const data = L.saIO.dataXML({ layout: 'blockList', items: [{ id: '1', text: text + '\0\x1f' }] }, 'test', 'rId1');
  assert.equal(K.parse(data).getElementsByTagName('a:t')[0].textContent, text);
});
