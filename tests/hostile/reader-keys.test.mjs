import { test } from 'node:test';
import assert from 'node:assert/strict';
import L from '../ledger/load.js';
import '../../public/common/dml.js';

test('a theme only supplies colors it defines', () => {
  const ctx = { theme: { colors: { accent1: '#123456' } } };
  assert.equal(L.dml.schemeHex('accent1', ctx), '#123456');
  for (const name of ['constructor', '__proto__', 'valueOf']) assert.equal(L.dml.schemeHex(name, ctx), '#000000');
});

test('Ledger treats unfamiliar error names as values', () => {
  for (const code of ['constructor', '__proto__', 'toString']) {
    const value = L.model.err(code);
    assert.ok(L.model.isErr(value));
    assert.equal(value.e, code);
    assert.equal(L.model.err(code), value);
  }
});

test('merging custom property updates can replace and delete prototype-named properties', () => {
  const K = L.opc, property = (name, value) => `<property name="${name}" pid="2"><s>${value}</s></property>`;
  const xml = v => '<Properties>' + property('__proto__', v) + '</Properties>';
  const changed = K.customProperties(xml(1), xml(2), { ['__proto__']: 2 }, { ['__proto__']: 1 });
  assert.match(changed, /<s>2<\/s>/);
  assert.doesNotMatch(K.customProperties(xml(1), '<Properties/>', {}, { ['__proto__']: 1 }), /<property/);
});
