// Space before at the top of a page that a manual page break started, as Word 2016 prints it in its three layout
// modes (compatibilityMode 12, 14 and 15). The four places a break can stand:
//   last   the break ends the paragraph before:        [Note, break] [Next] [Tail]
//   alone  the break has a paragraph to itself:        [Note] [break] [Next] [Tail]
//   same   the paragraph begins with the break:        [Note] [break, Next] [Tail]
//   mid    text on both sides in one paragraph:        [Note, break, Next] [Tail]
// The paragraph holding "Next" has 48 pt before it. WORD is where Word 2016 (16.0.4266) put the top of each word,
// in points from the top of the page, read from its PDFs of these documents as Quire saved them (2026-12-18).
// A letter typed in "Tail" then lays the second page out again by itself, and has to leave it as it was.
//
//   node --test tests/quire/page-breaks.test.mjs
import { after, before, test } from 'node:test';
import assert from 'node:assert/strict';
import { ensureServer, openPage } from '../../tools/ooxml/cdp.mjs';
import { ROWS } from '../lib/lines.mjs';

const TOP = 74.604, LOW = 122.624;   // the first line of a page; the same line under 48 pt of space before
const WORD = {
  last: { 12: { Note: TOP, Next: TOP }, 14: { Note: TOP, Next: TOP }, 15: { Note: TOP, Next: TOP } },
  alone: { 12: { Note: TOP, Next: TOP }, 14: { Note: TOP, Next: TOP }, 15: { Note: TOP, Next: TOP } },
  same: { 12: { Note: TOP, Next: LOW }, 14: { Note: TOP, Next: LOW }, 15: { Note: TOP, Next: TOP } },
  mid: { 12: { Note: LOW, Next: TOP }, 14: { Note: LOW, Next: TOP }, 15: { Note: LOW, Next: TOP } },
};
const BREAK = `D.item('br', { type: 'page' })`, SPACED = `{ sp: { b: 48 } }`;
const FORMS = {
  last: `[D.para([D.text('Note'), ${BREAK}]), D.para([D.text('Next')], ${SPACED}), D.para([D.text('Tail')])]`,
  alone: `[D.para([D.text('Note')]), D.para([${BREAK}]), D.para([D.text('Next')], ${SPACED}), D.para([D.text('Tail')])]`,
  same: `[D.para([D.text('Note')]), D.para([${BREAK}, D.text('Next')], ${SPACED}), D.para([D.text('Tail')])]`,
  mid: `[D.para([D.text('Note'), ${BREAK}, D.text('Next')], ${SPACED}), D.para([D.text('Tail')])]`,
};

let page, stop;
before(async () => { stop = await ensureServer(); page = await openPage('quire', { persistence: false, automated: true }); });
after(async () => { try { await page?.close(); } finally { stop?.(); } });

for (const [form, blocks] of Object.entries(FORMS)) {
  test(`space before after a manual page break, the break ${form}: as Word prints it in each layout mode`, async () => {
    for (const compat of [12, 14, 15]) {
      await page.evaluate(`(async () => { const { D } = L, d = D.newDoc(); d.main.blocks = ${blocks}; d.settings.compat = ${compat};
        L.app.loadDoc(d, 'Page break'); await new Promise((r) => setTimeout(r, 400)); })()`);
      const { pages } = await page.evaluate(ROWS);
      assert.deepEqual(pages.map((rows) => rows.map((r) => r[4])), [['Note'], ['Next', 'Tail']], `${form}, mode ${compat}: the text of each page`);
      /* Quire's rows are the tops of the letters' boxes, Word's the tops of its text boxes: the first line of a page is
         the common measure, so each word is compared by how far it stands below that */
      const top = Math.min(pages[0][0][2], pages[1][0][2]);
      const word = WORD[form][compat];
      assert.ok(Math.abs((pages[0][0][2] - top) - (word.Note - TOP)) < 0.5, `${form}, mode ${compat}: "Note" ${pages[0][0][2] - top} pt below the first line, ${word.Note - TOP} in Word`);
      assert.ok(Math.abs((pages[1][0][2] - top) - (word.Next - TOP)) < 0.5, `${form}, mode ${compat}: "Next" ${pages[1][0][2] - top} pt below the first line, ${word.Next - TOP} in Word`);
      /* typing further down lays the second page out again from its first line: nothing above the letter moves */
      await page.evaluate(`(async () => { const { D } = L, d = D.doc, p = d.main.blocks[d.main.blocks.length - 1]; L.ed.setSel(D.pos(p, 4)); L.ed.typeText('s'); await new Promise((r) => setTimeout(r, 300)); })()`);
      const typed = (await page.evaluate(ROWS)).pages;
      assert.deepEqual(typed.map((rows) => rows.map((r) => r[4])), [['Note'], ['Next', 'Tails']], `${form}, mode ${compat}: the text of each page after typing`);
      assert.deepEqual(typed.map((rows) => rows.map((r) => Math.round(r[2] * 10) / 10)), pages.map((rows) => rows.map((r) => Math.round(r[2] * 10) / 10)), `${form}, mode ${compat}: each line where it was before a letter was typed on the second page`);
    }
    assert.deepEqual(page.errors, []);
  });
}

test('a letter typed on a page that the text ran over to leaves its first paragraph at the top, without its space before', async () => {
  for (const compat of [12, 15]) {
    await page.evaluate(`(async () => { const { D } = L, d = D.newDoc(); d.main.blocks = Array.from({ length: 40 }, (_, i) => D.para([D.text('P' + (i + 1))], { sp: { b: 24 } })); d.settings.compat = ${compat};
      L.app.loadDoc(d, 'Overflow'); await new Promise((r) => setTimeout(r, 400)); })()`);
    const tops = async () => (await page.evaluate(ROWS)).pages.map((rows) => rows.map((r) => [r[4].replace(/s$/, ''), Math.round(r[2] * 10) / 10]));
    const loaded = await tops();
    assert.equal(loaded.length, 3, `mode ${compat}: forty paragraphs with 24 pt before take three pages`);
    assert.ok(loaded[0][0][1] - loaded[2][0][1] > 23, `mode ${compat}: the first paragraph of the document keeps its space before, the first of the third page does not`);
    await page.evaluate(`(async () => { const { D } = L, p = D.doc.main.blocks[39]; L.ed.setSel(D.pos(p, 3)); L.ed.typeText('s'); await new Promise((r) => setTimeout(r, 300)); })()`);
    assert.deepEqual(await tops(), loaded, `mode ${compat}: each line where it was before the letter`);
  }
  assert.deepEqual(page.errors, []);
});
