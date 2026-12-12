// Exact comparison within one Chromium build, font set and viewport. Render separately
// so loading a document into the editor cannot change what the corpus driver saves.
import fs from 'node:fs';
import path from 'node:path';
import { ROWS } from '../../tests/lib/lines.mjs';
import { openPage } from './cdp.mjs';

async function render(app, name, data, rows) {
  await corpusTest.fonts();
  corpusTest.reset(name + '/render');
  const bytes = Uint8Array.from(atob(data), c => c.charCodeAt(0));
  const digest = corpusTest.digest;
  const pages = [];
  let reading = true;
  try {
    if (app === 'quire') {
      const { doc } = await L.docx.read(bytes);
      reading = false;
      L.layout.view = 'print';
      L.layout.setZoom(1);
      L.app.loadDoc(doc, name, { saved: true });
      await document.fonts.ready;
      L.layout.render();
      await document.fonts.ready;
      L.layout.render();
      for (const page of rows().pages) pages.push({ rows: page.length, hash: await digest(page) });
    } else if (app === 'lectern') {
      const pres = await L.pptx.read(bytes);
      reading = false;
      L.pres = pres;
      const serializer = new XMLSerializer();
      for (const [index, slide] of pres.slides.entries()) {
        const element = L.render.slide(pres, slide, { mode: 'thumb', index });
        let xml = serializer.serializeToString(element);
        // Object URLs contain a random browser-assigned UUID and the test server port.
        // Replace only those URLs, retaining the identity and contents of each image.
        for (const [id, media] of L.media.all()) if (media.url && xml.includes(media.url)) {
          const hash = await digest(new Uint8Array(await media.view.arrayBuffer()));
          xml = xml.replaceAll(media.url, 'media:' + id + '/' + hash);
        }
        pages.push(await digest(xml));
      }
    } else {
      const wb = await L.xlsxRead.read(bytes);
      reading = false;
      L.app.addBook(wb, name, { type: wb.ooxmlFormat || 'xlsx' });
      await document.fonts.ready;
      // Exercise the actual print path, including chart sheets. Stop at the recorded
      // canvas lines, before encoding JPEGs, assembling a PDF or opening Save As.
      const writer = await L.pdfModule(true);
      writer.jpeg = () => null;
      L.buildPDF = async list => {
        for (const { iw, ih, pw, ph, lines } of list) {
          if (!Array.isArray(lines)) throw new Error('Missing canvas lines');
          pages.push({ rows: lines.length, hash: await digest([iw, ih, pw, ph, lines]) });
        }
      };
      L.saveFile = async () => 'saved';
      L.app.error = e => { throw e; };
      const printed = await L.print.exportPDF({ what: 'workbook', quiet: true });
      if (!printed && L.print.allPages(wb.sheets.filter(s => s.state === 'visible')).length)
        throw new Error('No pages recorded');
    }
    return { status: 'ok', pages, render: await digest(pages) };
  } catch (e) {
    if (!reading) throw e;
    return { status: 'excluded', error: e.message };
  }
}

export async function renderDigests(dir, app, files, jobs) {
  const init = fs.readFileSync(new URL('./repeatable.js', import.meta.url), 'utf8') + '\ncorpusTest.reset = corpusTest.install();';
  const out = path.join(dir, 'rows.jsonl');
  fs.mkdirSync(dir, { recursive: true });
  fs.writeFileSync(out, '');
  let index = 0;
  async function worker() {
    while (index < files.length) {
      const { full, file, sha256 } = files[index++];
      // A new page per file also resets the renderer's private SVG counters and font caches.
      const page = await openPage(app, { persistence: false, automated: true, init });
      try {
        await page.send('Emulation.setDeviceMetricsOverride', { width: 1280, height: 800, deviceScaleFactor: 1, mobile: false });
        const args = [app, file, fs.readFileSync(full).toString('base64')].map(x => JSON.stringify(x));
        const row = await page.evaluate(`(${render})(${args.join(',')}, () => ${ROWS})`);
        const errors = [...page.errors, ...page.requests, ...page.windows, ...page.navigations];
        if (errors.length) throw new Error(errors.join('\n'));
        fs.appendFileSync(out, JSON.stringify({ file, sha256, scenario: 'render', attempted: true, ...row }) + '\n');
      } catch (e) { throw new Error(file + ': ' + e.message); }
      finally { await page.close(); }
    }
  }
  await Promise.all(Array.from({ length: jobs }, worker));
}
