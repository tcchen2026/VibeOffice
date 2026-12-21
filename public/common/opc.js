/* VibeOffice — lossless Open Packaging Conventions carry.
 * Immutable source packages stay outside models/history. Models hold JSON fragments
 * and source identities; writers own reservations, graph traversal and loss reports.
 * Requires common/xml.js; works in Node without a browser DOM.
 */
(function (root) {
  'use strict';
  const L = root.L || (root.L = {}), XML = L.xmlTree;
  const K = (L.opc = {});
  /* The original file itself lacks a part or relationship: an object kept from it was already broken,
     so converting it loses nothing the user had (recorded, not shown). */
  const sourceMissing = message => Object.assign(new Error(message), { code: 'OOXML_SOURCE_MISSING' });
  K.sourceMissing = error => error?.code === 'OOXML_SOURCE_MISSING';
  const NS = K.NS = Object.freeze({
    rel: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
    strictRel: 'http://purl.oclc.org/ooxml/officeDocument/relationships',
    pkg: 'http://schemas.openxmlformats.org/package/2006/relationships',
    ct: 'http://schemas.openxmlformats.org/package/2006/content-types',
    mc: 'http://schemas.openxmlformats.org/markup-compatibility/2006',
    xml: 'http://www.w3.org/XML/1998/namespace', xmlns: 'http://www.w3.org/2000/xmlns/',
    w: 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
    p: 'http://schemas.openxmlformats.org/presentationml/2006/main',
    a: 'http://schemas.openxmlformats.org/drawingml/2006/main',
    s: 'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
  });
  K.KNOWN_NS = Object.freeze({ __proto__: null,
    a: NS.a, r: NS.rel, w: NS.w, p: NS.p, mc: NS.mc,
    wp: 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
    wp14: 'http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing',
    dsp: 'http://schemas.microsoft.com/office/drawing/2008/diagram',
    xdr: 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing', c: 'http://schemas.openxmlformats.org/drawingml/2006/chart',
    a14: 'http://schemas.microsoft.com/office/drawing/2010/main', a16: 'http://schemas.microsoft.com/office/drawing/2014/main',
    x14: 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main', xm: 'http://schemas.microsoft.com/office/excel/2006/main',
    x14ac: 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac', c14: 'http://schemas.microsoft.com/office/drawing/2007/8/2/chart',
    c16: 'http://schemas.microsoft.com/office/drawing/2014/chart', v: 'urn:schemas-microsoft-com:vml',
    o: 'urn:schemas-microsoft-com:office:office', x: 'urn:schemas-microsoft-com:office:excel',
  });
  // Main-part types distinguish templates and macro/slideshow variants even when
  // a file was renamed. These are file-format facts, independent of an app UI.
  K.formats = Object.freeze(Object.assign(Object.create(null), Object.fromEntries([
    ['docx', 'wordprocessingml.document', 'ms-word.document', false, false],
    ['docm', 'wordprocessingml.document', 'ms-word.document', true, false],
    ['dotx', 'wordprocessingml.template', 'ms-word.template', false, true],
    ['dotm', 'wordprocessingml.template', 'ms-word.template', true, true],
    ['xlsx', 'spreadsheetml.sheet', 'ms-excel.sheet', false, false],
    ['xlsm', 'spreadsheetml.sheet', 'ms-excel.sheet', true, false],
    ['xltx', 'spreadsheetml.template', 'ms-excel.template', false, true],
    ['xltm', 'spreadsheetml.template', 'ms-excel.template', true, true],
    ['pptx', 'presentationml.presentation', 'ms-powerpoint.presentation', false, false],
    ['pptm', 'presentationml.presentation', 'ms-powerpoint.presentation', true, false],
    ['ppsx', 'presentationml.slideshow', 'ms-powerpoint.slideshow', false, false],
    ['ppsm', 'presentationml.slideshow', 'ms-powerpoint.slideshow', true, false],
    ['potx', 'presentationml.template', 'ms-powerpoint.template', false, true],
    ['potm', 'presentationml.template', 'ms-powerpoint.template', true, true],
  ].map(([ext, standard, enabled, macro, template]) => {
    const stem = macro ? 'application/vnd.' + enabled : 'application/vnd.openxmlformats-officedocument.' + standard;
    return [ext, Object.freeze({ ext, macro, template, family: standard.split('.')[0],
      contentType: stem + (macro ? ext === 'dotm' ? '.macroEnabledTemplate.main+xml' : '.macroEnabled.main+xml' : '.main+xml'),
      mime: stem + (macro ? '.macroEnabled.12' : '') })];
  }))));
  K.variant = (pkg, fallback) => Object.values(K.formats).find(f => f.contentType === pkg?.type(pkg.main))?.ext || fallback;
  K.relationshipType = type => {
    if (type === NS.strictRel + '/extendedProperties') return NS.rel + '/extended-properties';
    if (type === NS.strictRel + '/customProperties') return NS.rel + '/custom-properties';
    return type?.replace(NS.strictRel + '/', NS.rel + '/');
  };
  const strictURI = uri => uri.replace(/^http:\/\/schemas\.openxmlformats\.org\/(officeDocument|wordprocessingml|drawingml|spreadsheetml|presentationml)\/2006\/(.*)$/, (_, family, rest) =>
    'http://purl.oclc.org/ooxml/' + family + '/' + rest.replace(/(^|\/)(extended-properties|custom-properties)$/, (m, slash, name) => slash + (name === 'extended-properties' ? 'extendedProperties' : 'customProperties')));
  K.strictXML = xml => xml.replace(/(\b(?:xmlns(?::[\w.-]+)?|uri|Type)\s*=\s*)(["'])(.*?)\2/g, (_, key, quote, uri) => key + quote + strictURI(uri) + quote);
  const strictBase = 'http://purl.oclc.org/ooxml/';
  const transitionalURI = uri => uri.replace(/^http:\/\/purl\.oclc\.org\/ooxml\/(officeDocument|wordprocessingml|drawingml|spreadsheetml|presentationml|schemaLibrary)\/(.*)$/, (_, family, rest) =>
    'http://schemas.openxmlformats.org/' + family + '/2006/' + rest.replace(/(^|\/)(extendedProperties|customProperties)$/, (m, slash, name) => slash + (name === 'extendedProperties' ? 'extended-properties' : 'custom-properties')));
  // Generated vocabulary is Transitional. Convert retained Strict XML as a
  // format conversion too, rather than relabelling generated vocabulary Strict.
  // Work on source ranges so unrelated XML and its prefixes stay unchanged.
  K.transitionalXML = function (xml) {
    if (!xml.includes(strictBase)) return xml;
    const changes = [];
    walk(K.parse(xml), el => {
      const pos = XML.source.get(el), dml = el.namespaceURI?.startsWith(strictBase + 'drawingml/'), word = el.namespaceURI === strictBase + 'wordprocessingml/main';
      const percentage = value => /^[-+]?(?:\d+(?:\.\d*)?|\.\d+)%$/.test(value) ? String(Math.round(parseFloat(value) * 1000)) : value;
      for (const a of attrs(el)) {
        let value = a.value;
        if (a.name === 'xmlns' || a.prefix === 'xmlns' || el.localName === 'Relationship' && el.namespaceURI === NS.pkg && a.name === 'Type' || el.localName === 'graphicData' && dml && a.name === 'uri' || el.namespaceURI === K.KNOWN_NS.dsp && el.localName === 'dataModelExt' && a.name === 'minVer') value = transitionalURI(value);
        else if (dml && !a.prefix) value = percentage(value);
        else if (word && el.localName === 'tab' && a.localName === 'pos') {
          const measure = /^([-+]?(?:\d+(?:\.\d*)?|\.\d+))(mm|cm|in|pt|pc|pi)$/.exec(value);
          if (measure) value = String(Math.round(+measure[1] * ({ __proto__: null, mm: 1440 / 25.4, cm: 1440 / 2.54, in: 1440, pt: 20, pc: 240, pi: 240 })[measure[2]]));
        }
        if (value !== a.value) { const p = pos.attrs.find(p => p.name === a.name); changes.push({ start: p.start, end: p.end, value: esc(value, p.quote) }); }
      }
      // ISO/IEC 29500-4 14.11.9: use the twelve-bit value Office/SDK expect.
      if (word && el.localName === 'cnfStyle' && el.getAttributeNS(el.namespaceURI, 'val') == null) {
        const flags = ['firstRow', 'lastRow', 'firstColumn', 'lastColumn', 'oddVBand', 'evenVBand', 'oddHBand', 'evenHBand', 'firstRowLastColumn', 'firstRowFirstColumn', 'lastRowFirstColumn', 'lastRowLastColumn'];
        const value = flags.map(name => /^(1|true|on)$/.test(el.getAttributeNS(el.namespaceURI, name) || '') ? '1' : '0').join('');
        const prefix = el.prefix || attrs(el).find(a => a.prefix && el.lookupNamespaceURI(a.prefix) === el.namespaceURI)?.prefix || 'w';
        const at = pos.openEnd - (xml[pos.openEnd - 2] === '/' ? 2 : 1);
        changes.push({ start: at, end: at, value: (el.lookupNamespaceURI(prefix) ? '' : ' xmlns:' + prefix + '="' + NS.w + '"') + ' ' + prefix + ':val="' + esc(value) + '"' });
      }
      if (el.namespaceURI === K.KNOWN_NS.wp14 && ['pctWidth', 'pctHeight'].includes(el.localName)) {
        const value = percentage(el.textContent);
        if (value !== el.textContent) changes.push({ start: pos.openEnd, end: xml.lastIndexOf('</', pos.end - 1), value });
      }
    });
    if (!changes.length) return xml;
    return K.patch(xml, changes).replace(/(<\?xml\b[^?]*\bencoding\s*=\s*)(["'])(.*?)\2/i, (_, before, quote) => before + quote + 'UTF-8' + quote);
  };
  K.format = (doc, requested, fallback) => {
    const type = requested || doc.ooxmlFormat || K.variant(doc.pkg, fallback);
    if (!K.formats[type]) throw new Error('Unsupported Office file variant: ' + type);
    return K.formats[type];
  };
  const esc = K.esc = XML.esc;
  /* a random (version 4) UUID; the browser gives randomUUID only to secure (https) pages, getRandomValues to every page.
     The suite's one source of them: K.guid below, and the apps' copies, unique keys and GUIDs (tests/insecure.test.mjs). */
  const uuid = K.uuid = () => {
    if (root.crypto.randomUUID) return root.crypto.randomUUID();
    const b = root.crypto.getRandomValues(new Uint8Array(16));
    b[6] = (b[6] & 0x0f) | 0x40; b[8] = (b[8] & 0x3f) | 0x80;
    const x = Array.from(b, (n) => n.toString(16).padStart(2, '0')).join('');
    return `${x.slice(0, 8)}-${x.slice(8, 12)}-${x.slice(12, 16)}-${x.slice(16, 20)}-${x.slice(20)}`;
  };
  const elements = el => Array.from(el.children || []);
  const walk = (el, fn) => { if (el.nodeType === 1) fn(el); for (const c of elements(el)) walk(c, fn); };
  const attrs = el => Array.from(el.attributes || []);
  const ans = (el, a) => a.namespaceURI || (a.prefix ? a.prefix === 'xmlns' ? NS.xmlns : el.lookupNamespaceURI(a.prefix) : a.name === 'xmlns' ? NS.xmlns : '');
  const relAttr = (el, a) => [NS.rel, NS.strictRel].includes(ans(el, a)) || ans(el, a) === K.KNOWN_NS.o && a.localName === 'relid';
  K.parse = text => XML.parse(text, { keepWhitespace: true, source: true, strict: true });
  K.patch = function (text, changes) {
    let end = text.length;
    if (!changes.length) return text;
    const chunks = [];
    for (const c of changes.slice().sort((a, b) => b.start - a.start || b.end - a.end)) {
      if (c.start < 0 || c.end < c.start || c.end > end) throw new Error('Overlapping XML edits');
      chunks.push(text.slice(c.end, end), String(c.value)); end = c.start;
    }
    chunks.push(text.slice(0, end));
    return chunks.reverse().join('');
  };
  K.partXML = function (original, root) {
    const before = XML.source.get(K.parse(original)), after = XML.source.get(K.parse(root));
    return original.slice(0, before.start) + root.slice(after.start, after.end) + original.slice(before.end);
  };
  // Carry all in-scope bindings, including prefixes that appear only inside values
  // (Requires, xsi:type, vendor attributes). Inner redeclarations keep their scope.
  function inherited(el) {
    const chain = []; for (let e = el; e && e.nodeType === 1; e = e.parentNode) chain.unshift(e);
    const bindings = Object.create(null), contextual = Object.create(null), lists = new Map();
    for (const e of chain) for (const a of attrs(e)) {
      if (a.name === 'xmlns' || a.prefix === 'xmlns') bindings[a.name] = a.value;
      else if (ans(e, a) === NS.xml) contextual[a.name] = a.value;
      else if (ans(e, a) === NS.mc) {
        // Prefix aliases still name the same attribute. Prefer the closest
        // spelling so a recovered fragment does not acquire both ns1:Ignorable
        // and mc:Ignorable from its new ancestors.
        const key = a.localName;
        if (!lists.has(key)) lists.set(key, { name: a.name, values: new Set() });
        const list = lists.get(key); list.name = a.name;
        for (const v of a.value.split(/\s+/).filter(Boolean)) list.values.add(v);
      }
    }
    for (const [local, list] of lists) {
      let prefix = list.name.split(':')[0];
      if (bindings['xmlns:' + prefix] !== NS.mc && el.lookupNamespaceURI(prefix) !== NS.mc) {
        prefix = Object.keys(bindings).find(k => k.startsWith('xmlns:') && bindings[k] === NS.mc)?.slice(6);
        if (!prefix) {
          prefix = 'mc'; let i = 0;
          while (bindings['xmlns:' + prefix]) prefix = 'mc' + ++i;
          bindings['xmlns:' + prefix] = NS.mc;
        }
      }
      contextual[prefix + ':' + local] = Array.from(list.values).join(' ');
    }
    // Detached lightweight fragments from older models may lack their ancestor.
    walk(el, e => {
      const prefixes = [e.prefix];
      for (const a of attrs(e)) {
        if (a.prefix && a.prefix !== 'xmlns') prefixes.push(a.prefix);
        if (ans(e, a) === NS.mc || a.localName === 'Requires' && e.namespaceURI === NS.mc || a.name === 'xsi:type') {
          for (const value of a.value.split(/\s+/)) prefixes.push(value.split(':')[0]);
        }
      }
      for (const prefix of prefixes) if (prefix && prefix !== 'xml' && !e.lookupNamespaceURI(prefix) && K.KNOWN_NS[prefix]) bindings['xmlns:' + prefix] = K.KNOWN_NS[prefix];
    });
    return { ...bindings, ...contextual };
  }
  K.serialize = function (el) {
    if (!el) return '';
    const context = inherited(el);
    function write(e, first) {
      if (e.nodeType === 3) return XML.text(e.nodeValue ?? e.data);
      if (e.nodeType === 4) return '<![CDATA[' + e.data + ']]>';
      if (e.nodeType === 8) return '<!--' + e.data + '-->';
      if (e.nodeType === 7) return '<?' + e.target + ' ' + e.data + '?>';
      if (e.nodeType !== 1) return Array.from(e.childNodes || []).map(n => write(n, true)).join('');
      const values = Object.fromEntries(attrs(e).map(a => [a.name, a.value]));
      if (first) for (const [key, value] of Object.entries(context)) {
        if (!Object.hasOwn(values, key)) values[key] = value;
        else if (listsAttribute(e, key)) values[key] = Array.from(new Set((value + ' ' + values[key]).split(/\s+/))).join(' ');
      }
      const tag = '<' + e.nodeName + Object.entries(values).map(([k, v]) => ' ' + k + '="' + esc(v) + '"').join('');
      return e.childNodes.length ? tag + '>' + Array.from(e.childNodes).map(n => write(n, false)).join('') + '</' + e.nodeName + '>' : tag + '/>';
    }
    return write(el, true);
  };
  function listsAttribute(el, name) { const prefix = name.split(':')[0]; return name.includes(':') && el.lookupNamespaceURI(prefix) === NS.mc; }
  K.raw = function (el) {
    const source = XML.source.get(el);
    if (!source || source.end == null) return K.serialize(el);
    const changes = [], added = [];
    for (const [name, value] of Object.entries(inherited(el))) {
      const attr = source.attrs.find(a => a.name === name);
      if (!attr) added.push(' ' + name + '="' + esc(value) + '"');
      else if (listsAttribute(el, name) && el.getAttribute(name) !== value) changes.push({ start: attr.start - source.start, end: attr.end - source.start, value: esc(value, attr.quote) });
    }
    let pos = source.openEnd - source.start - 1;
    if (source.text[source.start + pos - 1] === '/') pos--;
    if (added.length) changes.push({ start: pos, end: pos, value: added.join('') });
    return K.patch(source.text.slice(source.start, source.end), changes);
  };

  K.relsPath = part => { const i = part.lastIndexOf('/'); return part.slice(0, i + 1) + '_rels/' + part.slice(i + 1) + '.rels'; };
  K.owner = name => name === '_rels/.rels' ? '' : name.replace(/(^|\/)\_rels\/([^/]+)\.rels$/, '$1$2');
  // ZIP names and targets enter the graph decoded exactly once. A literal
  // percent from a nonconforming producer is a name character, saved as %25.
  const barePercent = /%(?![0-9a-f]{2})/i;
  const decodePart = path => path.includes('%') ? decodeURIComponent(path.replace(/%(?![0-9a-f]{2})/gi, '%25')) : path;
  const slashes = name => name.replace(/\\/g, '/');
  K.resolve = function (owner, uri) {
    uri = slashes(uri);
    if (/^[a-z][a-z\d+.-]*:|^\/\//i.test(uri)) throw new Error('Invalid internal part URI: ' + uri);
    const hash = uri.indexOf('#'), fragment = hash < 0 ? '' : uri.slice(hash);
    const target = decodePart(hash < 0 ? uri : uri.slice(0, hash));
    const path = target ? target.startsWith('/') ? [] : owner.split('/').slice(0, -1) : owner.split('/');
    for (const segment of target.split('/')) {
      if (!segment || segment === '.') continue;
      if (segment === '..') { if (!path.length) throw new Error('Part URI escapes package'); path.pop(); }
      else path.push(segment);
    }
    return { part: path.join('/'), fragment };
  };
  K.relative = function (owner, target) {
    const from = owner.split('/').slice(0, -1), to = target.split('/');
    while (from.length && to.length && from[0] === to[0]) { from.shift(); to.shift(); }
    return '../'.repeat(from.length) + to.map(s => encodeURIComponent(s).replace(/%3A/gi, ':')).join('/');
  };
  const escapedURI = value => value.replace(/[\u0000-\u0020\u007f-\uffff]+/g, s => encodeURI(s));
  const packages = new Map(), privateData = new WeakMap();
  K.package = id => packages.get(id);
  // Readers can inspect a package before committing to a document. Register
  // it once, on attachment or first use of its identity, so failed imports
  // do not retain the entire archive or advance the document's ID sequence.
  function register(pkg, requested) {
    const state = privateData.get(pkg);
    if (state.id) return state.id;
    const id = requested || uuid();
    if (packages.has(id)) throw new Error('Duplicate source package identity');
    packages.set(id, pkg);
    state.id = id;
    return id;
  }
  K.open = async function (zip, options = {}) {
    if (!(zip instanceof Map)) zip = await L.zip.read(zip);
    const bytes = new Map(), unreadable = new Map();
    for (const entry of new Set(zip.values())) if (!entry.name.endsWith('/')) {
      let name;
      try {
        name = slashes(decodePart(entry.name));
        if (/^\[Content_Types\]\.xml$/i.test(name)) name = '[Content_Types].xml';
        if (/\.rels$/i.test(name)) name = name.replace(/(^|\/)_rels\/([^/]*)\.rels$/i, '$1_rels/$2.rels');
        if (bytes.has(name)) throw new Error('Duplicate package part URI: ' + name);
        bytes.set(name, (await entry.bytes()).slice());
      } catch (error) {
        if (!options.recover) throw error;
        // Readers may still open the readable parts. Never register this as
        // a preservation baseline or hide an error reading a required part.
        name ??= entry.name;
        if (!bytes.has(name)) bytes.set(name, null);
        unreadable.set(name, error);
      }
    }
    return makePackage(bytes, options, unreadable);
  };
  const noRels = Object.freeze([]), noIds = Object.freeze(Object.create(null));
  K.relKind = rel => rel.type.slice(rel.type.lastIndexOf('/') + 1);
  const namedRelationship = r => NAMED_REL.test(r.type) || /\/(worksheet|chartsheet|dialogsheet|xlMacrosheet|xlIntlMacrosheet|slide|header|footer)$/.test(r.type);
  function makePackage(bytes, options = {}, unreadable = new Map()) {
    const rels = new Map(), ids = new Map(), types = new Map(), repaired = new Set(), problems = [];
    const recovered = new Map();
    const problem = (part, why) => problems.push(Object.freeze({ part, why }));
    const parse = name => {
      try { return bytes.get(name) ? K.parse(XML.decode(bytes.get(name))) : null; }
      catch (e) { problem(name, e.message); return null; }
    };
    // A reference finds the stored name unless two names differ only in case.
    const folded = new Map();
    for (const name of bytes.keys()) { const key = name.toLowerCase(); folded.set(key, folded.has(key) ? null : name); }
    const find = name => {
      if (!name) return undefined;
      if (bytes.has(name)) return name;
      const path = slashes(name).replace(/^\//, '');
      return bytes.has(path) ? path : folded.get(path.toLowerCase()) || undefined;
    };
    const stored = name => find(name) || name;
    const defaults = new Map(), overrides = new Map();
    for (const el of elements(parse('[Content_Types].xml') || {})) {
      if (el.localName === 'Default') defaults.set((el.getAttribute('Extension') || '').toLowerCase(), el.getAttribute('ContentType'));
      if (el.localName === 'Override') {
        const name = (el.getAttribute('PartName') || '').replace(/^\//, '');
        try { overrides.set(stored(decodePart(name)), el.getAttribute('ContentType')); }
        catch (e) { problem('[Content_Types].xml', e.message); }
      }
    }
    for (const name of bytes.keys()) {
      types.set(name, overrides.get(name) || defaults.get(name.split('.').pop().toLowerCase()) || null);
      if (!name.endsWith('.rels')) continue;
      const owner = stored(K.owner(name)), list = [], index = Object.create(null);
      const tree = parse(name);
      if (!tree || tree.localName !== 'Relationships') continue;
      const standard = tree.namespaceURI === NS.pkg;
      // Some damaged files and the 2005 preview have a different namespace.
      // Allow a reader to recover their content, but never carry these links
      // into the output alongside the relationships for the converted parts.
      if (!standard && !options.recover) continue;
      for (const el of elements(tree)) {
        if (el.localName !== 'Relationship' || el.namespaceURI !== tree.namespaceURI) continue;
        const external = el.getAttribute('TargetMode') === 'External', target = el.getAttribute('Target') || '';
        try {
          const dest = external ? {} : K.resolve(owner, target);
          if (!external) dest.part = stored(dest.part);
          list.push({ id: el.getAttribute('Id'), type: el.getAttribute('Type') || '', target, external, ...dest });
        } catch (e) { problem(name, e.message); }
      }
      let allocator;
      for (const link of list) {
        const old = index[link.id];
        if (old) {
          // In damaged files an implicit relationship (e.g. fontTable) may
          // share the ID of a picture or sheet. Keep the ID on the explicit
          // reference, reserving every original ID before allocating another.
          allocator ||= new Rels(list);
          const move = namedRelationship(link) && !namedRelationship(old) ? old : link;
          problem(name, 'Duplicate relationship ID: ' + link.id);
          repaired.add(owner);
          move.id = allocator.fresh();
          index[move.id] = move;
        }
        index[link.id] = link;
      }
      if (list.length) {
        for (const link of list) Object.freeze(link);
        if (standard) {
          rels.set(owner, Object.freeze(list));
          ids.set(owner, Object.freeze(index));
        } else {
          recovered.set(owner, Object.freeze(index));
          problem(name, 'Nonstandard relationship namespace');
        }
      }
    }
    const rootRel = rels.get('')?.find(r => !r.external && (r.type === NS.rel + '/officeDocument' || r.type === NS.strictRel + '/officeDocument'));
    const data = name => {
      const part = find(name);
      if (unreadable.has(part)) throw unreadable.get(part);
      return bytes.get(part);
    };
    const text = name => { const b = data(name); return b ? XML.decode(b) : null; };
    const readLinks = owner => {
      const part = stored(owner);
      return ids.get(part) || recovered.get(part) || noIds;
    };
    const error = unreadable.values().next().value;
    const pkg = Object.freeze({
      get id() { return error ? null : register(pkg); }, error, names: Object.freeze(Array.from(bytes.keys())), main: rootRel?.part || null,
      find, has: name => bytes.has(name), type: name => types.get(find(name)) || null,
      rels: owner => rels.get(stored(owner)) || noRels, rel: (owner, id) => ids.get(stored(owner))?.[id], readLinks,
      bytes: name => data(name)?.slice(), text,
      problems: () => problems.slice(),
      // Give readers independent trees. A reader may normalise its own DOM freely.
      xml: name => { const s = text(name); return s == null ? null : K.parse(s); },
    });
    if (!error) {
      privateData.set(pkg, { repaired });
      if (!options.defer || options.id) register(pkg, options.id);
    }
    return pkg;
  }
  /** a preset shape's <a:gd> list: PowerPoint repairs a file whose list names some of the preset's
      adjustment values but not all, so a non-empty list carries every one, in the preset's order,
      defaults filled in (an empty list means all defaults) */
  K.presetAdjust = function (prst, adj) {
    const keys = adj ? Object.keys(adj).filter((k) => isFinite(adj[k])) : [];
    if (!keys.length) return '';
    const preset = K.schema?.presetAdjust?.[prst];
    const list = preset ? preset.map(([name, value]) => [name, name in adj && isFinite(adj[name]) ? adj[name] : value]) : keys.map((k) => [k, adj[k]]);
    return list.map(([name, value]) => '<a:gd name="' + esc(name) + '" fmla="val ' + Math.round(value) + '"/>').join('');
  };
  K.attach = function (doc, pkg) {
    if (pkg?.error) throw pkg.error;
    if (pkg) register(pkg);
    Object.defineProperty(doc, 'pkg', { value: pkg, configurable: true, writable: true, enumerable: false });
    return doc;
  };
  K.subtree = function (pkg, start) {
    const names = new Set(), pending = [start];
    while (pending.length) {
      const part = pending.pop(); if (names.has(part)) continue;
      if (!pkg.has(part)) throw sourceMissing('Missing dependency: ' + part);
      names.add(part);
      for (const r of pkg.rels(part)) if (!r.external) pending.push(r.part);
    }
    return { source: pkg.id, part: start, parts: Array.from(names) };
  };

  const SHARED_SPACE = Object.freeze({ __proto__: null, sldLayoutId: 'sldMasterId' });
  class Identities {
    constructor() { this.spaces = new Map(); this.mapping = new Map(); this.copies = new Map(); }
    canonical(id) { return /^[+-]?\d+$/.test(String(id)) && Number.isSafeInteger(+id) ? String(+id) : String(id); }
    // Masters and layouts share one ID space (PowerPoint repairs a deck where a layout reuses a master's ID).
    space(scope, kind) { const key = JSON.stringify([scope, SHARED_SPACE[kind] || kind]); if (!this.spaces.has(key)) this.spaces.set(key, { used: new Set(), high: 0 }); return this.spaces.get(key); }
    reserve(scope, kind, id) { const s = this.space(scope, kind), value = this.canonical(id); s.used.add(value); if (/^\d+$/.test(value)) s.high = Math.max(s.high, +value); return String(id); }
    fresh(scope, kind) {
      const s = this.space(scope, kind), limits = kind === 'nsid' ? { min: 1, max: 0xFFFFFFFF } : K.schema?.limits[kind] || { min: 0, max: Number.MAX_SAFE_INTEGER };
      let candidate = Math.max(limits.min, s.high + 1);
      // Bounded OOXML integer spaces can end at the original maximum. In that
      // case use a free legal value, never overflow and never rebind an old ID.
      if (candidate > limits.max) candidate = Math.max(1, limits.min);
      while (s.used.has(String(candidate))) candidate++;
      if (candidate > limits.max) throw new Error('No available ' + kind + ' identity');
      return this.reserve(scope, kind, String(candidate));
    }
    key(source, scope, kind, id) { return JSON.stringify([source, scope, kind, this.canonical(id)]); }
    copy(instance, definitions) { this.copies.set(instance, new Set(definitions.map(d => this.key(d.source, d.scope, d.kind, d.id)))); }
    bind(source, scope, kind, id, target, destination = scope, copy = '') {
      this.mapping.set(JSON.stringify([this.key(source, scope, kind, id), destination, copy || '']), this.reserve(destination, kind, target));
    }
    resolve(source, scope, kind, id, options = {}) {
      const original = this.key(source, scope, kind, id), dest = options.scope || scope;
      const copied = options.copy && this.copies.get(options.copy)?.has(original);
      const key = JSON.stringify([original, dest, copied ? options.copy : '']);
      if (this.mapping.has(key)) return this.mapping.get(key);
      if (options.primary === source && dest === scope && !copied) return this.reserve(dest, kind, id);
      if (!this.mapping.has(key)) this.mapping.set(key, this.fresh(dest, kind));
      return this.mapping.get(key);
    }
  }
  K.Identities = Identities;
  function identity(el, a, part) {
    const tag = el.localName, name = a.localName, ns = el.namespaceURI || '';
    const isW = ns === NS.w || ns === 'http://purl.oclc.org/ooxml/wordprocessingml/main';
    const isP = ns === NS.p || ns === 'http://purl.oclc.org/ooxml/presentationml/main';
    const isS = ns === NS.s || ns === 'http://purl.oclc.org/ooxml/spreadsheetml/main';
    let kind, scope = part, definition = false;
    if (isW && tag === 'control' && name === 'name') {
      const m = /^(.*?)(\d+)$/.exec(a.value), prefix = m ? m[1] : a.value + '_';
      return { kind: 'controlName:' + prefix, scope: 'document', id: m ? m[2] : '0', prefix, literal: a.value, definition: true };
    }
    if (isW && tag === 'nsid' && name === 'val' && /^[\da-f]{8}$/i.test(a.value)) {
      return { kind: 'nsid', scope: 'numbering', id: String(parseInt(a.value, 16)), hex: 8, literal: a.value, definition: true };
    }
    if (ns === K.KNOWN_NS.v && (tag === 'shapetype' && name === 'id' || name === 'type' && a.value.startsWith('#'))) {
      const reference = name === 'type', value = a.value.replace(/^#/, ''), m = /^(_x0000_t)(\d+)$/.exec(value);
      return { kind: m ? 'vmlType:' + m[1] : 'vmlType', scope, id: m ? m[2] : value, prefix: (reference ? '#' : '') + (m?.[1] || ''), definition: !reference };
    }
    const vmlDefinition = ns === K.KNOWN_NS.v && (name === 'id' && tag !== 'shapetype' || name === 'spid');
    const vmlReference = ns === K.KNOWN_NS.o && tag === 'OLEObject' && name === 'ShapeID' || isW && tag === 'control' && name === 'shapeid';
    if (vmlDefinition || vmlReference) {
      const m = /^(_x0000_[a-z])(\d+)$/.exec(a.value);
      return { kind: m ? 'vml:' + m[1] : 'vml', scope, id: m ? m[2] : a.value, prefix: m?.[1] || '', definition: vmlDefinition };
    }
    if (tag === 'docPr' && name === 'id' && ns.includes('wordprocessingDrawing')) { kind = 'docPr'; scope = 'document'; definition = true; }
    else if (tag === 'cNvPr' && name === 'id') { kind = 'shape'; definition = true; }
    else if (isP && tag === 'cTn' && name === 'id') { kind = 'timing'; definition = true; }
    else if (isP && tag === 'tn' && name === 'val') kind = 'timing';
    // An OLE preview or an ActiveX control names a shape in the related VML part, not this slide's cNvPr space.
    else if ((isP && name === 'spid' && !['oleObj', 'control'].includes(tag)) || ['stCxn', 'endCxn'].includes(tag) && name === 'id') kind = 'shape';
    else if (isP && name === 'grpId' && ['cTn', 'bldP', 'bldDgm', 'bldOleChart', 'bldGraphic'].includes(tag)) { kind = 'build'; definition = tag !== 'cTn'; }
    else if (isW && name === 'id' && /^(bookmark|perm)(Start|End)$/.test(tag)) { kind = tag.startsWith('bookmark') ? 'bookmark' : 'permission'; definition = tag.endsWith('Start'); }
    else if (isW && name === 'id' && /^(ins|del|moveFrom|moveTo|\w+PrChange|numberingChange|cellIns|cellDel|cellMerge|tblGridChange|tblPrExChange)$/.test(tag)) { kind = 'revision'; scope = 'document'; definition = true; }
    // a move's range shares Word's revision numbers; its end names its start
    else if (isW && name === 'id' && /^move(From|To)Range(Start|End)$/.test(tag)) { kind = 'revision'; scope = 'document'; definition = tag.endsWith('Start'); }
    else if (isP && name === 'id' && ['sldId', 'sldMasterId', 'sldLayoutId'].includes(tag)) { kind = tag; scope = 'presentation'; definition = true; }
    else if (isS && name === 'sheetId') { kind = 'sheet'; scope = 'workbook'; definition = tag === 'sheet'; }
    else if (isS && name === 'cacheId') { kind = 'cache'; scope = 'workbook'; definition = tag === 'pivotCache'; }
    else if (isW && name === 'val' && ['numId', 'abstractNumId'].includes(tag)) { kind = tag; scope = 'numbering'; }
    else if (isW && ((tag === 'num' && name === 'numId') || (tag === 'abstractNum' && name === 'abstractNumId'))) { kind = name; scope = 'numbering'; definition = true; }
    else if (isW && (tag === 'numPicBullet' && name === 'numPicBulletId' || tag === 'lvlPicBulletId' && name === 'val')) { kind = 'numPicBulletId'; scope = 'numbering'; definition = tag === 'numPicBullet'; }
    else if (isW && tag === 'id' && name === 'val' && el.parentNode?.localName === 'sdtPr') { kind = 'control'; scope = 'document'; definition = true; }
    else if (isS && name === 'dxfId') { kind = 'dxf'; scope = 'styles'; }
    return kind ? { kind, scope, id: a.value, definition } : null;
  }
  K.identityAttribute = identity;
  const alternate = new WeakMap(), records = new WeakMap();
  K.alternate = el => alternate.get(el);
  K.alternates = el => records.get(el) || [];
  K.captureAC = function (dom, text) {
    if (records.has(dom)) return records.get(dom);
    const original = dom.nodeName === '#document' ? elements(dom)[0] : dom.documentElement || dom, found = [];
    if (!original) return found;
    let hasAC = false; walk(original, e => { if (e.namespaceURI === NS.mc && e.localName === 'AlternateContent') hasAC = true; });
    if (!hasAC) { records.set(dom, Object.freeze(found)); return found; }
    const raw = text ? K.parse(text) : null;
    function visit(node, source, owner) {
      if (node.namespaceURI === NS.mc && node.localName === 'AlternateContent' && !owner) {
        owner = Object.freeze({ id: uuid(), xml: K.raw(source || node) }); found.push(owner);
      }
      if (owner) alternate.set(node, owner);
      const children = elements(node), rawChildren = source ? elements(source) : [];
      children.forEach((child, i) => visit(child, rawChildren[i], owner));
    }
    visit(original, raw, null); Object.freeze(found); records.set(dom, found); records.set(original, found); return found;
  };
  K.fragment = function (el, context = {}) {
    const ac = alternate.get(el), xml = ac ? ac.xml : K.raw(el);
    const source = context.pkg?.id || context.source, part = context.part || '';
    const parsed = K.parse(xml), deps = [], ids = [], changes = [];
    walk(parsed, e => {
      const pos = XML.source.get(e);
      for (const a of attrs(e)) {
        let token;
        if (relAttr(e, a) && a.value) {
          const rel = context.pkg?.rel(part, a.value);
          token = '\u0001rel:' + deps.length + '\u0001'; deps.push({ source, owner: part, id: a.value, ...rel });
        } else {
          const ref = identity(e, a, part);
          if (ref) { token = '\u0001id:' + ids.length + '\u0001'; ids.push({ source, ...ref }); }
        }
        if (token) { const p = pos.attrs.find(p => p.name === a.name); changes.push({ start: p.start, end: p.end, value: token }); }
      }
    });
    return { xml: K.patch(xml, changes), deps, ids, source, part, record: ac?.id || null };
  };
  // Each token occupies a whole attribute value. Keep unresolved tokens for
  // the writer and escape replacements using the delimiter in the fragment.
  K.replaceRelationships = function (fragment, resolve) {
    return fragment.xml.replace(/\u0001rel:(\d+)\u0001/g, (token, n, at) => {
      const id = resolve(fragment.deps[+n], +n);
      return id == null ? token : esc(id, fragment.xml[at - 1]);
    });
  };
  // Derive a property/subtree from an existing tokenised fragment. Discard metadata
  // for tokens outside the selection, so copied definitions have the right scope.
  K.slice = function (fragment, xml) {
    const deps = [], ids = [], seen = new Map();
    xml = xml.replace(/\u0001(rel|id):(\d+)\u0001/g, (token, kind, n) => {
      if (!seen.has(token)) {
        const input = kind === 'rel' ? fragment.deps : fragment.ids, output = kind === 'rel' ? deps : ids;
        if (!input[+n]) throw new Error('Invalid fragment token');
        seen.set(token, '\u0001' + kind + ':' + output.length + '\u0001'); output.push(input[+n]);
      }
      return seen.get(token);
    });
    return { ...fragment, xml, deps, ids, record: null };
  };
  // SmartArt: a frame's diagram data names a drawing-cache relationship of the frame's own part through
  // dsp:dataModelExt/@relId, outside the relationships namespace. Those relationships go with the frame.
  K.diagramRelated = function (pkg, fragment) {
    const related = [];
    for (const dep of fragment.deps) if (/\/diagramData$/.test(dep.type || '')) {
      let tree; try { tree = pkg.xml(dep.part); } catch (_) { continue; }
      for (const el of tree?.getElementsByTagName('*') || []) if (el.localName === 'dataModelExt') {
        const rel = pkg.rel(fragment.part, el.getAttribute('relId'));
        if (rel) related.push({ source: pkg.id, owner: fragment.part, dataPart: dep.part, ...rel });
      }
    }
    return related;
  };
  K.guid = () => '{' + uuid().toUpperCase() + '}';
  const isGuid = value => /^\{?[\da-f]{8}(?:-[\da-f]{4}){3}-[\da-f]{12}\}?$/i.test(value || '');
  const guidKey = value => '{' + value.replace(/[{}]/g, '').toUpperCase() + '}';
  // Only identity attributes are rewritten. GUID-looking text, links, extension
  // URIs and other user data are not identities merely because they look alike.
  K.remapGuids = function (xml, mapping, names = ['uid', 'id', 'parentId', 'personId', 'mentionId', 'mentionpersonId']) {
    if (!mapping || typeof mapping !== 'function' && !Object.keys(mapping).length) return xml;
    const edits = [];
    walk(K.parse(xml), el => {
      for (const a of attrs(el)) if (names.includes(a.localName) && isGuid(a.value) && !relAttr(el, a)) {
        const next = typeof mapping === 'function' ? mapping(a.value) : (Object.hasOwn(mapping, a.value) && mapping[a.value]) || mapping[guidKey(a.value)];
        if (next && next !== a.value) {
          const p = XML.source.get(el).attrs.find(p => p.name === a.name);
          edits.push({ start: p.start, end: p.end, value: next });
        }
      }
    });
    return K.patch(xml, edits);
  };
  K.duplicate = function (object, options = {}) {
    const copy = JSON.parse(JSON.stringify(object)), fragments = [];
    // GUID definitions can also live in model fields and in parts emitted by an
    // app-owned writer. Return their shared mapping through guidMap so those
    // parts use the same identities. The copy owns the map, including in history.
    const guidMap = options.guidMap || Object.create(null), fields = options.guidFields || [], names = options.guidAttributes || [];
    const allocate = id => { if (isGuid(id)) { const key = guidKey(id); guidMap[key] ||= guidMap[id] || K.guid(); guidMap[id] = guidMap[key]; } };
    for (const id of options.guidValues || []) allocate(id);
    const scan = xml => { if (names.length) walk(K.parse(xml), el => { for (const a of attrs(el)) if (names.includes(a.localName) && !relAttr(el, a)) allocate(a.value); }); };
    for (const xml of options.guidSources || []) scan(xml);
    function guids(v, rewrite = false) {
      if (!v || typeof v !== 'object') return;
      for (const [key, value] of Object.entries(v)) {
        if (typeof value === 'string' && key === 'xml' && /^\s*</.test(value)) {
          if (rewrite) v[key] = K.remapGuids(value, guidMap); else scan(value);
        } else if (typeof value === 'string' && fields.includes(key)) {
          if (rewrite) v[key] = guidMap[value] || (isGuid(value) && guidMap[guidKey(value)]) || value; else if (!options.guidValues) allocate(value);
        } else if (value && typeof value === 'object') guids(value, rewrite);
      }
    }
    if (names.length || fields.length || options.guidValues?.length) { guids(copy); guids(copy, true); }
    const visit = v => {
      if (!v || typeof v !== 'object') return;
      if (typeof v.xml === 'string' && Array.isArray(v.deps) && Array.isArray(v.ids)) { fragments.push(v); return; }
      for (const child of Object.values(v)) visit(child);
    };
    visit(copy);
    const cohort = uuid(), definitions = fragments.flatMap(f => f.ids.filter(i => i.definition));
    const recordIds = new Map();
    for (const f of fragments) {
      f.copy = cohort; f.copyDefinitions = definitions;
      if (f.record) { if (!recordIds.has(f.record)) recordIds.set(f.record, uuid()); f.record = recordIds.get(f.record); }
    }
    return copy;
  };
  /* A loss entry: { id, what, where, action, notify?, place?, detail? }. Every entry is recorded
     for the corpus drivers and tests; only notify: true entries reach the Compatibility Checker.
     Notify only when the user loses content or a working feature (an object removed, SmartArt
     saved as shapes, macros dropped, values Office will overwrite). Repairs of damaged input,
     format normalisation, formatting details behind an edit the user made, and audit catch-alls
     stay silent. `what` is then a plain sentence about the user's content; `place` says where in
     their terms (a sheet, cell or slide); part names and error text go in `where` and `detail`. */
  K.loss = function (doc, entry) {
    if (!entry.id || !entry.what || !['conversion', 'drop'].includes(entry.action)) throw new Error('Loss needs identity, description and action');
    const list = doc.losses || (doc.losses = []), previous = list.findIndex(e => e.id === entry.id);
    if (previous < 0) list.push({ ...entry }); else list[previous] = { ...entry };
    return entry;
  };
  const lossKey = e => JSON.stringify([e.id, e.what, e.where || '', e.action]);
  K.pendingLosses = (doc, entries = doc.losses || []) => entries.filter(e => !(doc.acknowledgedLosses || []).includes(lossKey(e)));
  /** The unacknowledged entries the user is told about before a save. */
  K.noticeLosses = (doc, entries) => K.pendingLosses(doc, entries).filter(e => e.notify === true);
  K.acknowledge = (doc, entries) => { doc.acknowledgedLosses = Array.from(new Set([...(doc.acknowledgedLosses || []), ...entries.map(lossKey)])); };
  K.lossState = doc => ({ entries: doc.losses || [], acknowledged: doc.acknowledgedLosses || [] });
  K.recoverLosses = function (doc, state) {
    if (!state) return;
    // A draft may already contain a conversion. Its original save-time loss can
    // no longer be rediscovered from that package, so keep it after recovery.
    for (const entry of state.entries || []) K.loss(doc, { ...entry, phase: 'recovery' });
    doc.acknowledgedLosses = Array.from(new Set([...(doc.acknowledgedLosses || []), ...(state.acknowledged || [])]));
  };

  // App-owned exceptions are measured on the assembled output, not guessed at
  // open time. This also covers a fragment that was kept by one path but
  // converted by another. Opaque parts already have their own carry/drop ledger.
  K.reportFeatures = function (writer, { accepts, classify, labels }) {
    if (!writer.pkg) return;
    const count = root => {
      const values = new Map();
      if (root) walk(root, el => { const key = classify(el); if (key) values.set(key, (values.get(key) || 0) + 1); });
      return values;
    };
    for (const [key, mode] of writer.classes) {
      const [source, part] = JSON.parse(key);
      if (source !== writer.pkg.id || mode === 'opaque' || !/\.xml$/i.test(part)) continue;
      let before;
      try { before = writer.pkg.xml(part); } catch (_) { continue; } // damaged-part recovery reports its own conversion
      if (!before || !accepts(before)) continue;
      const original = count(before);
      if (!original.size) continue;
      const data = writer.parts.get(writer.mapping.get(key)), after = data == null ? new Map() : count(K.parse(typeof data === 'string' ? data : XML.decode(data)));
      for (const [feature, total] of original) {
        const missing = total - (after.get(feature) || 0);
        // A measured catch-all: user deletions count too, so only labels marked notify are shown
        const label = typeof labels[feature] === 'string' ? { text: labels[feature] } : labels[feature];
        if (missing > 0) writer.loss({ id: 'content:' + part + ':' + feature, what: label.text + ' (' + missing + ').', where: part, action: 'conversion', notify: !!label.notify });
      }
    }
  };

  /** Replace owned children only; preserve every other child and its relative anchor.
   * replacements: expanded element name -> XML string(s), or [] to remove that property.
   * type: generated schema type, e.g. 'a:CT_ShapeProperties'.
   */
  K.merge = function (xml, replacements, type) {
    if (!Object.keys(replacements).length) return xml;
    const tree = K.parse(xml), pos = XML.source.get(tree), slots = K.schema?.types[type];
    if (!slots) throw new Error('No schema order for ' + type);
    const aliases = Object.fromEntries(['w', 'p', 'a', 's', 'rel'].map(k => [NS[k], 'http://purl.oclc.org/ooxml/' + ({ __proto__: null, w: 'wordprocessingml/main', p: 'presentationml/main', a: 'drawingml/main', s: 'spreadsheetml/main', rel: 'officeDocument/relationships' })[k]]));
    const canonical = name => { for (const [transitional, strict] of Object.entries(aliases)) name = name.replace('{' + strict + '}', '{' + transitional + '}'); return name; };
    const expanded = name => canonical(name.startsWith('{') ? name : '{' + K.schema.namespaces[name.split(':')[0]] + '}' + name.split(':')[1]);
    const strict = Object.values(aliases).includes(tree.namespaceURI);
    const replacement = xml => strict ? xml.replace(/(xmlns(?::[\w.-]+)?\s*=\s*)(["'])(.*?)\2/g, (m, key, quote, uri) => key + quote + (aliases[uri] || uri) + quote) : xml;
    replacements = Object.fromEntries(Object.entries(replacements).map(([name, values]) => [canonical(name), [values].flat().map(replacement)]));
    const rank = new Map(); slots.forEach((slot, i) => slot.forEach(name => { if (!rank.has(expanded(name))) rank.set(expanded(name), i); }));
    const entries = [], seen = new Set(); let previous = -1, cursor = pos.openEnd, serial = 0;
    const add = (text, order) => { if (text) entries.push({ text, order, serial: serial++ }); };
    const childRank = child => {
      const name = canonical('{' + child.namespaceURI + '}' + child.localName);
      if (rank.has(name)) return rank.get(name);
      if (child.namespaceURI === NS.mc && ['AlternateContent', 'Choice', 'Fallback'].includes(child.localName)) {
        const slots = elements(child).map(childRank).filter(n => n != null);
        if (slots.length) return Math.min(...slots);
      }
    };
    for (const child of elements(tree)) {
      const cp = XML.source.get(child), name = canonical('{' + child.namespaceURI + '}' + child.localName);
      add(xml.slice(cursor, cp.start), previous);
      const known = childRank(child), order = known ?? previous;
      if (known != null) previous = order;
      if (Object.prototype.hasOwnProperty.call(replacements, name)) {
        if (!seen.has(name)) for (const value of [replacements[name]].flat()) add(value, order);
        seen.add(name);
      } else add(xml.slice(cp.start, cp.end), order);
      cursor = cp.end;
    }
    const self = /\/>$/.test(xml.slice(pos.start, pos.openEnd));
    const closeAt = self ? pos.openEnd : xml.lastIndexOf('</', pos.end - 1);
    add(xml.slice(cursor, closeAt), previous);
    for (const [name, values] of Object.entries(replacements)) if (!seen.has(name)) {
      if (!rank.has(name)) throw new Error('Owned child is absent from the schema table: ' + name);
      for (const value of [values].flat()) add(value, rank.get(name));
    }
    const inner = entries.sort((a, b) => a.order - b.order || a.serial - b.serial).map(e => e.text).join('');
    return self ? xml.slice(0, pos.openEnd - 2) + '>' + inner + '</' + tree.nodeName + '>' + xml.slice(pos.end) : xml.slice(0, pos.openEnd) + inner + xml.slice(closeAt);
  };

  // Unordered settings/property bags only. Content and ordered schema elements
  // use model generation or merge() with its schema table instead.
  K.mergeBag = function (xml, replacements, key = el => '{' + el.namespaceURI + '}' + el.localName) {
    const tree = K.parse(xml), pos = XML.source.get(tree), edits = [], seen = new Set();
    for (const el of elements(tree)) {
      const id = key(el);
      if (!Object.prototype.hasOwnProperty.call(replacements, id)) continue;
      const p = XML.source.get(el), value = seen.has(id) ? '' : [replacements[id]].flat().join('');
      seen.add(id); edits.push({ start: p.start, end: p.end, value });
    }
    const extra = Object.entries(replacements).filter(([id]) => !seen.has(id)).flatMap(([, value]) => [value].flat()).join('');
    if (extra) {
      const self = xml[pos.openEnd - 2] === '/';
      const at = self ? pos.openEnd - 2 : pos.end - tree.nodeName.length - 3;
      edits.push({ start: at, end: self ? pos.openEnd : at, value: self ? '>' + extra + '</' + tree.nodeName + '>' : extra });
    }
    return K.patch(xml, edits);
  };

  // Settings attributes are a property bag too. Keep unknown attributes and
  // children lexically, including the original prefixes and quote style.
  K.attributes = function (xml, changes) {
    const tree = K.parse(xml), pos = XML.source.get(tree), edits = [], added = [];
    for (const [name, value] of Object.entries(changes)) {
      const a = pos.attrs.find(a => a.name === name);
      if (a) {
        if (value == null) {
          const start = xml.lastIndexOf(name, a.start - 2);
          edits.push({ start, end: a.end + 1, value: '' });
        } else edits.push({ start: a.start, end: a.end, value: esc(value, a.quote) });
      } else if (value != null) added.push(' ' + name + '="' + esc(value) + '"');
    }
    if (added.length) {
      const at = pos.openEnd - (xml[pos.openEnd - 2] === '/' ? 2 : 1);
      edits.push({ start: at, end: at, value: added.join('') });
    }
    return K.patch(xml, edits);
  };
  // Fragments are self-contained in history/clipboard, but a rewritten part
  // needs only one set of namespace declarations. Keep real local rebindings:
  // removing an inner reset after a different ancestor binding changes names.
  // End of the root start tag, past the declaration, comments and processing instructions (-1 if unsure).
  function rootOpenEnd(xml) {
    let i = 0;
    for (;;) {
      i = xml.indexOf('<', i); if (i < 0) return -1;
      if (xml[i + 1] === '?') { i = xml.indexOf('?>', i); if (i < 0) return -1; i += 2; continue; }
      if (xml.startsWith('<!--', i)) { i = xml.indexOf('-->', i); if (i < 0) return -1; i += 3; continue; }
      if (xml[i + 1] === '!') return -1;
      break;
    }
    for (let j = i + 1, quote = null; j < xml.length; j++) {
      const c = xml[j];
      if (quote) { if (c === quote) quote = null; } else if (c === '"' || c === "'") quote = c; else if (c === '>') return j + 1;
    }
    return -1;
  }
  K.hoistNamespaces = function (xml) {
    // Fast path for large generated parts (worksheets): nothing below the root declares a
    // namespace or lists Ignorable, and the root's own list is already normal.
    const end = rootOpenEnd(xml);
    if (end > 0 && xml.indexOf('xmlns', end) < 0 && xml.indexOf('Ignorable', end) < 0) {
      const m = /[\s:]Ignorable\s*=\s*(["'])([^"']*)\1/.exec(xml.slice(0, end));
      if (!m || m[2] === m[2].trim().split(/\s+/).filter(Boolean).join(' ')) return xml;
    }
    const tree = K.parse(xml), rootPos = XML.source.get(tree);
    const bindings = new Map(), additions = Object.create(null), edits = [], ignorable = new Set();
    const declarations = new Map(), nodes = [];
    const namespacePrefix = a => a.name === 'xmlns' ? '' : a.prefix === 'xmlns' ? a.localName : null;
    for (const a of attrs(tree)) {
      const p = namespacePrefix(a); if (p != null) bindings.set(p, a.value);
    }
    walk(tree, el => {
      nodes.push(el);
      for (const a of attrs(el)) {
        const p = namespacePrefix(a); if (!p || p === 'xml') continue;
        if (!declarations.has(p)) declarations.set(p, new Map());
        const counts = declarations.get(p); counts.set(a.value, (counts.get(a.value) || 0) + 1);
      }
    });
    const declare = (prefix, uri) => { bindings.set(prefix, uri); additions['xmlns:' + prefix] = uri; return prefix; };
    for (const [prefix, values] of declarations) if (!bindings.has(prefix)) {
      const uri = [...values].sort((a, b) => b[1] - a[1])[0][0];
      declare(prefix, uri);
    }
    const ignAttr = attrs(tree).find(a => a.localName === 'Ignorable' && tree.lookupNamespaceURI(a.prefix) === NS.mc);
    if (ignAttr) for (const p of ignAttr.value.trim().split(/\s+/).filter(Boolean)) ignorable.add(p);
    const rootPrefix = (wanted, uri) => {
      if (bindings.get(wanted) === uri) return wanted;
      for (const [prefix, value] of bindings) if (prefix && value === uri) return prefix;
      let prefix = wanted || 'ns', i = 1;
      while (bindings.has(prefix)) prefix = (wanted || 'ns') + '_' + i++;
      return declare(prefix, uri);
    };
    const remove = (el, a) => {
      const pos = XML.source.get(el), original = pos.attrs.find(p => p.name === a.name);
      let start = xml.lastIndexOf(a.name, original.start - 2);
      while (start > pos.start && /\s/.test(xml[start - 1])) start--;
      edits.push({ start, end: original.end + 1, value: '' });
    };
    for (const el of nodes) {
      if (el === tree) continue;
      for (const a of attrs(el)) {
        const prefix = namespacePrefix(a);
        if (prefix != null && bindings.get(prefix) === a.value) {
          const inherited = el.parentNode?.lookupNamespaceURI(prefix || null);
          if (inherited == null || inherited === a.value) remove(el, a);
        } else if (a.localName === 'Ignorable' && el.lookupNamespaceURI(a.prefix) === NS.mc) {
          let resolved = true;
          for (const prefix of a.value.trim().split(/\s+/).filter(Boolean)) {
            const uri = el.lookupNamespaceURI(prefix);
            if (uri) ignorable.add(rootPrefix(prefix, uri)); else resolved = false;
          }
          if (resolved) {
            // Preserve*/ProcessContent must name namespaces in Ignorable on
            // this same element (MC and the Office SDK require it). Their
            // scope cannot be widened by moving the processing rule to root.
            const required = new Set(attrs(el).filter(p => /^(PreserveAttributes|PreserveElements|ProcessContent)$/.test(p.localName) && ans(el, p) === NS.mc)
              .flatMap(p => p.value.trim().split(/\s+/).filter(Boolean).map(v => v.split(':')[0])));
            const local = a.value.trim().split(/\s+/).filter(p => required.has(p));
            if (!local.length) remove(el, a);
            else if (local.join(' ') !== a.value) {
              const p = XML.source.get(el).attrs.find(p => p.name === a.name);
              edits.push({ start: p.start, end: p.end, value: esc(local.join(' '), p.quote) });
            }
          }
        }
      }
    }
    if (ignorable.size) {
      const name = ignAttr?.name || rootPrefix('mc', NS.mc) + ':Ignorable';
      if (!ignAttr || ignAttr.value !== [...ignorable].join(' ')) additions[name] = [...ignorable].join(' ');
    }
    // Root edits use the same lexical attribute helper as property merges;
    // children, processing instructions, entities and quote styles stay intact.
    if (Object.keys(additions).length) {
      const open = xml.slice(rootPos.start, rootPos.openEnd);
      const self = open.endsWith('/>'), standalone = self ? open : open + '</' + tree.nodeName + '>';
      const patched = K.attributes(standalone, additions);
      edits.push({ start: rootPos.start, end: rootPos.openEnd, value: self ? patched : patched.slice(0, patched.length - tree.nodeName.length - 3) });
    }
    return K.patch(xml, edits);
  };
  const equal = (a, b) => JSON.stringify(a ?? null) === JSON.stringify(b ?? null);
  K.properties = function (xml, generated, current, previous, owned) {
    const replacements = {}, old = elements(K.parse(xml)), fresh = elements(K.parse(generated));
    for (const [key, tag] of Object.entries(owned)) if (!equal(current?.[key], previous?.[key])) {
      const a = old.find(e => e.localName === tag), b = fresh.find(e => e.localName === tag), node = a || b;
      if (node) replacements['{' + node.namespaceURI + '}' + tag] = b ? K.raw(b) : [];
    }
    return K.mergeBag(xml, replacements);
  };
  K.customProperties = function (xml, generated, current = {}, previous = {}) {
    const tree = K.parse(xml), fresh = elements(K.parse(generated)), replacements = Object.create(null), names = new Set();
    let pid = Math.max(1, ...elements(tree).map(e => +e.getAttribute('pid') || 0));
    for (const el of elements(tree)) {
      const name = el.getAttribute('name'); names.add(name);
      if (!Object.prototype.hasOwnProperty.call(current, name)) replacements[name] = [];
      else if (!equal(current[name], previous[name])) {
        const node = fresh.find(e => e.getAttribute('name') === name);
        if (node) { node.setAttribute('pid', el.getAttribute('pid')); replacements[name] = K.serialize(node); }
      }
    }
    for (const el of fresh) if (!names.has(el.getAttribute('name'))) {
      el.setAttribute('pid', String(++pid)); replacements[el.getAttribute('name')] = K.serialize(el);
    }
    return K.mergeBag(xml, replacements, e => e.getAttribute('name'));
  };

  const direct = (el, name) => elements(el).find(e => e.localName === name);
  function outerFrames(tree) {
    const names = new Set(['sp', 'pic', 'graphicFrame', 'grpSp', 'contentPart', 'model3d', 'wsp', 'wgp', 'spTree', 'shape', 'rect', 'oval', 'group']);
    const out = [];
    function scan(e, inside) {
      if (e !== tree && inside && names.has(e.localName)) return;
      if (e.localName === 'xfrm') out.push(e);
      for (const c of elements(e)) scan(c, inside || names.has(e.localName));
    }
    scan(tree, false); return out;
  }
  function anchorNodes(tree) {
    const all = []; walk(tree, e => all.push(e));
    return {
      frames: outerFrames(tree),
      word: all.filter(e => ['inline', 'anchor'].includes(e.localName) && (e.namespaceURI || '').includes('wordprocessingDrawing')),
      sheet: all.filter(e => ['twoCellAnchor', 'oneCellAnchor', 'absoluteAnchor'].includes(e.localName) && (e.namespaceURI || '').includes('spreadsheetDrawing')),
      vml: all.filter(e => e.namespaceURI === K.KNOWN_NS.v && e.hasAttribute('style') && !all.some(p => p !== e && p.namespaceURI === K.KNOWN_NS.v && p.localName === 'group' && isAncestor(p, e))),
    };
  }
  function isAncestor(parent, child) { for (let p = child.parentNode; p; p = p.parentNode) if (p === parent) return true; return false; }
  K.getBox = function (xml) {
    const root = K.parse(xml), nodes = anchorNodes(root), pt = v => +v / 12700;
    const frame = nodes.frames[0], off = frame && direct(frame, 'off'), ext = frame && direct(frame, 'ext');
    const box = off && ext ? { x: pt(off.getAttribute('x')), y: pt(off.getAttribute('y')), w: pt(ext.getAttribute('cx')), h: pt(ext.getAttribute('cy')), rot: +(frame.getAttribute('rot') || 0) / 60000, flipH: /^(1|true)$/.test(frame.getAttribute('flipH')), flipV: /^(1|true)$/.test(frame.getAttribute('flipV')) } : {};
    if (nodes.word.length) {
      const w = nodes.word[0], size = direct(w, 'extent'); box.kind = w.localName;
      if (size) { box.w = pt(size.getAttribute('cx')); box.h = pt(size.getAttribute('cy')); }
      for (const [key, tag] of [['x', 'positionH'], ['y', 'positionV']]) {
        const offset = direct(direct(w, tag) || {}, 'posOffset'); if (offset) box[key] = pt(offset.textContent);
      }
      const simple = direct(w, 'simplePos');
      if (simple && ['1', 'true'].includes(w.getAttribute('simplePos'))) { box.x = pt(simple.getAttribute('x')); box.y = pt(simple.getAttribute('y')); }
    } else if (nodes.sheet.length) {
      const s = nodes.sheet[0]; box.kind = s.localName;
      for (const side of ['from', 'to']) {
        const anchor = direct(s, side); if (!anchor) continue;
        box[side] = { c: +direct(anchor, 'col').textContent, r: +direct(anchor, 'row').textContent, cOff: pt(direct(anchor, 'colOff').textContent), rOff: pt(direct(anchor, 'rowOff').textContent) };
      }
      const position = direct(s, 'pos'), size = direct(s, 'ext');
      if (position) { box.x = pt(position.getAttribute('x')); box.y = pt(position.getAttribute('y')); }
      if (size) { box.w = pt(size.getAttribute('cx')); box.h = pt(size.getAttribute('cy')); }
    } else if (nodes.vml.length) {
      box.kind = 'vml';
      const style = Object.fromEntries(nodes.vml[0].getAttribute('style').split(';').filter(s => s.includes(':')).map(s => { const i = s.indexOf(':'); return [s.slice(0, i).trim(), s.slice(i + 1).trim()]; }));
      const points = v => { const n = parseFloat(v); return /in$/i.test(v) ? n * 72 : /cm$/i.test(v) ? n * 72 / 2.54 : /mm$/i.test(v) ? n * 72 / 25.4 : /px$/i.test(v) ? n * 0.75 : n; };
      for (const [key, name] of [['x', 'left'], ['y', 'top'], ['w', 'width'], ['h', 'height']]) if (style[name] || style['margin-' + name]) box[key] = points(style['margin-' + name] || style[name]);
      walk(nodes.vml[0], el => {
        if (el.localName !== 'Anchor' || el.namespaceURI !== K.KNOWN_NS.x) return;
        const values = el.textContent.split(',').map(Number);
        if (values.length === 8) for (const [side, base] of [['from', 0], ['to', 4]]) box[side] = { c: values[base], r: values[base + 2], cFraction: values[base + 1] / 1024, rFraction: values[base + 3] / 256 };
      });
    } else box.kind = 'drawing';
    return box;
  };
  K.setBox = function (xml, box) {
    for (const key of ['x', 'y', 'w', 'h', 'rot']) if (box[key] != null && !Number.isFinite(box[key])) throw new Error('Invalid box ' + key);
    const root = K.parse(xml), nodes = anchorNodes(root), edits = [], insertions = new Map();
    const emu = n => Math.round(n * 12700);
    function attr(el, name, value) {
      if (!el || value == null) return;
      const previous = el.getAttribute(name);
      if (previous === String(value) || previous != null && typeof value === 'number' && +previous === value) return;
      // an absent rotation or flip is already the default
      if (previous == null && ['rot', 'flipH', 'flipV'].includes(name) && ['0', 0].includes(value)) return;
      const p = XML.source.get(el), a = p.attrs.find(a => a.name === name);
      // Keep the writer's &apos; spelling for font names in VML styles.
      if (a) edits.push({ start: a.start, end: a.end, value: esc(value, "'") });
      else { const pos = p.openEnd - (xml[p.openEnd - 2] === '/' ? 2 : 1); insertions.set(pos, (insertions.get(pos) || '') + ' ' + name + '="' + esc(value, "'") + '"'); }
    }
    function text(el, value) {
      if (!el || value == null) return;
      const p = XML.source.get(el), self = xml[p.openEnd - 2] === '/';
      edits.push(self ? { start: p.openEnd - 2, end: p.openEnd, value: '>' + esc(value) + '</' + el.nodeName + '>' } : { start: p.openEnd, end: xml.lastIndexOf('</', p.end - 1), value: esc(value) });
    }
    for (const frame of nodes.frames) {
      const off = direct(frame, 'off'), ext = direct(frame, 'ext');
      if (!nodes.word.length && !nodes.sheet.length) { if (box.x != null) attr(off, 'x', emu(box.x)); if (box.y != null) attr(off, 'y', emu(box.y)); }
      if (box.w != null) attr(ext, 'cx', Math.max(0, emu(box.w))); if (box.h != null) attr(ext, 'cy', Math.max(0, emu(box.h)));
      if (![NS.p, 'http://purl.oclc.org/ooxml/presentationml/main'].includes(frame.namespaceURI)) {
        if (box.rot != null) attr(frame, 'rot', Math.round(box.rot * 60000));
        for (const key of ['flipH', 'flipV']) if (box[key] != null) attr(frame, key, box[key] ? '1' : '0');
      }
    }
    for (const word of nodes.word) {
      const ext = direct(word, 'extent'); if (box.w != null) attr(ext, 'cx', Math.max(0, emu(box.w))); if (box.h != null) attr(ext, 'cy', Math.max(0, emu(box.h)));
      for (const [key, tag] of [['x', 'positionH'], ['y', 'positionV']]) if (box[key] != null) {
        const position = direct(word, tag), offset = position && direct(position, 'posOffset');
        if (offset) text(offset, emu(box[key]));
        else if (position) {
          const align = direct(position, 'align');
          if (align) { const p = XML.source.get(align), prefix = position.prefix ? position.prefix + ':' : ''; edits.push({ start: p.start, end: p.end, value: '<' + prefix + 'posOffset>' + emu(box[key]) + '</' + prefix + 'posOffset>' }); }
        }
      }
      const simple = direct(word, 'simplePos'); if (['1', 'true'].includes(word.getAttribute('simplePos'))) { if (box.x != null) attr(simple, 'x', emu(box.x)); if (box.y != null) attr(simple, 'y', emu(box.y)); }
      if (box.effectExtent) for (const key of ['l', 't', 'r', 'b']) if (box.effectExtent[key] != null) attr(direct(word, 'effectExtent'), key, emu(box.effectExtent[key]));
    }
    for (const sheet of nodes.sheet) {
      for (const side of ['from', 'to']) if (box[side]) {
        const anchor = direct(sheet, side); if (!anchor) continue;
        for (const [key, name] of [['c', 'col'], ['r', 'row'], ['cOff', 'colOff'], ['rOff', 'rowOff']]) if (box[side][key] != null) text(direct(anchor, name), key.endsWith('Off') ? emu(box[side][key]) : box[side][key]);
      }
      const off = direct(sheet, 'pos'), ext = direct(sheet, 'ext');
      if (box.x != null) attr(off, 'x', emu(box.x)); if (box.y != null) attr(off, 'y', emu(box.y));
      if (box.w != null) attr(ext, 'cx', Math.max(0, emu(box.w))); if (box.h != null) attr(ext, 'cy', Math.max(0, emu(box.h)));
    }
    for (const vml of nodes.vml) {
      let style = vml.getAttribute('style');
      const setStyle = (name, value) => {
        const re = new RegExp('(^|;)(\\s*' + name + '\\s*:)[^;]*');
        style = re.test(style) ? style.replace(re, (_, before, label) => before + label + value) : style + (style.endsWith(';') ? '' : ';') + name + ':' + value;
      };
      for (const [key, property] of [['x', 'left'], ['y', 'top'], ['w', 'width'], ['h', 'height']]) if (box[key] != null) {
        const name = new RegExp('(?:^|;)\\s*margin-' + property + '\\s*:').test(style) ? 'margin-' + property : property;
        const re = new RegExp('(^|;)(\\s*' + name + '\\s*:)[^;]*');
        style = re.test(style) ? style.replace(re, (_, before, label) => before + label + box[key] + 'pt') : style + (style.endsWith(';') ? '' : ';') + name + ':' + box[key] + 'pt';
      }
      if (box.x != null) setStyle('mso-position-horizontal', 'absolute');
      if (box.y != null) setStyle('mso-position-vertical', 'absolute');
      if (box.rot != null) setStyle('rotation', box.rot);
      if (box.flipH != null || box.flipV != null) {
        const old = /(?:^|;)\s*flip\s*:([^;]*)/.exec(style)?.[1] || '';
        const h = box.flipH ?? old.includes('x'), v = box.flipV ?? old.includes('y');
        setStyle('flip', (h ? 'x' : '') + (v ? 'y' : '') || 'none');
      }
      attr(vml, 'style', style);
      walk(vml, el => {
        if (el.localName !== 'Anchor' || el.namespaceURI !== K.KNOWN_NS.x) return;
        const values = el.textContent.split(',').map(Number);
        if (values.length !== 8) throw new Error('Invalid VML cell anchor');
        for (const [side, base] of [['from', 0], ['to', 4]]) if (box[side]) {
          const a = box[side]; if (a.c != null) values[base] = a.c; if (a.r != null) values[base + 2] = a.r;
          if (a.cFraction != null) values[base + 1] = Math.round(a.cFraction * 1024); if (a.rFraction != null) values[base + 3] = Math.round(a.rFraction * 256);
        }
        if (box.from || box.to) text(el, values.join(', '));
      });
    }
    for (const [pos, value] of insertions) edits.push({ start: pos, end: pos, value });
    return K.patch(xml, edits);
  };

  class Rels {
    constructor(original = []) {
      this.original = original; this.list = []; this.reserved = new Set(original.map(r => r.id)); this.high = 0;
      for (const id of this.reserved) { const m = /^rId(\d+)$/.exec(id); if (m) this.high = Math.max(this.high, +m[1]); }
    }
    fresh() {
      let id;
      do {
        // A damaged input may have an ID too large to increment exactly.
        if (this.high >= Number.MAX_SAFE_INTEGER) this.high = 0;
        id = 'rId' + ++this.high;
      } while (this.reserved.has(id));
      this.reserved.add(id);
      return id;
    }
    add(type, target, external = false, preferred) {
      type = K.relationshipType(type);
      const same = r => K.relationshipType(r.type) === type && r.target === target && !!r.external === !!external;
      if (preferred) {
        const hit = this.list.find(r => r.id === preferred);
        if (hit) { if (!same(hit)) throw new Error('Relationship identity rebound: ' + preferred); return hit.id; }
      } else {
        const hit = this.list.find(same); if (hit) return hit.id;
        preferred = this.original.find(r => same(r) && !this.list.some(x => x.id === r.id))?.id;
      }
      const id = preferred || this.fresh();
      if (preferred) this.reserved.add(id);
      this.list.push({ id, type, target, external: !!external }); return id;
    }
    xml() {
      return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="' + NS.pkg + '">' + this.list.map(r => '<Relationship Id="' + esc(r.id) + '" Type="' + esc(r.type) + '" Target="' + esc(r.external ? r.target : escapedURI(r.target)) + '"' + (r.external ? ' TargetMode="External"' : '') + '/>').join('') + '</Relationships>';
    }
  }
  K.Rels = Rels;
  // An original target is written back as it was only if it names the stored part exactly (not in another case)
  const literal = (owner, target, part) => { try { return !barePercent.test(target) && !target.includes('\\') && K.resolve(owner, target).part === part; } catch (_) { return false; } };
  // Elements whose relationship may go when its target is missing: the chart keeps its cached values
  const OPTIONAL_REFERENCE = new Set(['externalData']);
  const officeNull = (pkg, r) => r.target === 'NULL' && !pkg.has(r.part || 'NULL');
  // The parts an original uses: reached through relationships from the package root, where a relationship of a
  // type its owner must name by id (r:embed, r:id…) counts only if the owner's markup names it.
  const NAMED_REL = /\/(image|oleObject|package|chart|chartUserShapes|diagramData|diagramLayout|diagramQuickStyle|diagramColors|video|audio|media|drawing|vmlDrawing|control|hyperlink|slicer|timeline)$/;
  // Which of the parts in question the original used. Only the owners on a path to one of them are walked, and
  // an owner's markup is read only there, never for a whole save.
  function usage(pkg, parts) {
    const incoming = new Map(), lead = new Set(), stack = parts.slice(), used = new Set(), pending = [''], texts = new Map();
    for (const owner of ['', ...pkg.names]) for (const r of pkg.rels(owner)) if (!r.external) {
      if (!incoming.has(r.part)) incoming.set(r.part, []);
      incoming.get(r.part).push(owner);
    }
    while (stack.length) { const part = stack.pop(); if (lead.has(part)) continue; lead.add(part); for (const owner of incoming.get(part) || []) if (owner) stack.push(owner); }
    const names = (owner, id) => {
      if (!texts.has(owner)) texts.set(owner, /\.(xml|vml)$/i.test(owner) ? pkg.text(owner) || '' : null);
      const text = texts.get(owner); return text == null || text.includes('"' + id + '"');
    };
    while (pending.length) {
      const owner = pending.pop();
      for (const r of pkg.rels(owner)) {
        if (r.external || !lead.has(r.part) || used.has(r.part) || !pkg.has(r.part)) continue;
        if (owner && NAMED_REL.test(K.relationshipType(r.type) || '') && !names(owner, r.id)) continue;
        used.add(r.part); pending.push(r.part);
      }
    }
    return used;
  }
  const DIAGRAM_PART = /\/diagram(?:Data|Layout|QuickStyle|Colors)$/;
  const signatureRel = type => /^http:\/\/schemas\.openxmlformats\.org\/package\/2006\/relationships\/digital-signature\//.test(type || '');
  const identityHint = /docPr|cNvPr|cTn|bookmark|permStart|permEnd|sldId|sldMasterId|sldLayoutId|sheetId|cacheId|numId|abstractNumId|PicBulletId|sdtPr|dxf|_x0000_|PrChange|numberingChange|cellIns|cellDel|cellMerge|<(?:[\w.-]+:)?(?:nsid|ins|del|moveFrom|moveTo)(?:Range(?:Start|End))?(?=[\s/>])/;
  // A reader that scans a large body separately can mark its offsets in the immutable
  // source. Never keep the decoded string (or a slice of it) in the model or package.
  K.markBulkRange = function (pkg, part, from, to) {
    const state = privateData.get(pkg);
    if (state && to > from) (state.bulk ||= new Map()).set(pkg.find(part), { from, to });
  };
  function bulkIdentities(xml, name, range) {
    const body = xml.slice(range.from, range.to);
    // All attributes used by identity() end in id (any case), name, type or val.
    // dxfs also reserves its children's positions. A prefix on an ordinary row, or
    // a word like "dxf" in formula text, should not make us visit every cell.
    if (!/(?:[iI][dD]|name|type|val)\s*=|dxfs/.test(body)) {
      xml = xml.slice(0, range.from) + xml.slice(range.to);
    }
    // Deduplicate and detach attribute strings that could retain the entire input.
    const found = new Set(), dxfs = new WeakMap();
    const add = (scope, kind, id) => found.add(JSON.stringify([scope, kind, id]));
    XML.visitElements(xml, el => {
      const parent = el.parentNode;
      if (parent.localName === 'dxfs' && parent.namespaceURI === NS.s) {
        const index = dxfs.get(parent) || 0;
        add('styles', 'dxf', index);
        dxfs.set(parent, index + 1);
      }
      if (el.attrs) for (const a of attrs(el)) {
        const ref = identity(el, a, name);
        if (ref) add(ref.scope, ref.kind, ref.id);
      }
    });
    return Array.from(found, key => JSON.parse(key));
  }
  class Writer {
    constructor(pkg, options = {}) {
      this.pkg = pkg; this.doc = options.doc || {}; this.parts = new Map(); this.types = new Map();
      this.contentType = options.contentType;
      // Save-time losses are recomputed. Cancelling a macro-free Save As must
      // not warn again when the next save keeps the original macro variant.
      this.doc.losses = (this.doc.losses || []).filter(e => e.phase !== 'save');
      if (pkg?.main && pkg.xml(pkg.main)?.namespaceURI?.startsWith(strictBase)) this.standardFormatNotice();
      this.names = new Set((pkg?.names || []).map(n => n.toLowerCase())); this.mapping = new Map();
      this.classes = new Map(); this.omitted = new Set(); this.carried = new Set(); this.relationships = new Map(); this.emitted = new Set();
      this.explained = new Set(); this.danglingParts = new Map();
      this.ids = new Identities();
      if (pkg) {
        for (const name of pkg.names) {
          this.mapping.set(this.key(pkg, name), name);
          const range = privateData.get(pkg)?.bulk?.get(name);
          if (range) {
            // Commit reservations only after a complete parse. An unreadable original
            // contributes no partial IDs. Reuse the small index on subsequent saves.
            if (!range.ids) {
              const text = pkg.text(name);
              try { range.ids = identityHint.test(text) ? bulkIdentities(text, name, range) : []; }
              catch (_) { range.ids = []; }
            }
            for (const [scope, kind, id] of range.ids) this.ids.reserve(scope, kind, id);
            continue;
          }
          const text = /\.(xml|vml)$/i.test(name) ? pkg.text(name) : null;
          if (!text || !identityHint.test(text)) continue;
          let tree; try { tree = K.parse(text); } catch (e) { continue; } // carried opaque if the original XML is malformed
          walk(tree, el => {
            if (el.localName === 'dxfs' && el.namespaceURI === NS.s) elements(el).forEach((e, i) => this.ids.reserve('styles', 'dxf', i));
            for (const a of attrs(el)) { const ref = identity(el, a, name); if (ref) this.ids.reserve(ref.scope, ref.kind, ref.id); }
          });
        }
        for (const [name, mode] of Object.entries(options.classes || {})) this.claim(name, mode);
      }
    }
    loss(entry) { return K.loss(this.doc, { ...entry, phase: 'save' }); }
    // A specific object notice accounts for its unreachable opaque dependencies.
    // This changes reporting only; shared parts can still be carried by another
    // owner, and traversal stops at every merged/regenerated content boundary.
    coverLoss(id, parts) {
      if (!this.pkg || !this.doc.losses?.some(e => e.id === id && e.phase === 'save')) return false;
      const pending = parts.slice();
      while (pending.length) {
        const part = pending.pop(), key = this.key(this.pkg, part);
        if (!this.pkg.has(part) || this.explained.has(key) || this.mode(this.pkg, part) !== 'opaque') continue;
        this.explained.add(key);
        for (const rel of this.pkg.rels(part)) if (!rel.external) pending.push(rel.part);
      }
      return true;
    }
    standardFormatNotice() { this.loss({ id: 'ooxml:strict-to-transitional', what: 'This file will be saved in the standard Office Open XML format (Transitional).', where: 'Strict Open XML', action: 'conversion' }); }
    key(pkg, part) { return JSON.stringify([pkg.id, part]); }
    name(dir, base, ext) {
      dir = dir ? dir.replace(/\/$/, '') + '/' : ''; ext = ext ? '.' + ext.replace(/^\./, '') : '';
      let n = 1, name;
      do { name = dir + base + n++ + ext; } while (this.names.has(name.toLowerCase()));
      this.names.add(name.toLowerCase()); return name;
    }
    target(pkg, part) {
      const key = this.key(pkg, part);
      if (this.omitted.has(key)) return null;
      if (!this.mapping.has(key)) {
        let name = part;
        if (this.names.has(name.toLowerCase())) {
          const slash = part.lastIndexOf('/'), dot = part.lastIndexOf('.');
          const hasExt = dot > slash;
          const base = part.slice(slash + 1, hasExt ? dot : undefined).replace(/\d+$/, '') || 'part';
          name = this.name(part.slice(0, slash < 0 ? 0 : slash), base, hasExt ? part.slice(dot + 1) : '');
        } else this.names.add(name.toLowerCase());
        this.mapping.set(key, name);
      }
      return this.mapping.get(key);
    }
    claim(part, mode = 'regenerated', target = part, pkg = this.pkg) {
      if (!['opaque', 'merged', 'regenerated'].includes(mode)) throw new Error('Unknown part ownership: ' + mode);
      const key = this.key(pkg, part);
      if (Array.from(this.mapping).some(([other, name]) => other !== key && name.toLowerCase() === target.toLowerCase())) throw new Error('Part name collision: ' + target);
      this.classes.set(key, mode); this.mapping.set(key, target); this.names.add(target.toLowerCase());
      return target;
    }
    mode(pkg, part) { return this.classes.get(this.key(pkg, part)) || 'opaque'; }
    omit(part, why, { pkg = this.pkg, notify = false, place } = {}) {
      const key = this.key(pkg, part); this.omitted.add(key);
      const target = this.mapping.get(key); if (target) { this.parts.delete(target); this.relationships.delete(target); }
      this.loss({ id: 'part:' + key, what: why, where: part, action: 'drop', notify, place });
    }
    put(name, data, type) {
      if (data == null) throw new Error('No bytes for ' + name);
      if (/\.(xml|rels|vml)$/i.test(name) || /(?:\+|\/)xml$/.test(type || '')) {
        const original = typeof data === 'string' ? data : XML.decode(data), converted = K.transitionalXML(original);
        if (converted !== original) { data = converted; this.standardFormatNotice(); }
      }
      this.names.add(name.toLowerCase()); this.parts.set(name, typeof data === 'string' ? data : new Uint8Array(data).slice());
      if (type) this.types.set(name, type);
      return name;
    }
    rels(owner) {
      if (!this.relationships.has(owner)) {
        let original = [];
        if (this.pkg) {
          const origin = ['', ...this.pkg.names].find(n => (n ? this.mapping.get(this.key(this.pkg, n)) : '') === owner);
          if (origin !== undefined) original = this.pkg.rels(origin);
        }
        this.relationships.set(owner, new Rels(original));
      }
      return this.relationships.get(owner);
    }
    keepRel(owner, dep) {
      const pkg = packages.get(dep.source) || this.pkg;
      if (!pkg || !dep.type) throw sourceMissing('Unresolved relationship ' + (dep.id || '') + ' in ' + (dep.owner || owner));
      if (signatureRel(dep.type)) {
        this.loss({ id: 'signature:' + pkg.id, what: 'The digital signature will be removed. Saving changes to a signed file always invalidates its signature.', where: dep.owner || '/', action: 'drop', notify: true });
        if (!dep.external && pkg === this.pkg) this.coverLoss('signature:' + pkg.id, [dep.part || K.resolve(dep.owner || '', dep.target).part]);
        return null;
      }
      let target = dep.target;
      if (!dep.external && officeNull(pkg, dep)) target = dep.target;
      else if (!dep.external) {
        const part = dep.part || K.resolve(dep.owner || '', dep.target).part;
        const dest = this.carry(pkg, part);
        if (!dest) return null;
        target = pkg === this.pkg && dest === part && owner === dep.owner && literal(dep.owner || '', dep.target, part) ? dep.target : K.relative(owner, dest) + (dep.fragment || '');
      }
      const preferred = pkg === this.pkg && owner === (dep.owner ? this.target(pkg, dep.owner) : '') ? dep.id : undefined;
      return this.rels(owner).add(dep.type, target, dep.external, preferred);
    }
    carryRels(pkg, from, owner = this.target(pkg, from), predicate = () => true) {
      for (const r of pkg.rels(from)) if (predicate(r)) this.keepRel(owner, { source: pkg.id, owner: from, ...r });
    }
    carry(pkg, part) {
      // Check the whole opaque graph before mutating the output. A malformed
      // source may need a model conversion; a failed carry must not leave half
      // a graph behind and poison that otherwise valid fallback.
      if (this.omitted.has(this.key(pkg, part))) return null;
      const seen = new Set(), pending = [part];
      while (pending.length) {
        const name = pending.pop(), key = this.key(pkg, name);
        if (seen.has(key)) continue;
        seen.add(key);
        if (this.omitted.has(key)) throw new Error('Cannot preserve ' + part + ': deleted dependency ' + name);
        if (!pkg.has(name)) throw sourceMissing('Missing dependency: ' + name);
        if (this.mode(pkg, name) !== 'opaque') continue;
        const dangling = this.dangling(pkg, name);
        if (dangling.missing) throw sourceMissing('Missing dependency: ' + dangling.missing);
        for (const r of pkg.rels(name)) if (!r.external && !signatureRel(r.type) && !dangling.skip.has(r.id)) pending.push(r.part);
      }
      return this._carry(pkg, part);
    }
    // An opaque part's relationships to parts the original lacks. Office writes Target="NULL" for an
    // image that isn't there; that one goes back as it was. One the markup doesn't name (a glossary's
    // web settings) is dropped, and so is one only an optional element names (a chart's link to its
    // embedded workbook), with that element. Any other leaves the part impossible to carry.
    dangling(pkg, part) {
      const key = this.key(pkg, part);
      if (this.danglingParts.has(key)) return this.danglingParts.get(key);
      const result = { skip: new Set(), keep: new Set(), drop: [], missing: null, text: null };
      this.danglingParts.set(key, result);
      const absent = pkg.rels(part).filter(r => !r.external && !signatureRel(r.type) && !pkg.has(r.part));
      if (!absent.length) return result;
      let tree = null; try { tree = /\.(xml|vml)$/i.test(part) ? pkg.xml(part) : null; } catch (_) { tree = null; }
      const users = new Map();
      if (tree) walk(tree, el => { for (const a of attrs(el)) if (relAttr(el, a)) { if (!users.has(a.value)) users.set(a.value, []); users.get(a.value).push(el); } });
      const edits = [];
      for (const r of absent) {
        const named = users.get(r.id) || [];
        if (officeNull(pkg, r)) { result.skip.add(r.id); result.keep.add(r.id); }
        else if (named.every(el => OPTIONAL_REFERENCE.has(el.localName))) {
          result.skip.add(r.id); result.drop.push({ rel: r, element: named[0]?.localName });
          for (const el of named) { const p = XML.source.get(el); edits.push({ start: p.start, end: p.end, value: '' }); }
        } else if (!result.missing) result.missing = r.part;
      }
      if (edits.length) result.text = K.patch(XML.source.get(tree).text, edits);
      return result;
    }
    _carry(pkg, part) {
      const key = this.key(pkg, part), dest = this.target(pkg, part);
      if (!dest || this.carried.has(key)) return dest;
      if (!pkg.has(part)) throw sourceMissing('Missing dependency: ' + part);
      this.carried.add(key); // mark before following edges: layouts can point back at masters
      if (this.mode(pkg, part) !== 'opaque') return dest;
      const dangling = this.dangling(pkg, part);
      this.put(dest, dangling.text ?? pkg.bytes(part), pkg.type(part) || this.contentType?.(pkg, part));
      for (const { rel, element } of dangling.drop) this.loss({ id: 'dangling:' + key + ':' + rel.id, where: part, action: 'drop', notify: false,
        what: element === 'externalData' ? 'The chart\'s link to its embedded workbook, which the original file doesn\'t contain, was removed; the chart keeps its values.' : 'A relationship to a part missing from the original file was removed.' });
      const relationships = pkg.rels(part).filter(r => !dangling.skip.has(r.id) || dangling.keep.has(r.id)), rewritten = [];
      for (const r of relationships) {
        if (signatureRel(r.type)) {
          this.keepRel(dest, { source: pkg.id, owner: part, ...r }); continue;
        }
        if (dangling.keep.has(r.id)) { rewritten.push(r); continue; }
        const target = r.external ? r.target : this._carry(pkg, r.part);
        if (target == null) {
          this.loss({ id: 'dependency:' + key + ':' + r.id, what: 'A preserved part refers to a deleted part.', where: part, action: 'drop' });
          throw new Error('Cannot preserve ' + part + ': deleted dependency ' + r.part);
        }
        rewritten.push({ ...r, target: r.external ? r.target : escapedURI(dest === part && target === r.part && literal(part, r.target, r.part) ? r.target : K.relative(dest, target) + (r.fragment || '')) });
      }
      if (relationships.length || pkg.has(K.relsPath(part))) {
        const unchanged = !privateData.get(pkg)?.repaired.has(part) && !dangling.drop.length && relationships.length === rewritten.length && relationships.every((r, i) => r.target === rewritten[i].target);
        if (unchanged) this.put(K.relsPath(dest), pkg.bytes(K.relsPath(part)), 'application/vnd.openxmlformats-package.relationships+xml');
        else {
          const rels = new Rels(); for (const r of rewritten) rels.add(r.type, r.target, r.external, r.id);
          this.put(K.relsPath(dest), rels.xml(), 'application/vnd.openxmlformats-package.relationships+xml');
        }
      }
      return dest;
    }
    // Keeps a SmartArt frame's drawing-cache relationships (K.diagramRelated) in `owner`. Where an id had to change
    // (another owner), the frame gets a private data part whose dataModelExt names the new id, so each instance
    // stays independent. With `copy`, every diagram part is private, as Office writes a copy (data, layout,
    // styles, colours and drawing of its own). Returns the fragment to emit; `cache` shares a private part within one save.
    diagram(fragment, related, owner, cache = new Map(), { copy = false } = {}) {
      if (copy && (related?.length || fragment.deps.some(d => DIAGRAM_PART.test(d.type || '')))) return this.diagramCopy(fragment, related || [], owner);
      const diagrams = new Map();
      for (const rel of related || []) {
        const id = this.keepRel(owner, rel);
        if (id === rel.id) continue;
        const key = rel.source + ':' + rel.dataPart;
        if (!diagrams.has(key)) diagrams.set(key, { source: rel.source, part: rel.dataPart, ids: new Map() });
        diagrams.get(key).ids.set(rel.id, id);
      }
      for (const { source, part, ids } of diagrams.values()) {
        const pkg = packages.get(source), tree = pkg?.xml(part);
        if (!tree) throw new Error('The copied diagram has no data part.');
        const key = JSON.stringify([owner, source, part, [...ids]]);
        let dest = cache.get(key);
        if (!dest) {
          let xml = K.raw(tree);
          const patches = Array.from(K.parse(xml).getElementsByTagName('*')).filter(e => e.localName === 'dataModelExt' && ids.has(e.getAttribute('relId')))
            .map(e => ({ ...XML.source.get(e), value: K.attributes(K.raw(e), { relId: ids.get(e.getAttribute('relId')) }) }));
          xml = K.patch(xml, patches);
          const slash = part.lastIndexOf('/');
          dest = this.name(part.slice(0, slash), 'data', 'xml');
          this.copyPart(pkg, part, dest);
          this.put(dest, xml, pkg.type(part)); cache.set(key, dest);
        }
        fragment = K.slice(fragment, K.replaceRelationships(fragment, dep => {
          if (dep.source === source && dep.part === part) return this.rels(owner).add(dep.type, K.relative(owner, dest), false);
        }));
      }
      return fragment;
    }
    diagramCopy(fragment, related, owner) {
      const own = (dep, transform) => {
        const pkg = packages.get(dep.source); if (!pkg?.has(dep.part)) throw sourceMissing('Missing dependency: ' + dep.part);
        const slash = dep.part.lastIndexOf('/'), dot = dep.part.lastIndexOf('.');
        const dest = this.name(dep.part.slice(0, slash), dep.part.slice(slash + 1, dot).replace(/\d+$/, ''), dep.part.slice(dot + 1));
        this.copyPart(pkg, dep.part, dest);
        if (transform) this.put(dest, transform(pkg.text(dep.part)), pkg.type(dep.part));
        return this.rels(owner).add(dep.type, K.relative(owner, dest), false);
      };
      // the drawing cache first: the copied data names it
      const ids = new Map(related.filter(r => !r.external).map(r => [r.id, own(r)]));
      const renamed = text => {
        const patches = Array.from(K.parse(text).getElementsByTagName('*')).filter(e => e.localName === 'dataModelExt' && ids.has(e.getAttribute('relId')))
          .map(e => ({ ...XML.source.get(e), value: K.attributes(K.raw(e), { relId: ids.get(e.getAttribute('relId')) }) }));
        return K.patch(text, patches);
      };
      return K.slice(fragment, K.replaceRelationships(fragment, dep => {
        if (DIAGRAM_PART.test(dep.type || '')) return own(dep, /\/diagramData$/.test(dep.type) ? renamed : null);
      }));
    }
    copyPart(pkg, part, dest, references = {}) {
      if (!pkg.has(part)) throw sourceMissing('Missing dependency: ' + part);
      const rels = new Rels();
      for (const r of pkg.rels(part)) {
        if (signatureRel(r.type)) { this.keepRel(dest, { source: pkg.id, owner: part, ...r }); continue; }
        const target = r.external ? r.target : (Object.hasOwn(references, r.part) && references[r.part]) || this.carry(pkg, r.part);
        if (!target) throw new Error('Cannot copy ' + part + ': deleted dependency ' + r.part);
        rels.add(r.type, r.external ? target : K.relative(dest, target) + (r.fragment || ''), r.external, r.id);
      }
      this.put(dest, pkg.bytes(part), pkg.type(part));
      if (rels.list.length) this.put(K.relsPath(dest), rels.xml(), 'application/vnd.openxmlformats-package.relationships+xml');
      return dest;
    }
    emit(fragment, owner, options = {}) {
      const record = fragment.record && JSON.stringify([owner, fragment.record]);
      if (record && this.emitted.has(record)) return '';
      const copy = options.copy || fragment.copy;
      const definitions = fragment.copyDefinitions || fragment.ids.filter(i => i.definition);
      if (copy) this.ids.copy(copy, definitions);
      const localCopy = i => i.copy ? (copy ? copy + ':' : '') + i.copy : copy;
      for (const key of new Set(fragment.ids.map(i => i.copy).filter(Boolean))) this.ids.copy((copy ? copy + ':' : '') + key, definitions.filter(i => i.copy === key));
      if (fragment.source !== this.pkg?.id || owner !== fragment.part) {
        const available = new Set(definitions.concat(options.references || []).map(i => this.ids.key(i.source, i.scope, i.kind, i.id)));
        const unresolved = fragment.ids.find(i => !i.definition && ['shape', 'timing'].includes(i.kind) && i.scope === fragment.part && !available.has(this.ids.key(i.source, i.scope, i.kind, i.id)));
        if (unresolved) {
          this.loss({ id: 'copy-reference:' + fragment.source + ':' + fragment.part + ':' + unresolved.kind + ':' + unresolved.id, what: 'The copied object refers to an object outside the copied selection.', where: owner, action: 'conversion' });
          const error = new Error('Unresolved copied ' + unresolved.kind + ' target: ' + unresolved.id);
          error.code = 'OOXML_COPY_REFERENCE'; throw error;
        }
      }
      const dependencies = fragment.deps.map(d => {
        const id = this.keepRel(owner, d); if (!id) throw new Error('Fragment dependency was removed'); return id;
      });
      const ids = fragment.ids.map(i => {
        const value = this.ids.resolve(i.source, i.scope, i.kind, i.id, { primary: this.pkg?.id, copy: localCopy(i), scope: i.scope === fragment.part ? owner : i.scope });
        if (i.hex) return value === i.id ? i.literal : (+value).toString(16).toUpperCase().padStart(i.hex, '0');
        return i.literal && value === i.id ? i.literal : (i.prefix || '') + value;
      });
      let xml = fragment.xml.replace(/\u0001(rel|id):(\d+)\u0001/g, (_, kind, n, at) => {
        const value = (kind === 'rel' ? dependencies : ids)[+n];
        if (value == null) throw new Error('Invalid fragment token');
        return esc(value, fragment.xml[at - 1]);
      });
      if (options.box) xml = K.setBox(xml, options.box);
      if (record) this.emitted.add(record);
      return xml;
    }
    finish() {
      for (const [owner, rels] of this.relationships) if (rels.list.length) this.put(K.relsPath(owner), rels.xml(), 'application/vnd.openxmlformats-package.relationships+xml');
      for (const [name, data] of this.parts) if (name.endsWith('.rels')) {
        const owner = K.owner(name), tree = K.parse(typeof data === 'string' ? data : XML.decode(data));
        for (const rel of elements(tree)) if (rel.getAttribute('TargetMode') !== 'External' && rel.getAttribute('Target') !== 'NULL') {
          const target = K.resolve(owner, rel.getAttribute('Target')).part;
          if (!this.parts.has(target)) throw new Error('Unwritten relationship target: ' + target + ' from ' + owner);
        }
      }
      if (this.pkg) {
        // Audit catch-all for the test drivers: `unreferenced:` is a part the original used, a defect in the
        // writer unless a notice where it happened accounts for it; `orphan:` is one the original never used.
        const lost = this.pkg.names.filter(name => name !== '[Content_Types].xml' && !name.endsWith('.rels') && this.mode(this.pkg, name) === 'opaque' &&
          !this.parts.has(this.mapping.get(this.key(this.pkg, name))) && !this.omitted.has(this.key(this.pkg, name)) && !this.explained.has(this.key(this.pkg, name)));
        const used = lost.length ? usage(this.pkg, lost) : new Set();
        for (const name of lost) {
          if (used.has(name)) this.loss({ id: 'unreferenced:' + this.pkg.id + ':' + name, what: 'This preserved part has no remaining reference in the saved file.', where: name, action: 'drop', notify: false });
          else this.loss({ id: 'orphan:' + this.pkg.id + ':' + name, what: 'This part, which nothing in the original file used, was not saved.', where: name, action: 'drop', notify: false });
        }
      }
      /* As Office writes it: Defaults for .rels, .xml and every extension whose parts all share one type
         (pictures, fonts…), Overrides for the rest */
      const typed = [], byExt = new Map([['rels', 'application/vnd.openxmlformats-package.relationships+xml'], ['xml', 'application/xml']]), mixed = new Set();
      for (const [name] of this.parts) {
        if (name === '[Content_Types].xml') continue;
        const type = this.types.get(name) || this.pkg?.type(name);
        if (!type) throw new Error('Missing content type for ' + name);
        typed.push([name, type]);
        const ext = (/\.([^./]+)$/.exec(name) || [])[1]?.toLowerCase();
        if (ext && ext !== 'xml' && ext !== 'rels' && !mixed.has(ext)) { if (byExt.has(ext) && byExt.get(ext) !== type) { byExt.delete(ext); mixed.add(ext); } else byExt.set(ext, type); }
      }
      const defaults = Array.from(byExt, ([ext, type]) => '<Default Extension="' + esc(ext) + '" ContentType="' + esc(type) + '"/>');
      const overrides = typed.filter(([name, type]) => byExt.get((/\.([^./]+)$/.exec(name) || [])[1]?.toLowerCase()) !== type)
        .map(([name, type]) => '<Override PartName="/' + esc(K.relative('', name)) + '" ContentType="' + esc(type) + '"/>');
      this.put('[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="' + NS.ct + '">' + defaults.join('') + overrides.join('') + '</Types>');
      return { files: Array.from(this.parts, ([name, data]) => ({ name: name === '[Content_Types].xml' ? name : K.relative('', name), data })), dropped: (this.doc.losses || []).slice() };
    }
  }
  K.Writer = Writer;

  // Bind a generator's main part and fixed relationships to their original
  // names. A row gives the generated path, full relationship type, ownership
  // mode and (for package properties) whether the relationship is at the root.
  K.begin = function (doc, format, table) {
    const pkg = doc.pkg;
    const consumed = new Set([NS.rel + '/officeDocument', ...(table.consumed || [])]);
    const output = K.output(pkg, {
      doc, format, contentType: table.contentType, convert: table.convert, audit: table.audit,
      consumes: (base, rel, type) => consumed.has(type) || table.consumes?.(base, rel, type, output),
      merge: (base, source, data, writer) => table.merge(doc, base, source, data, writer),
    });
    output.bind(table.main, pkg?.main, table.mainMode);
    for (const [base, type, mode, root] of table.parts) {
      // Ownership of the relationship is independent of whether this save
      // happens to regenerate the target or carry its original bytes.
      if (mode !== 'opaque' || !table.carryOpaque) consumed.add(type);
      const rel = pkg?.rels(root ? '' : pkg.main).find(r => !r.external && K.relationshipType(r.type) === type);
      output.bind(base, rel?.part, table.mode?.(base) || mode);
    }
    return output;
  };

  // Only an original part the model used and subsequently removed can explain
  // missing dependencies. A shared or renamed part may still have been written.
  K.deleted = function (writer, before, after, what) {
    const pkg = writer.pkg;
    if (!pkg || !before) return;
    const remaining = new Set(after);
    for (const part of before) {
      if (remaining.has(part) || writer.parts.has(writer.mapping.get(writer.key(pkg, part)))) continue;
      const id = 'deleted:' + part;
      writer.loss({ id, what, where: part, action: 'drop', notify: false });
      writer.coverLoss(id, [part]);
    }
  };

  // Bridge canonical generator paths to original OPC names. Apps provide their
  // ownership table and settings merge; content remains model-generated.
  K.output = function (pkg, options = {}) {
    const writer = new Writer(pkg, options), names = new Map(), originals = new Map(), modes = new Map(), views = new Map();
    const bind = (base, original, mode = 'regenerated') => {
      if (original && pkg?.has(original)) {
        let target = writer.target(pkg, original);
        if (target === original && pkg.names.some(n => n !== original && n.toLowerCase() === original.toLowerCase())) {
          const slash = original.lastIndexOf('/'), dot = original.lastIndexOf('.');
          target = writer.name(original.slice(0, Math.max(0, slash)), original.slice(slash + 1, dot).replace(/\d+$/, ''), original.slice(dot + 1));
        }
        names.set(base, target); originals.set(base, original); modes.set(base, mode); writer.claim(original, mode, target);
      }
    };
    const part = base => {
      if (!base) return '';
      if (base.endsWith('.rels')) return K.relsPath(part(K.owner(base)));
      if (!names.has(base)) {
        const slash = base.lastIndexOf('/'), dot = base.lastIndexOf('.');
        const name = writer.names.has(base.toLowerCase()) ? writer.name(base.slice(0, Math.max(0, slash)), base.slice(slash + 1, dot < slash ? undefined : dot).replace(/\d+$/, ''), dot > slash ? base.slice(dot + 1) : '') : base;
        names.set(base, name); writer.names.add(name.toLowerCase());
      }
      return names.get(base);
    };
    const rels = base => {
      const owner = part(base);
      if (!views.has(base)) {
        const r = writer.rels(owner);
        const add = (type, target, external, preferred) => {
          const mapped = value => {
            if (external) return value;
            const resolved = K.resolve(base, value);
            return K.relative(owner, part(resolved.part)) + (resolved.fragment || '');
          };
          if (typeof target === 'function') return r.add(type, () => mapped(target()), external, preferred);
          let destination = mapped(target);
          const source = base ? originals.get(base) : '';
          const links = source !== undefined && pkg?.rels(source);
          if (links?.length && preferred == null) {
            const to = !external && K.resolve(owner, destination);
            const kind = K.relationshipType(type);
            let original, candidate, matches = 0;
            for (const rel of links) {
              if (K.relationshipType(rel.type) !== kind || !!rel.external !== !!external) continue;
              if (external ? rel.target !== destination : writer.target(pkg, rel.part) !== to.part) continue;
              if (external || (rel.fragment || '') === to.fragment) { original = rel; break; }
              candidate = rel; matches++;
            }
            // A generator may know the part but not its fragment. Keep the
            // suffix only on an unambiguous retained structural relationship.
            if (!original && matches === 1 && !to.fragment && kind !== NS.rel + '/hyperlink') {
              original = candidate;
              destination += original.fragment;
            }
            if (original) {
              preferred = original.id;
              if (owner === source && (external || to.part === original.part && literal(owner, original.target, original.part))) destination = original.target;
            }
          }
          return r.add(type, destination, external, preferred);
        };
        views.set(base, { base, owner, list: r.list, add, xml: () => r.xml() });
      }
      return views.get(base);
    };
    const put = (base, data, type) => {
      if (base === '[Content_Types].xml') return;
      if (base.endsWith('.rels')) {
        const ownerBase = K.owner(base), owner = part(ownerBase);
        if (modes.get(ownerBase) === 'opaque') return;
        if (writer.relationships.has(owner)) return;
        const rels = writer.rels(owner), tree = K.parse(typeof data === 'string' ? data : XML.decode(data));
        for (const r of elements(tree)) {
          const external = r.getAttribute('TargetMode') === 'External', target = r.getAttribute('Target');
          const to = !external && K.resolve(ownerBase, target);
          rels.add(r.getAttribute('Type'), external ? target : K.relative(owner, part(to.part)) + to.fragment, external, r.getAttribute('Id'));
        }
        return;
      }
      const original = originals.get(base), mode = modes.get(base), target = part(base);
      if (original && mode === 'opaque') {
        try { writer.carry(pkg, original); writer.relationships.delete(target); return; }
        catch (error) {
          const converted = options.convert?.(base, original, data, error);
          if (converted == null) throw error;
          data = converted; modes.set(base, 'regenerated'); writer.claim(original, 'regenerated', target);
          writer.loss({ id: 'converted-part:' + original, what: 'The part was converted because its original dependencies are incomplete: ' + error.message, where: original, action: 'conversion' });
        }
      }
      if (original && mode === 'merged') {
        data = options.merge(base, original, data, writer);
        // A part's declaration, internal entity definitions, and processing
        // instructions are outside its root fragment but still belong to it.
        data = K.partXML(pkg.text(original), data);
      }
      // Opaque parts return above and keep their exact bytes. This also covers
      // regenerated main parts in all three apps, after every fragment is in place.
      if (/\.xml$/i.test(base)) data = K.hoistNamespaces(typeof data === 'string' ? data : XML.decode(data));
      writer.put(target, data, type || pkg?.type(original));
    };
    const finish = () => {
      if (pkg) {
        for (const [base, source] of [['', ''], ...originals]) {
          const owner = base ? part(base) : '';
          if (base && !writer.parts.has(owner)) continue;
          if (modes.get(base) === 'opaque') continue;
          for (const rel of pkg.rels(source)) {
            const type = K.relationshipType(rel.type);
            if (options.format && !options.format.macro && /\/vbaProject$/.test(type)) { writer.omit(rel.part, 'Macros will be removed, because the selected file type can\'t store them. To keep them, save as a macro-enabled file type.', { notify: true }); continue; }
            if (options.consumes?.(base, rel, type)) continue;
            try { writer.keepRel(owner, { source: pkg.id, owner: source, ...rel }); }
            catch (error) { writer.loss({ id: 'relationship:' + source + ':' + rel.id, what: 'The original relationship could not be retained: ' + error.message, where: source || '/', action: 'drop' }); }
          }
        }
      }
      options.audit?.(writer);
      return writer.finish();
    };
    const use = name => { names.set(name, name); writer.names.add(name.toLowerCase()); return name; };
    return { writer, bind, use, part, rels, put, finish, originals };
  };

  K.emit = (fragment, writer, owner, options) => writer.emit(fragment, owner, options);

  // Clipboard transport is explicit: bytes never enter model/history JSON.
  const base64 = bytes => { let s = ''; for (let i = 0; i < bytes.length; i += 32768) s += String.fromCharCode(...bytes.subarray(i, i + 32768)); return btoa(s); };
  K.export = function (references) {
    const sources = new Map();
    for (const ref of references) {
      const pkg = packages.get(ref.source); if (!pkg) throw new Error('Source package is no longer available');
      if (!sources.has(pkg.id)) sources.set(pkg.id, new Set());
      const selected = sources.get(pkg.id);
      for (const name of K.subtree(pkg, ref.part).parts) { selected.add(name); if (pkg.has(K.relsPath(name))) selected.add(K.relsPath(name)); }
    }
    return Array.from(sources, ([source, names]) => {
      const pkg = packages.get(source);
      return { source, parts: Array.from(names, name => ({ name, type: pkg.type(name), data: base64(pkg.bytes(name)) })) };
    });
  };
  K.import = function (bundle) {
    const mapping = Object.create(null);
    for (const source of bundle) {
      const bytes = new Map(source.parts.map(p => [p.name, Uint8Array.from(atob(p.data), c => c.charCodeAt(0))]));
      const ct = '<Types xmlns="' + NS.ct + '">' + source.parts.map(p => '<Override PartName="/' + esc(K.relative('', p.name)) + '" ContentType="' + esc(p.type) + '"/>').join('') + '</Types>';
      bytes.set('[Content_Types].xml', new TextEncoder().encode(ct));
      mapping[source.source] = makePackage(bytes);
    }
    return mapping;
  };
  K.remapSources = function (object, mapping) {
    const copy = JSON.parse(JSON.stringify(object));
    const visit = v => {
      if (!v || typeof v !== 'object') return;
      if (v.source && Object.hasOwn(mapping, v.source) && mapping[v.source]) v.source = mapping[v.source].id;
      for (const child of Object.values(v)) visit(child);
    };
    visit(copy); return copy;
  };
})(typeof window !== 'undefined' ? window : globalThis);
