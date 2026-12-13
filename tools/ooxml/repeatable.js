// Test workers and disposable CDP tabs only. Install before the first application script.
// Keep Date callable and preserve Date.parse, UTC, prototypes and instanceof checks.
(function (root) {
  function install() {
    const time = Date.UTC(2026, 0, 1);
    root.Date = new Proxy(Date, {
      apply: D => new D(time).toString(),
      construct: (D, args, target) => Reflect.construct(D, args.length ? args : [time], target),
      get: (D, key) => key === 'now' ? () => time : D[key],
    });
    let seed = 1;
    Math.random = () => (seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0) / 4294967296;
    crypto.getRandomValues = a => {
      const bytes = new Uint8Array(a.buffer, a.byteOffset, a.byteLength);
      for (let i = 0; i < bytes.length; i++) bytes[i] = Math.floor(Math.random() * 256);
      return a;
    };
    crypto.randomUUID = () => {
      const b = crypto.getRandomValues(new Uint8Array(16));
      b[6] = b[6] & 15 | 64;
      b[8] = b[8] & 63 | 128;
      return Array.from(b, (n, i) => ([4, 6, 8, 10].includes(i) ? '-' : '') + n.toString(16).padStart(2, '0')).join('');
    };
    // A Node worker handles one attempt. A browser tab handles several, in any order.
    return key => {
      // OPC retains source packages until the tab closes. Reusing a UUID across
      // scenarios would make the next read lose its preservation baseline.
      seed = 2166136261;
      for (const c of key) seed = Math.imul(seed ^ c.codePointAt(0), 16777619) >>> 0;
      let id = 0, nid = 1, diagram = 0;
      const L = root.L;
      L.uid = p => (p || 'i') + time.toString(36).slice(-4) + (id++).toString(36) + Math.random().toString(36).slice(2, 6);
      if (L.D?.nid) L.D.nid = () => nid++;
      if (L.smartart?.newId) L.smartart.newId = () => 'i' + time.toString(36) + (diagram++).toString(36);
      L.media?.clear();
      L.chart?.src?.clear();
    };
  }

  // Sort object keys. Retain sparse indices, map entries (including sheet comments), binary data
  // and references back to ancestors (Sheet.wb, Undo.wb). Shared values compare by content.
  function canonical(value) {
    const ancestors = new Map();
    let characters = 0;
    function visit(v) {
      if (typeof v === 'number' && !Number.isFinite(v)) return ['number', String(v)];
      if (typeof v === 'string') characters += v.length;
      if (v === undefined) return ['undefined'];
      if (!v || typeof v !== 'object') return v;
      if (ancestors.has(v)) return ['back', ancestors.get(v)];
      if (v instanceof Date) return ['date', v.toJSON()];
      if (v instanceof ArrayBuffer || ArrayBuffer.isView(v)) {
        const a = v instanceof ArrayBuffer ? new Uint8Array(v) : new Uint8Array(v.buffer, v.byteOffset, v.byteLength);
        let s = '';
        for (let i = 0; i < a.length; i += 32768) s += String.fromCharCode(...a.subarray(i, i + 32768));
        return [v.constructor.name, btoa(s)];
      }
      ancestors.set(v, ancestors.size);
      let out;
      if (v instanceof Map) out = ['map', Array.from(v, ([k, x]) => [visit(k), visit(x)])];
      else if (v instanceof Set) out = ['set', Array.from(v, visit)];
      else if (Array.isArray(v)) out = ['array', v.length, Object.keys(v).map(k => [k, visit(v[k])])];
      else {
        const obj = Object.create(null);
        for (const k of Object.keys(v).sort()) if (typeof v[k] !== 'function') obj[k] = visit(v[k]);
        out = obj;
      }
      ancestors.delete(v);
      return out;
    }
    const tree = visit(value);
    // Some sheets reference the same megabyte of text thousands of times. The
    // expanded JSON exceeds V8's maximum string length. Keep each long string
    // once, in first-visit order, and retain every reference in the model.
    if (characters < 256 * 1024 * 1024) return JSON.stringify(tree);
    const strings = new Map();
    const body = JSON.stringify(tree, (_, v) => {
      if (typeof v !== 'string' || v.length < 4096) return v;
      if (!strings.has(v)) strings.set(v, strings.size);
      return ['string', strings.get(v)];
    });
    return '["shared",' + JSON.stringify([...strings.keys()]) + ',' + body + ']';
  }
  async function digest(model) {
    const bytes = new TextEncoder().encode(canonical(model));
    const sha = await crypto.subtle.digest('SHA-256', bytes);
    return Array.from(new Uint8Array(sha), x => x.toString(16).padStart(2, '0')).join('');
  }
  // fonts.ready alone only waits for faces already requested. A canvas can be
  // the first requester when Lectern fits a diagram to its text during read.
  async function fonts() {
    await Promise.all(Array.from(document.fonts, face => face.load()));
    await document.fonts.ready;
  }
  if (typeof module !== 'undefined') module.exports = { install, canonical, digest };
  else root.corpusTest = { install, digest, fonts };
})(globalThis);
