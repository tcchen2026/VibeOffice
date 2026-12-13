// Static checks for the suite's classic scripts. Follow the literal script tags and the
// three dynamic loaders. Namespace checks target the L.x notation and IIFE style used here.
import fs from 'node:fs';
import path from 'node:path';

export function members(source) {
  const defines = new Set(), uses = new Set(), immediate = new Set();
  const code = source.replace(/\/\*[\s\S]*?\*\//g, ' ').replace(/\(root\.L \|\| \(root\.L = \{\}\)\)/g, 'L');
  for (const line of code.split('\n')) {
    if (/^\s*\/\//.test(line)) continue;
    for (const m of line.matchAll(/(?<![.\w$])(?:(?:root|window|globalThis|self)\.)?L\??\.([\w$]+)(\s*(?:\|\|=|\?\?=|=(?!=|>)))?/g)) {
      const [, name, assignment] = m;
      if (assignment) defines.add(name);
      else {
        uses.add(name);
        // The file wrapper runs at load. A lookup in a function body is deferred.
        const before = line.slice(0, m.index);
        if (/^ {0,2}\S/.test(line) && !/=>|\bfunction\b|\w+\([^)]*\)\s*\{|\/\//.test(before)) immediate.add(name);
      }
    }
  }
  return { defines, uses, immediate };
}

export function scripts(root) {
  const read = f => fs.readFileSync(path.join(root, f), 'utf8');
  const list = ext => fs.globSync('**/*.' + ext, { cwd: root, exclude: ['common/i18n/**'] }).sort();
  const files = list('js'), used = new Set(), problems = [], pages = {}, names = {};
  const scripts = new Map(files.map(f => [f, members(read(f))]));
  function reference(file, owner) {
    if (!scripts.has(file)) problems.push(owner + ' loads missing ' + file);
    used.add(file);
  }
  for (const html of list('html')) {
    const order = [];
    for (const m of read(html).matchAll(/<script\b[^>]*\bsrc=["']([^"']+)["']/gi)) {
      const src = m[1].split(/[?#]/)[0];
      const file = src.startsWith('/') ? src.slice(1) : path.join(path.dirname(html), src);
      reference(file, html);
      if (order.includes(file)) problems.push(html + ' loads ' + file + ' twice');
      order.push(file);
    }
    pages[html] = order;
  }
  const legacy = 'common/legacy/import.js', core = 'common/core.js', suite = 'common/suite.js';
  for (const m of (read(legacy).match(/const FILES\s*=\s*\[([\s\S]*?)\]/)?.[1] || '').matchAll(/['"]([\w-]+)['"]/g))
    reference('common/legacy/' + m[1] + '.js', legacy);
  for (const m of read(core).matchAll(/pdfScript\(['"]([\w-]+)['"]/g)) reference('common/' + m[1] + '.js', core);
  for (const m of read(suite).matchAll(/serviceWorker\.register\(BASE \+ ['"]([^'"]+)/g)) reference(m[1], suite);
  for (const f of files) if (!used.has(f)) problems.push('Unreferenced script ' + f);
  const all = new Set([...scripts.values()].flatMap(s => [...s.defines]));
  for (const [file, s] of scripts) for (const name of s.uses)
    if (!all.has(name)) problems.push(file + ' uses unassigned L.' + name);
  for (const [html, order] of Object.entries(pages)) {
    const defined = new Map();
    for (const file of order) for (const name of scripts.get(file)?.defines || [])
      if (!defined.has(name)) defined.set(name, file);
    const seen = new Set();
    for (const file of order) {
      seen.add(file);
      for (const name of scripts.get(file)?.immediate || []) {
        if (defined.has(name) && !seen.has(defined.get(name)))
          problems.push(html + ': ' + file + ' uses L.' + name + ' before ' + defined.get(name));
      }
    }
    if (html.includes('/index.html')) names[path.dirname(html)] = [...defined.keys()].sort();
  }
  return { files, problems, names };
}
