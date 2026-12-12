// Parse classic scripts with the parser shipped with the test runtime. No parser or
// parsing overhead ships in public/. Run through source.test.mjs under Node 24.
const { parse } = require('internal/deps/acorn/acorn/dist/acorn');
const fs = require('node:fs');
const site = require('../../tools/test-public.cjs');

function walk(n, visit, parent, scope) {
  if (!n?.type) return;
  if (n.type === 'BlockStatement' || n.type === 'Program') scope = { parent: scope, bindings: new Map() };
  visit(n, parent, scope);
  for (const value of Object.values(n)) {
    if (Array.isArray(value)) for (const child of value) walk(child, visit, n, scope);
    else if (value?.type) walk(value, visit, n, scope);
  }
}

function tables(ast, text, file) {
  const members = new Map(), reads = [], unsafe = new Map();
  const safe = n => n.properties.some(p => !p.computed && p.key?.name === '__proto__' && p.value?.value === null);
  const literal = n => n?.type === 'CallExpression' && text(n.callee) === 'Object.freeze' ? n.arguments[0] : n;
  walk(ast, (n, p, scope) => {
    if (n.type === 'VariableDeclarator') scope.bindings.set(n.id.name, literal(n.init));
    if (n.type === 'AssignmentExpression' && n.left.type === 'MemberExpression' && !n.left.computed)
      members.set(text(n.left), literal(n.right));
    if (n.type === 'MemberExpression' && n.computed && n.property.type !== 'Literal' && !(p.type === 'AssignmentExpression' && p.left === n))
      reads.push({ n, scope });
  });
  // Internal records indexed by the application's own field and control names.
  const records = {
    'common/core.js': ['SHOWN', 'SAYS'],
    'lectern/js/app.js': ['A.toolbarsEl', 'edge'],
    'lectern/js/dialogs.js': ['props'],
    'lectern/js/preserve.js': ['add'],
    'lectern/js/properties.js': ['out.bd'],
    'ledger/js/dialogs.js': ['edges', 'd', 'st', 'allow'],
    'ledger/js/dialogs2.js': ['inc', 'st'],
    'ledger/js/dialogs3.js': ['areas', 'secs'],
    'ledger/js/drawing.js': ['st'],
    'ledger/js/preserve.js': ['values'],
    'ledger/js/print.js': ['out'],
    'ledger/js/slicers.js': ['taken'],
    'ledger/js/render.js': ['LOOKED', 'DEF'],
    'ledger/js/xchart.js': ['st'],
    'quire/js/app.js': ['A.toolbarsEl'],
    'quire/js/dialogs.js': ['st'],
    'quire/js/dialogs2.js': ['cm', 'mar0'],
    'quire/js/dialogs3.js': ['opts'],
    'quire/js/docx-read.js': ['s.refs', 'used'],
    'quire/js/find.js': ['state'],
    'quire/js/fields.js': ['used'],
    'quire/js/htmlio.js': ['bds'],
    'quire/js/ops.js': ['bodies'],
    'quire/js/preserve.js': ['open', 'during', 'out'],
  };
  for (let { n, scope } of reads) {
    let obj = n.object;
    if (obj.type === 'Identifier') {
      while (scope && !scope.bindings.has(obj.name)) scope = scope.parent;
      obj = scope?.bindings.get(obj.name);
    } else if (obj.type === 'MemberExpression') obj = members.get(text(obj));
    if (obj?.type !== 'ObjectExpression' || !obj.properties.length || safe(obj)) continue;
    const name = n.object.type === 'ObjectExpression' ? 'inline' : text(n.object);
    if (records[file]?.includes(name)) continue;
    unsafe.set(obj, { file, name, line: obj.loc.start.line, key: text(n.property) });
  }
  return [...unsafe.values()];
}

const problems = [];
for (const file of fs.globSync(['common/*.js', '*/js/*.js'], { cwd: site() }).sort()) {
  // Include the app controllers and dialogs. A style name, for example, is
  // still a file key when the user opens the Style dialog and edits it.
  if (/^common\/(?:dialogs|i18n|icons|locales|pdftext|search|suite|ui)\.js$/.test(file)) continue;
  const code = fs.readFileSync(site(file), 'utf8');
  const ast = parse(code, { ecmaVersion: 'latest', locations: true });
  const text = n => code.slice(n.start, n.end);
  problems.push(...tables(ast, text, file));
}
process.stdout.write(JSON.stringify(problems));
