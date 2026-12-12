// One public/ for a test run, including child processes, CommonJS, ESM and scripts read into a VM.
// older.mjs preloads this with NODE_OPTIONS. Resolve *before* looking on disk: a moved script
// might exist only at the requested revision.
const path = require('node:path');
const { fileURLToPath, pathToFileURL } = require('node:url');
const current = path.resolve(__dirname, '../public');
const dir = path.resolve(process.env.VO_TEST_PUBLIC || current);
module.exports = (...parts) => path.join(dir, ...parts);
if (dir !== current) {
  const from = pathToFileURL(current + path.sep).href, to = pathToFileURL(dir + path.sep).href;
  require('node:module').registerHooks({
    resolve(specifier, context, next) {
      if (/^(?:\.{1,2}\/|\/|file:)/.test(specifier)) {
        const url = new URL(specifier, context.parentURL ?? 'file:///');
        if (url.href.startsWith(from)) {
          const target = to + url.href.slice(from.length);
          return next(context.conditions.includes('require') ? fileURLToPath(target) : target, context);
        }
      }
      return next(specifier, context);
    },
  });
}
