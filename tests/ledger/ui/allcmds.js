// Retain the original one-app entry point. The CDP sweep now covers all three apps.
const { spawnSync } = require('node:child_process');
const file = require('node:path').resolve(__dirname, '../../commands.test.mjs');
const result = spawnSync(process.execPath, ['--test', '--test-name-pattern=^ledger ', file], { stdio: 'inherit' });
process.exitCode = result.status ?? 1;
