// Runs every check and stops at the first failure.
// The pull request text is the PR_BODY environment variable, or the file PR_BODY_FILE.

import { spawnSync } from 'node:child_process';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const node = process.execPath;
const playwright = path.join(root, 'node_modules', '.bin', 'playwright');

export const steps = [
  ['unit', node, ['--test', 'tests/unit.test.mjs', 'tests/check-scripts.test.mjs', 'tests/paint.test.mjs']],
  ['english', node, ['scripts/check-english.mjs']],
  ['output', node, ['scripts/check-output.mjs']],
  ['browser', playwright, ['test']],
  ['rules', node, ['scripts/check-rules.mjs']],
  ['pr', node, ['scripts/check-pr.mjs']],
];

function main() {
  const results = [];
  for (const [name, command, args] of steps) {
    console.log('\n== ' + name + ' ==');
    const run = spawnSync(command, args, { cwd: root, stdio: 'inherit', env: process.env });
    const ok = run.status === 0;
    const line = name + ': ' + (ok ? 'ok' : 'fail');
    results.push(line);
    console.log(line);
    if (!ok) {
      console.error('\ncheck stopped at ' + name);
      for (const item of results) console.error('  ' + item);
      process.exit(run.status || 1);
    }
  }
  console.log('\ncheck');
  for (const item of results) console.log('  ' + item);
}

const isMain = process.argv[1] && path.resolve(process.argv[1]) === fileURLToPath(import.meta.url);
if (isMain) main();
