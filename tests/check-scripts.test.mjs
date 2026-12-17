import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { spawnSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';
import { isFrenchUi, compareHits } from '../scripts/check-english.mjs';
import { checkTable } from '../scripts/check-output.mjs';
import { checkRuleSet } from '../scripts/check-rules.mjs';
import { checkPrText } from '../scripts/check-pr.mjs';
import { steps } from '../scripts/check.mjs';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');

const goodPr = [
  'https://raw.githack.com/boutibachir-web/uniconverter/cursor/example-95d8/index.html',
  '',
  '## Tests',
  '- unit',
  '- browser',
  '',
  '![grid](grid.png)',
].join('\n');

test('the check command runs the six controls in order', () => {
  assert.deepEqual(steps.map(step => step[0]), ['unit', 'english', 'output', 'browser', 'rules', 'pr']);
});

test('unit check fails when an assertion is wrong', () => {
  const file = path.join(root, 'tests', '_broken.test.mjs');
  fs.writeFileSync(file, "import test from 'node:test';\nimport assert from 'node:assert/strict';\ntest('broken', () => { assert.equal(1, 2); });\n");
  const env = { ...process.env };
  for (const key of Object.keys(env)) {
    if (key.startsWith('NODE_TEST') || key === 'NODE_CHANNEL_FD') delete env[key];
  }
  try {
    const run = spawnSync(process.execPath, ['--test', file], { encoding: 'utf8', env });
    assert.notEqual(run.status, 0);
    assert.match(run.stdout + run.stderr, /1 !== 2/);
  } finally {
    fs.unlinkSync(file);
  }
});

test('english check fails on a French UI word and passes an English one', () => {
  assert.equal(isFrenchUi('Save'), false);
  assert.equal(isFrenchUi('Enregistrer'), true);
  const bad = compareHits(['Enregistrer'], []);
  assert.deepEqual(bad.added, ['Enregistrer']);
  const fine = compareHits(['Référence expédition'], ['Référence expédition']);
  assert.deepEqual(fine.added, []);
  assert.deepEqual(fine.removed, []);
});

test('output check fails when columns move or a tariff is cut', () => {
  const headers = ['Artikelnr', 'Warennr'];
  const order = checkTable('DE', ['Warennr', 'Artikelnr'], [['84713000', 'SKU9']], {
    headers,
    cells: [],
    tariffs: [],
  });
  assert.ok(order.some(error => error.includes('column order')));
  const cut = checkTable('DE', headers, [['SKU9', '8471']], {
    headers,
    cells: [],
    tariffs: [{ row: 0, col: 1, digits: '84713000' }],
  });
  assert.ok(cut.some(error => error.includes('truncated')));
  const padded = checkTable('CH', ['Tarifnummer'], [['00001234']], {
    headers: ['Tarifnummer'],
    tariffs: [{ row: 0, col: 0, digits: '1234' }],
  });
  assert.deepEqual(padded, []);
});

test('browser check fails when a page assertion is wrong', { timeout: 90000 }, () => {
  const file = path.join(root, 'tests', '_broken.spec.js');
  const playwright = path.join(root, 'node_modules', '.bin', 'playwright');
  fs.writeFileSync(file, [
    "import { test, expect } from '@playwright/test';",
    "test('broken on purpose', async ({ page }) => {",
    "  await page.goto('/');",
    "  await expect(page.locator('body')).toHaveText('this text is not on the page');",
    '});',
    '',
  ].join('\n'));
  try {
    const run = spawnSync(playwright, ['test', file, '--reporter=line'], {
      cwd: root,
      encoding: 'utf8',
      env: { ...process.env, CI: '1' },
    });
    assert.notEqual(run.status, 0);
    assert.match(run.stdout + run.stderr, /this text is not on the page/);
  } finally {
    fs.rmSync(file, { force: true });
  }
});

test('rules check fails on a second page, a new store, or a new dependency', () => {
  const base = {
    htmlFiles: ['index.html'],
    html: [
      "const PROFILES_KEY = 'ld_profiles_v1';",
      "const PROFILE_KEY = 'ld_output_profile_v1';",
      "const OF_STORAGE_KEY = 'ld_output_formats_v1';",
      "const SETTINGS_KEY = 'ld_settings_v1';",
      "const TOUR_KEY = 'linedrop_tour_done_v1';",
      'const OUTPUT_PROFILES = [];',
    ].join('\n'),
    pkg: { devDependencies: { jsdom: '1' } },
    allowedDeps: { dependencies: [], devDependencies: ['jsdom'] },
    allowedStorage: ['ld_output_formats_v1', 'ld_output_profile_v1', 'ld_profiles_v1', 'ld_settings_v1', 'linedrop_tour_done_v1'],
    bundlers: [],
  };
  assert.equal(checkRuleSet(base).ok, true);
  assert.equal(checkRuleSet({ ...base, htmlFiles: ['feedback-pr11.html', 'index.html'] }).ok, true);
  assert.equal(checkRuleSet({ ...base, htmlFiles: ['feedback-pr11.html'] }).ok, false);
  assert.equal(checkRuleSet({ ...base, htmlFiles: ['feedback-pr11.html', 'index.html', 'other.html'] }).ok, false);
  assert.equal(checkRuleSet({ ...base, htmlFiles: ['index.html', 'other.html'] }).ok, false);
  assert.equal(checkRuleSet({ ...base, html: base.html + "\nconst PROFILES_KEY = 'ld_profiles_v2';" }).ok, false);
  assert.equal(checkRuleSet({ ...base, pkg: { dependencies: { leftpad: '1' } } }).ok, false);
  assert.equal(checkRuleSet({ ...base, bundlers: ['vite.config.js'] }).ok, false);
});

test('pr text check fails without a link, a test list, or a screenshot', () => {
  assert.equal(checkPrText('').ok, false);
  assert.equal(checkPrText(goodPr).ok, true);
  assert.equal(checkPrText(goodPr.replace(/https:\S+/, 'https://example.com')).ok, false);
  assert.equal(checkPrText(goodPr.replace('## Tests', '## Notes')).ok, false);
  assert.equal(checkPrText(goodPr.replace('- browser\n', '')).ok, false);
  assert.equal(checkPrText(goodPr.replace('![grid](grid.png)', '')).ok, false);
  const rewritten = goodPr.replace(
    '![grid](grid.png)',
    '[grid](https://cursor.com/agents/x/artifacts?path=%2Fopt%2Fcursor%2Fartifacts%2Fgrid.png)',
  );
  const footer = '\n<!-- CURSOR_AGENT_PR_BODY_END -->\n<img src="https://cursor.com/assets/images/open-in-web-dark.png">';
  assert.equal(checkPrText(rewritten).ok, true);
  assert.equal(checkPrText(rewritten + footer).ok, true);
  assert.equal(checkPrText(goodPr.replace('![grid](grid.png)', '') + footer).ok, false);
});
