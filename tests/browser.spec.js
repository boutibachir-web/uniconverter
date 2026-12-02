import { test, expect } from '@playwright/test';
import fs from 'node:fs';
import path from 'node:path';
import { createRequire } from 'node:module';
import { fileURLToPath } from 'node:url';

const require = createRequire(import.meta.url);
const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const shots = path.join(root, 'test-results', 'screenshots');

const COLUMNS = [
  'Tarifnummer',
  'TN Schlüssel',
  'PR',
  'Ursprung',
  'Warenbeschreibung',
  'Rechnungsbetrag',
  'Rohmasse',
  'Eigenmasse',
  'Invoice No',
  'Währung',
];

function escapeRegExp(s) {
  return s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

async function useLocalLibraries(page) {
  const xlsxPath = require.resolve('xlsx/dist/xlsx.full.min.js');
  const excelPath = require.resolve('exceljs/dist/exceljs.min.js');
  await page.route('https://cdnjs.cloudflare.com/**', async route => {
    const url = route.request().url();
    if (url.includes('/xlsx/')) {
      await route.fulfill({ path: xlsxPath, contentType: 'application/javascript' });
      return;
    }
    if (url.includes('/exceljs/')) {
      await route.fulfill({ path: excelPath, contentType: 'application/javascript' });
      return;
    }
    await route.abort();
  });
  await page.route('https://raw.githubusercontent.com/**', route => route.abort());
}

async function openClean(page) {
  fs.mkdirSync(shots, { recursive: true });
  await useLocalLibraries(page);
  await page.goto('/');
  await page.evaluate(() => localStorage.clear());
  await page.reload();
  await expect(page.locator('#ph-country')).toHaveClass(/active/);
}

async function chooseSwitzerland(page) {
  await page.locator('.country-card', { hasText: 'FastLogistics LINEDROP' }).click();
  await expect(page.locator('#ph-upload')).toHaveClass(/active/);
}

async function mapColumns(page, shotPath) {
  await page.locator('#map-columns-btn').click();
  await expect(page.locator('#ph-mapping')).toHaveClass(/active/);
  for (const name of COLUMNS) {
    const exact = new RegExp(`^${escapeRegExp(name)}$`);
    await page.locator('#pool .marble', { hasText: exact }).click();
    await page.locator('#targets .target', { hasText: exact }).click();
  }
  if (shotPath) await page.screenshot({ path: shotPath });
  await page.locator('[data-action="go-configure"]').click();
  await expect(page.locator('#ph-configure')).toHaveClass(/active/);
}

async function generate(page, expectedCell) {
  await page.locator('#colli-input').fill('3');
  await page.locator('#gen-btn').click();
  await expect(page.locator('#modal-date')).toHaveClass(/open/);
  await page.locator('#date-input').fill('2024-06-15');
  await page.locator('[data-action="submit-date"]').click();
  await expect(page.locator('#ph-edit')).toHaveClass(/active/, { timeout: 15000 });
  await expect.poll(async () => {
    return page.locator('#edit-tbody input').evaluateAll(els => els.map(el => el.value));
  }).toContain(expectedCell);
  const err = page.locator('#err-configure.on, #err-mapping.on, #err-edit.on');
  if (await err.count()) {
    throw new Error(await err.first().innerText());
  }
}

test('load a file, save a profile, export xlsx', async ({ page }) => {
  await openClean(page);
  await page.screenshot({ path: path.join(shots, '01-choose-output.png') });

  await chooseSwitzerland(page);
  // sample.csv starts with a UTF-8 BOM. Without it, Schlüssel and Währung are misread.
  await page.setInputFiles('#file-input', path.join(root, 'tests/fixtures/sample.csv'));
  await expect(page.locator('.file-row')).toContainText('sample.csv');
  await expect(page.locator('.file-row')).toContainText('1 rows');
  await page.screenshot({ path: path.join(shots, '02-file-loaded.png') });

  await mapColumns(page, path.join(shots, '03-mapping.png'));

  await generate(page, 'Laptop');
  const values = await page.locator('#edit-tbody input').evaluateAll(els => els.map(el => el.value));
  expect(values).toContain('Laptop');
  expect(values).toContain('1.234');
  expect(values).toContain('84713000');
  await page.screenshot({ path: path.join(shots, '04-edit-grid.png'), fullPage: true });

  const profiles = await page.evaluate(() => JSON.parse(localStorage.getItem('ld_profiles_v1') || '[]'));
  expect(profiles).toHaveLength(1);
  expect(profiles[0].name).toMatch(/^auto_/);
  expect(profiles[0].mapping.Tarifnummer).toBe('Tarifnummer');

  const downloadPromise = page.waitForEvent('download');
  await page.locator('#edit-dl-btn').click();
  const download = await downloadPromise;
  expect(download.suggestedFilename()).toBe('sample_LINEDROP.xlsx');

  await page.goto('/');
  await chooseSwitzerland(page);
  await page.setInputFiles('#file-input', path.join(root, 'tests/fixtures/sample.csv'));
  await expect(page.locator('.file-row')).toContainText('sample.csv');
  await page.locator('#map-columns-btn').click();
  await expect(page.locator('#ph-configure')).toHaveClass(/active/);
  await expect(page.locator('#ph-mapping')).not.toHaveClass(/active/);
  await expect(page.locator('#colli-input')).toBeVisible();
  await expect(page.locator('#ph-configure')).toHaveCSS('opacity', '1');
  await page.screenshot({ path: path.join(shots, '05-profile-applied.png') });
});

test('an xls upload is exported as xlsx', async ({ page }) => {
  const XLSX = require('xlsx');
  const xlsPath = path.join(root, 'test-results', 'lines.xls');
  fs.mkdirSync(path.dirname(xlsPath), { recursive: true });
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet([
    COLUMNS,
    ['94051000', 'L1', '1', 'DE', 'Lamp', '8.5', '1.2', '1.0', 'INV-1', 'EUR'],
  ]);
  XLSX.utils.book_append_sheet(wb, ws, 'Lines');
  XLSX.writeFile(wb, xlsPath, { bookType: 'xls' });

  await openClean(page);
  await chooseSwitzerland(page);
  await page.setInputFiles('#file-input', xlsPath);
  await expect(page.locator('.file-row')).toContainText('lines.xls');
  await mapColumns(page);
  await generate(page, 'Lamp');
  const values = await page.locator('#edit-tbody input').evaluateAll(els => els.map(el => el.value));
  expect(values).toContain('Lamp');

  const downloadPromise = page.waitForEvent('download');
  await page.locator('#edit-dl-btn').click();
  const download = await downloadPromise;
  expect(download.suggestedFilename()).toBe('lines_LINEDROP.xlsx');
  await page.screenshot({ path: path.join(shots, '06-xls-exported.png'), fullPage: true });
});

test('Germany still converts a mapped file', async ({ page }) => {
  const columns = [
    'Warennr',
    'Artikelnr',
    'Menge',
    'Preis',
    'Ursprungsland',
    'Eigenmasse',
    'Rohmasse',
    'Warenbezeichnung',
  ];
  await openClean(page);
  await page.locator('.country-card', { hasText: 'DBH Upload' }).click();
  await expect(page.locator('#ph-upload')).toHaveClass(/active/);
  await page.setInputFiles('#file-input', path.join(root, 'tests/fixtures/de-sample.csv'));
  await expect(page.locator('.file-row')).toContainText('de-sample.csv');
  await page.locator('#map-columns-btn').click();
  await expect(page.locator('#ph-mapping')).toHaveClass(/active/);
  for (const name of columns) {
    const exact = new RegExp(`^${escapeRegExp(name)}$`);
    await page.locator('#pool .marble', { hasText: exact }).click();
    await page.locator('#targets .target', { hasText: exact }).click();
  }
  await page.locator('[data-action="go-configure"]').click();
  await expect(page.locator('#ph-configure')).toHaveClass(/active/);
  await page.locator('#colli-input').fill('3');
  await page.locator('#gen-btn').click();
  await expect(page.locator('#modal-pr')).toHaveClass(/open/);
  await page.locator('.pr-option', { hasText: 'No preference' }).click();
  await expect(page.locator('#modal-betrieblicheid')).toHaveClass(/open/);
  await page.locator('#betrieblicheid-input').fill('BID1');
  await page.locator('[data-action="submit-betrieblicheid"]').click();
  await expect(page.locator('#ph-edit')).toHaveClass(/active/, { timeout: 15000 });
  await expect.poll(async () => {
    return page.locator('#edit-tbody input').evaluateAll(els => els.map(el => el.value));
  }).toContain('Cable');
  const values = await page.locator('#edit-tbody input').evaluateAll(els => els.map(el => el.value));
  expect(values).toContain('Cable');
  expect(values).toContain('84713000');
  expect(values).toContain('100');
  expect(values).toContain('BID1');
  await page.screenshot({ path: path.join(shots, '07-germany-grid.png'), fullPage: true });
});

test('build an output profile on the new screen', async ({ page }) => {
  await openClean(page);
  await page.locator('#create-output-profile').click();
  await expect(page.locator('#ph-format')).toHaveClass(/active/);
  await expect(page.locator('#of-save')).toBeDisabled();
  await expect(page.locator('#of-checklist')).toContainText('Tariff number is required');
  await page.screenshot({ path: path.join(shots, '08-format-empty.png') });

  await page.setInputFiles('#of-file', path.join(root, 'tests/fixtures/model.csv'));
  await expect(page.locator('#of-model')).toContainText('HS Code');
  await expect(page.locator('#of-drop')).toBeHidden();
  await page.screenshot({ path: path.join(shots, '09-format-model.png') });

  const column = page.locator('th.of-m-col', { hasText: /^C$/ });
  const target = page.locator('#of-output [data-of-cell][data-c="0"][data-r="1"]');
  const from = await column.boundingBox();
  const to = await target.boundingBox();
  await page.mouse.move(from.x + from.width / 2, from.y + from.height / 2);
  await page.mouse.down();
  await page.mouse.move(to.x + to.width / 2, to.y + to.height / 2, { steps: 18 });
  await page.mouse.up();
  await expect(page.locator('#of-output .of-htext')).toHaveText('HS Code');
  await expect(page.locator('#of-output .of-data').first()).toHaveText('data');
  await expect(page.locator('#of-save')).toBeDisabled();
  await expect(page.locator('#of-checklist')).toContainText('Choose a field type for block A1');
  await expect(page.locator('#of-checklist')).toContainText('Tariff number is required');
  await expect(page.locator('#of-checklist .ok')).toHaveCount(0);
  await page.screenshot({ path: path.join(shots, '10-format-placed.png'), fullPage: true });

  const origin = page.locator('th.of-m-col', { hasText: /^D$/ });
  const occupied = page.locator('#of-output [data-of-cell][data-c="0"][data-r="1"]');
  const originBox = await origin.boundingBox();
  const occupiedBox = await occupied.boundingBox();
  await page.mouse.move(originBox.x + originBox.width / 2, originBox.y + originBox.height / 2);
  await page.mouse.down();
  await page.mouse.move(occupiedBox.x + occupiedBox.width / 2, occupiedBox.y + occupiedBox.height / 2, { steps: 18 });
  await expect(page.locator('#of-park-note')).toBeVisible();
  await expect(page.locator('#of-park-note')).toHaveText('These cells are already used');
  await expect(page.locator('#of-ghost')).toHaveClass(/bad/);
  await page.screenshot({ path: path.join(shots, '11-format-parking.png') });
  await page.mouse.up();
  await expect(page.locator('#of-park-note')).toBeHidden();
  await expect(page.locator('#of-output .of-htext')).toHaveCount(1);

  await page.locator('#of-undo').click();
  await expect(page.locator('#of-output .of-htext')).toHaveCount(0);
  await page.locator('#of-redo').click();
  await expect(page.locator('#of-output .of-htext')).toHaveText('HS Code');

  await page.locator('#of-output .of-htext').click();
  await expect(page.locator('#of-type-pop')).toBeVisible();
  await expect(page.locator('#of-type-pop')).toContainText('Tariff number');
  await expect(page.locator('#of-type-pop')).toContainText('Required');
  await expect(page.locator('#of-type-pop')).toContainText('Used for consolidation');
  await expect(page.locator('#of-type-pop')).toContainText('Other');
  await expect(page.locator('#of-type-pop')).not.toContainText('metier-');
  await page.locator('#of-type-pop').screenshot({ path: path.join(shots, '12-format-types.png') });
  await page.locator('#of-type-pop .of-type', { hasText: 'Tariff number' }).click();
  await expect(page.locator('#of-zeros')).toBeChecked();
  await page.locator('#of-type-pop').screenshot({ path: path.join(shots, '12b-format-tariff-option.png') });
  await expect(page.locator('#of-checklist .ok')).toHaveCount(2);
  await expect(page.locator('#of-save')).toBeEnabled();

  await page.locator('#of-save').click();
  await expect(page.locator('#modal-format-save')).toHaveClass(/open/);
  await expect(page.locator('#of-name')).toHaveValue('MODEL');
  await page.locator('#of-name').fill('ACME_LINEDROP');
  await page.locator('[data-action="format-pick-file"][data-format="csv"]').click();
  await expect(page.locator('#of-csv-opts')).toBeVisible();
  await page.screenshot({ path: path.join(shots, '13-format-save.png') });

  const downloadPromise = page.waitForEvent('download');
  await page.locator('#of-test-file').click();
  const download = await downloadPromise;
  expect(download.suggestedFilename()).toBe('ACME_LINEDROP_test.csv');
  const testPath = path.join(root, 'test-results', 'acme-test.csv');
  await download.saveAs(testPath);
  const testText = fs.readFileSync(testPath, 'utf8');
  expect(testText).toContain('00001234');
  expect(testText).toContain('8471300000');
  expect(testText).not.toMatch(/(^|\r\n)1234(\r\n|$)/);

  await page.locator('#of-confirm-save').click();
  await expect(page.locator('#modal-format-save')).not.toHaveClass(/open/);
  const stored = await page.evaluate(() => JSON.parse(localStorage.getItem('ld_output_formats_v1')));
  expect(stored).toHaveLength(1);
  expect(stored[0].name).toBe('ACME_LINEDROP');
  expect(stored[0].format).toBe('csv');
  expect(stored[0].columns.some(c => c.type === 'metier-tarifnr')).toBe(true);
  const mappings = await page.evaluate(() => localStorage.getItem('ld_profiles_v1'));
  expect(mappings).toBeNull();
});

test('the mouse can select a range, stretch it, and both windows scroll together', async ({ page }) => {
  await openClean(page);
  await page.locator('#create-output-profile').click();
  await page.setInputFiles('#of-file', path.join(root, 'tests/fixtures/model.csv'));
  await page.locator('.of-m-cell[data-c="0"][data-r="1"]').waitFor();

  const start = page.locator('.of-m-cell[data-c="0"][data-r="1"]');
  const end = page.locator('.of-m-cell[data-c="1"][data-r="2"]');
  const startBox = await start.boundingBox();
  const endBox = await end.boundingBox();
  await page.mouse.move(startBox.x + startBox.width / 2, startBox.y + startBox.height / 2);
  await page.mouse.down();
  await page.mouse.move(endBox.x + endBox.width / 2, endBox.y + endBox.height / 2, { steps: 15 });
  await page.mouse.up();
  await expect(page.locator('.of-m-cell.of-sel')).toHaveCount(4);
  await page.screenshot({ path: path.join(shots, '15-range-after.png') });

  await page.locator('.of-m-cell[data-c="2"][data-r="2"]').click({ modifiers: ['Shift'] });
  await expect(page.locator('.of-m-cell.of-sel')).toHaveCount(6);

  const headC = await page.locator('th.of-m-col', { hasText: /^C$/ }).boundingBox();
  const headD = await page.locator('th.of-m-col', { hasText: /^D$/ }).boundingBox();
  await page.mouse.move(headC.x + headC.width / 2, headC.y + headC.height / 2);
  await page.mouse.down();
  await page.mouse.move(headD.x + headD.width / 2, headD.y + headD.height / 2, { steps: 10 });
  await page.mouse.up();
  await expect(page.locator('.of-m-cell.of-sel')).toHaveCount(6);

  await page.mouse.move(startBox.x + startBox.width / 2, startBox.y + startBox.height / 2);
  await page.mouse.down();
  await page.mouse.move(endBox.x + endBox.width / 2, endBox.y + endBox.height / 2, { steps: 12 });
  await page.mouse.up();
  const drop = await page.locator('#of-output [data-of-cell][data-c="0"][data-r="1"]').boundingBox();
  await page.mouse.move(startBox.x + startBox.width / 2, startBox.y + startBox.height / 2);
  await page.mouse.down();
  await page.mouse.move(drop.x + drop.width / 2, drop.y + drop.height / 2, { steps: 18 });
  await page.mouse.up();
  await expect(page.locator('#of-output .of-htext')).toHaveCount(2);
  await expect(page.locator('#of-output')).toContainText('Article');
  await expect(page.locator('#of-output')).toContainText('Description');
  await page.screenshot({ path: path.join(shots, '16-range-dropped.png'), fullPage: true });

  await page.locator('.of-m-cell[data-c="2"][data-r="1"]').click();
  const handle = await page.locator('.of-fill').boundingBox();
  await page.mouse.move(handle.x + 4, handle.y + 4);
  await page.mouse.down();
  await page.mouse.move(handle.x + 4, handle.y + 48, { steps: 8 });
  await page.mouse.up();
  await expect(page.locator('.of-extend-tag')).toHaveText('Extends to last row');
  const stretched = await page.locator('.of-m-cell[data-c="2"][data-r="1"]').boundingBox();
  const target = await page.locator('#of-output [data-of-cell][data-c="3"][data-r="1"]').boundingBox();
  await page.mouse.move(stretched.x + stretched.width / 2, stretched.y + stretched.height / 2);
  await page.mouse.down();
  await page.mouse.move(target.x + target.width / 2, target.y + target.height / 2, { steps: 16 });
  await page.mouse.up();
  await expect(page.locator('#of-output .of-extend')).toContainText('Extends to last row');

  const widePath = path.join(root, 'test-results', 'wide-model.csv');
  fs.mkdirSync(path.dirname(widePath), { recursive: true });
  const headers = Array.from({ length: 16 }, (_, i) => 'Col' + (i + 1));
  const body = Array.from({ length: 24 }, (_, r) => headers.map((_, c) => 'r' + r + 'c' + c).join(','));
  fs.writeFileSync(widePath, headers.join(',') + '\n' + body.join('\n'));
  await page.setInputFiles('#of-file', widePath);
  await expect(page.locator('.of-m-cell')).toHaveCount(16 * 25);
  await page.addStyleTag({ content: '.of-sheet td,.of-sheet th{min-width:120px}' });
  await page.locator('#of-model').evaluate(el => { el.scrollTop = 100; el.scrollLeft = 60; });
  await expect.poll(() => page.locator('#of-output').evaluate(el => el.scrollTop)).toBe(100);
  await expect.poll(() => page.locator('#of-output').evaluate(el => el.scrollLeft)).toBe(60);
  await page.locator('#of-output').evaluate(el => { el.scrollTop = 40; el.scrollLeft = 20; });
  await expect.poll(() => page.locator('#of-model').evaluate(el => el.scrollTop)).toBe(40);
  await expect.poll(() => page.locator('#of-model').evaluate(el => el.scrollLeft)).toBe(20);
});

test('a header cell can take a data zone beside it, under it, or as one cell', async ({ page }) => {
  await openClean(page);
  await page.locator('#create-output-profile').click();
  await page.setInputFiles('#of-file', path.join(root, 'tests/fixtures/model.csv'));
  await page.locator('.of-m-cell', { hasText: 'Origin' }).click();
  await page.locator('#of-mark-header').click();
  await expect(page.locator('.of-mark-tag')).toHaveText('Header');

  const origin = await page.locator('.of-m-cell', { hasText: 'Origin' }).boundingBox();
  const headerTarget = await page.locator('#of-output [data-of-cell][data-c="1"][data-r="2"]').boundingBox();
  await page.mouse.move(origin.x + origin.width / 2, origin.y + origin.height / 2);
  await page.mouse.down();
  await page.mouse.move(headerTarget.x + headerTarget.width / 2, headerTarget.y + headerTarget.height / 2, { steps: 16 });
  await page.mouse.up();
  await expect(page.locator('#of-output')).toContainText('Origin');
  await expect(page.locator('#of-checklist')).toContainText('Add a data zone for Origin');
  await expect(page.locator('#of-save')).toBeDisabled();
  await page.screenshot({ path: path.join(shots, '17-header-without-zone.png'), fullPage: true });

  const rightA = await page.locator('#of-output [data-of-cell][data-c="2"][data-r="2"]').boundingBox();
  const rightB = await page.locator('#of-output [data-of-cell][data-c="4"][data-r="2"]').boundingBox();
  await page.mouse.move(rightA.x + 8, rightA.y + rightA.height / 2);
  await page.mouse.down();
  await page.mouse.move(rightB.x + rightB.width / 2, rightB.y + rightB.height / 2, { steps: 12 });
  await page.mouse.up();
  await expect(page.locator('#of-output [data-c="2"][data-r="2"]')).toHaveText('data');
  await expect(page.locator('#of-output [data-c="4"][data-r="2"]')).toHaveText('data');
  await expect(page.locator('#of-checklist')).toContainText('Data zone added');
  await page.screenshot({ path: path.join(shots, '18-zone-right.png'), fullPage: true });

  await page.locator('#of-output .of-htext').click();
  await page.locator('[data-action="format-remove"]').click();
  await page.locator('.of-m-cell', { hasText: 'Origin' }).click();
  await page.locator('#of-mark-header').click();
  const again = await page.locator('.of-m-cell', { hasText: 'Origin' }).boundingBox();
  const belowHeader = await page.locator('#of-output [data-of-cell][data-c="1"][data-r="2"]').boundingBox();
  await page.mouse.move(again.x + again.width / 2, again.y + again.height / 2);
  await page.mouse.down();
  await page.mouse.move(belowHeader.x + belowHeader.width / 2, belowHeader.y + belowHeader.height / 2, { steps: 14 });
  await page.mouse.up();
  const underA = await page.locator('#of-output [data-of-cell][data-c="1"][data-r="3"]').boundingBox();
  const underB = await page.locator('#of-output [data-of-cell][data-c="1"][data-r="5"]').boundingBox();
  await page.mouse.move(underA.x + underA.width / 2, underA.y + 8);
  await page.mouse.down();
  await page.mouse.move(underB.x + underB.width / 2, underB.y + underB.height / 2, { steps: 10 });
  await page.mouse.up();
  await expect(page.locator('#of-output [data-c="1"][data-r="3"]')).toHaveText('data');
  await expect(page.locator('#of-output [data-c="1"][data-r="5"]')).toHaveText('data');
  await page.screenshot({ path: path.join(shots, '19-zone-below.png'), fullPage: true });

  await page.locator('#of-output .of-htext').click();
  await page.locator('[data-action="format-remove"]').click();
  await page.locator('.of-m-cell', { hasText: 'Origin' }).click();
  await page.locator('#of-mark-header').click();
  const third = await page.locator('.of-m-cell', { hasText: 'Origin' }).boundingBox();
  const alone = await page.locator('#of-output [data-of-cell][data-c="0"][data-r="2"]').boundingBox();
  await page.mouse.move(third.x + third.width / 2, third.y + third.height / 2);
  await page.mouse.down();
  await page.mouse.move(alone.x + alone.width / 2, alone.y + alone.height / 2, { steps: 12 });
  await page.mouse.up();
  const one = await page.locator('#of-output [data-of-cell][data-c="2"][data-r="4"]').boundingBox();
  await page.mouse.move(one.x + 12, one.y + one.height / 2);
  await page.mouse.down();
  await page.mouse.move(one.x + one.width - 10, one.y + one.height / 2, { steps: 6 });
  await page.mouse.up();
  await expect(page.locator('#of-output [data-c="2"][data-r="4"]')).toHaveText('data');
  await expect(page.locator('#of-output .of-data')).toHaveCount(1);
  await page.screenshot({ path: path.join(shots, '20-zone-cell.png'), fullPage: true });
  const handle = await page.locator('.of-data-fill').boundingBox();
  await page.mouse.move(handle.x + 4, handle.y + 4);
  await page.mouse.down();
  await page.mouse.move(handle.x + 4, handle.y + 50, { steps: 8 });
  await page.mouse.up();
  await expect(page.locator('#of-output .of-extend')).toHaveText('Extends to last row');
  await page.screenshot({ path: path.join(shots, '21-zone-extended.png'), fullPage: true });
});

test('a model with several sheets is refused before it is shown', async ({ page }) => {
  const XLSX = require('xlsx');
  const bookPath = path.join(root, 'test-results', 'two-sheets.xlsx');
  fs.mkdirSync(path.dirname(bookPath), { recursive: true });
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['HS Code'], ['1']]), 'Lines');
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['Note'], ['x']]), 'Notes');
  XLSX.writeFile(wb, bookPath);

  await openClean(page);
  await page.locator('#create-output-profile').click();
  await page.setInputFiles('#of-file', bookPath);
  await expect(page.locator('#modal-format-sheet')).toHaveClass(/open/);
  await expect(page.locator('#format-sheet-msg')).toHaveText('This file has several sheets. Use a file with a single sheet.');
  await expect(page.locator('#of-model')).toBeHidden();
  await expect(page.locator('#of-drop')).toBeVisible();
  await page.screenshot({ path: path.join(shots, '14-format-multisheet.png') });
  await page.locator('[data-action="close-format-sheet"]').click();
  await expect(page.locator('#modal-format-sheet')).not.toHaveClass(/open/);
  await expect(page.locator('#ph-country')).not.toHaveClass(/active/);
});
