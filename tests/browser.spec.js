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
  await expect(page.locator('#of-save-reason')).toHaveText('Tariff number is required to save');
  await page.screenshot({ path: path.join(shots, '08-format-empty.png') });

  await page.setInputFiles('#of-file', path.join(root, 'tests/fixtures/model.csv'));
  await expect(page.locator('#of-model')).toContainText('HS Code');
  await expect(page.locator('#of-drop')).toBeHidden();
  await page.screenshot({ path: path.join(shots, '09-format-model.png') });

  await page.locator('#of-fixed-count').fill('1');
  await page.locator('#of-fixed-count').blur();
  await expect(page.locator('#of-fixed-label')).toHaveText('Fixed row 1 copied from the model');

  const column = page.locator('th.of-m-col', { hasText: /^C$/ });
  const target = page.locator('#of-output [data-of-cell][data-c="0"][data-r="2"]');
  const from = await column.boundingBox();
  const to = await target.boundingBox();
  await page.mouse.move(from.x + from.width / 2, from.y + from.height / 2);
  await page.mouse.down();
  await page.mouse.move(to.x + to.width / 2, to.y + to.height / 2, { steps: 18 });
  await page.mouse.up();
  await expect(page.locator('#of-output .of-htext')).toHaveText('HS Code');
  await expect(page.locator('#of-output .of-data').first()).toHaveText('data');
  await page.screenshot({ path: path.join(shots, '10-format-placed.png'), fullPage: true });

  const origin = page.locator('th.of-m-col', { hasText: /^D$/ });
  const occupied = page.locator('#of-output [data-of-cell][data-c="0"][data-r="2"]');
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
