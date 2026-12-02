import { test, expect } from '@playwright/test';
import fs from 'node:fs';
import path from 'node:path';
import { createRequire } from 'node:module';
import { fileURLToPath } from 'node:url';

const require = createRequire(import.meta.url);
const XLSX = require('xlsx');
const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const shots = path.join(root, 'test-results', 'screenshots');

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

async function openBuilder(page) {
  fs.mkdirSync(shots, { recursive: true });
  await useLocalLibraries(page);
  await page.goto('/');
  await page.evaluate(() => localStorage.clear());
  await page.reload();
  await page.locator('#create-output-profile').click();
  await expect(page.locator('#ph-format')).toHaveClass(/active/);
}

async function drag(page, from, to, steps = 14) {
  await page.mouse.move(from.x, from.y);
  await page.mouse.down();
  await page.mouse.move(to.x, to.y, { steps });
}

async function box(locator) {
  const value = await locator.boundingBox();
  if (!value) throw new Error('no box for ' + locator);
  return value;
}

function mid(rect) {
  return { x: rect.x + rect.width / 2, y: rect.y + rect.height / 2 };
}

async function loadBuffer(page, name, rows, bookType) {
  const file = path.join(root, 'test-results', name);
  fs.mkdirSync(path.dirname(file), { recursive: true });
  if (bookType === 'csv') {
    fs.writeFileSync(file, rows.map(row => row.join(',')).join('\n'));
  } else {
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(rows), 'Lines');
    if (String(name).includes('multi')) {
      XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['Other']]), 'Notes');
    }
    XLSX.writeFile(wb, file, { bookType: bookType || 'xlsx' });
  }
  await page.setInputFiles('#of-file', file);
}

const MODEL = [
  ['Article', 'Description', 'HS Code', 'Origin'],
  ['1001', 'Cable', '1234', 'CN'],
  ['1002', 'Lamp', '8471300000', 'DE'],
];

test('full builder walkthrough with the mouse', async ({ page }) => {
  test.setTimeout(180000);
  page.setDefaultTimeout(15000);
  await openBuilder(page);

  await loadBuffer(page, 'walk.csv', MODEL, 'csv');
  await expect(page.locator('#of-model')).toContainText('HS Code');
  await expect(page.locator('#of-drop')).toBeHidden();
  await page.screenshot({ path: path.join(shots, 'w01-csv.png') });

  await loadBuffer(page, 'walk.xlsx', MODEL, 'xlsx');
  await expect(page.locator('#of-model')).toContainText('Lamp');
  await page.screenshot({ path: path.join(shots, 'w02-xlsx.png') });

  await loadBuffer(page, 'walk.xls', MODEL, 'xls');
  await expect(page.locator('#of-model')).toContainText('Cable');
  await page.screenshot({ path: path.join(shots, 'w03-xls.png') });

  await loadBuffer(page, 'walk-multi.xlsx', MODEL, 'xlsx');
  await expect(page.locator('#modal-format-sheet')).toHaveClass(/open/);
  await expect(page.locator('#format-sheet-msg')).toHaveText('This file has several sheets. Use a file with a single sheet.');
  await expect(page.locator('#of-model')).toBeHidden();
  await page.screenshot({ path: path.join(shots, 'w04-multisheet.png') });
  await page.locator('[data-action="close-format-sheet"]').click();

  await loadBuffer(page, 'walk.csv', MODEL, 'csv');
  await page.locator('.of-m-cell[data-c="0"][data-r="1"]').click();
  await expect(page.locator('.of-m-cell.of-sel')).toHaveCount(1);

  const a = await box(page.locator('.of-m-cell[data-c="0"][data-r="1"]'));
  const b = await box(page.locator('.of-m-cell[data-c="1"][data-r="2"]'));
  await drag(page, mid(a), mid(b), 12);
  await page.mouse.up();
  await expect(page.locator('.of-m-cell.of-sel')).toHaveCount(4);
  await page.screenshot({ path: path.join(shots, 'w05-range.png') });

  await page.locator('.of-m-cell[data-c="2"][data-r="2"]').click({ modifiers: ['Shift'] });
  await expect(page.locator('.of-m-cell.of-sel')).toHaveCount(6);

  await page.locator('th.of-m-col', { hasText: /^C$/ }).click();
  await expect(page.locator('.of-m-cell.of-sel')).toHaveCount(3);
  const headC = await box(page.locator('th.of-m-col', { hasText: /^C$/ }));
  const headD = await box(page.locator('th.of-m-col', { hasText: /^D$/ }));
  await drag(page, mid(headC), mid(headD), 8);
  await page.mouse.up();
  await expect(page.locator('.of-m-cell.of-sel')).toHaveCount(6);

  await page.locator('.of-m-row[data-r="1"]').click();
  await expect(page.locator('.of-m-cell.of-sel')).toHaveCount(4);
  await page.screenshot({ path: path.join(shots, 'w06-row.png') });

  const rowHead = await box(page.locator('.of-m-row[data-r="2"]'));
  const outA = await box(page.locator('#of-output [data-of-cell][data-c="0"][data-r="1"]'));
  await page.locator('.of-m-row[data-r="1"]').click();
  await drag(page, mid(await box(page.locator('.of-m-row[data-r="1"]'))), mid(outA), 16);
  await page.mouse.up();
  await expect(page.locator('#of-output .of-htext')).toHaveCount(4);

  await page.locator('#of-undo').click();
  await expect(page.locator('#of-output .of-htext')).toHaveCount(0);
  await page.locator('#of-redo').click();
  await expect(page.locator('#of-output .of-htext')).toHaveCount(4);
  await page.locator('#of-undo').click();

  await page.locator('th.of-m-col', { hasText: /^C$/ }).click();
  const col = await box(page.locator('th.of-m-col', { hasText: /^C$/ }));
  await drag(page, mid(col), mid(outA), 16);
  await page.mouse.up();
  await expect(page.locator('#of-output .of-htext')).toHaveText('HS Code');
  const fixedData = await page.locator('#of-output .of-data').count();
  expect(fixedData).toBeGreaterThan(0);
  await expect(page.locator('#of-output .of-extend')).toHaveCount(0);

  const originHead = await box(page.locator('th.of-m-col', { hasText: /^D$/ }));
  await drag(page, mid(originHead), mid(outA), 16);
  await expect(page.locator('#of-park-note')).toBeVisible();
  await page.screenshot({ path: path.join(shots, 'w07-conflict.png') });
  await page.mouse.up();
  await expect(page.locator('#of-output .of-htext')).toHaveCount(1);
  await page.locator('#of-undo').click();

  await page.locator('th.of-m-col', { hasText: /^A$/ }).click();
  const handle = await box(page.locator('.of-fill'));
  await drag(page, { x: handle.x + 4, y: handle.y + 4 }, { x: handle.x + 4, y: handle.y + 40 }, 8);
  await page.mouse.up();
  await expect(page.locator('.of-extend-tag')).toHaveText('Extends to last row');
  const stretched = await box(page.locator('th.of-m-col', { hasText: /^A$/ }));
  const outB = await box(page.locator('#of-output [data-of-cell][data-c="1"][data-r="1"]'));
  await drag(page, mid(stretched), mid(outB), 14);
  await page.mouse.up();
  await expect(page.locator('#of-output .of-extend')).toHaveText('Extends to last row');
  await page.screenshot({ path: path.join(shots, 'w08-extended-block.png') });
  await page.locator('#of-undo').click();

  const originCell = page.locator('.of-m-cell[data-c="3"][data-r="0"]');
  await originCell.click();
  await page.locator('#of-mark-header').click();
  await expect(page.locator('.of-mark-tag')).toHaveText('Header');
  const mark = await box(originCell);
  const slot = await box(page.locator('#of-output [data-of-cell][data-c="3"][data-r="3"]'));
  await drag(page, mid(mark), mid(slot), 14);
  await page.mouse.up();
  await expect(page.locator('#of-checklist')).toContainText('Add a data zone for Origin');
  await page.screenshot({ path: path.join(shots, 'w09-header-only.png') });

  async function zone(c1, r1, c2, r2) {
    const start = await box(page.locator(`#of-output [data-of-cell][data-c="${c1}"][data-r="${r1}"]`));
    const finish = await box(page.locator(`#of-output [data-of-cell][data-c="${c2}"][data-r="${r2}"]`));
    await drag(page, { x: start.x + 8, y: start.y + 8 }, mid(finish), 10);
    await page.mouse.up();
  }

  await zone(5, 3, 3, 3);
  await expect(page.locator('#of-park-note')).toBeVisible();
  await expect(page.locator('#of-checklist')).toContainText('Add a data zone for Origin');
  await expect(page.locator('#of-output [data-c="3"][data-r="3"] .of-htext')).toHaveText('Origin');
  await page.screenshot({ path: path.join(shots, 'w09b-zone-conflict.png') });

  await zone(4, 3, 6, 3);
  await expect(page.locator('#of-output [data-c="4"][data-r="3"]')).toHaveText('data');
  await expect(page.locator('#of-output [data-c="6"][data-r="3"]')).toHaveText('data');
  await page.screenshot({ path: path.join(shots, 'w10-zone-right.png') });
  await page.locator('#of-undo').click();
  await expect(page.locator('#of-checklist')).toContainText('Add a data zone for Origin');
  await page.locator('#of-redo').click();
  await expect(page.locator('#of-output [data-c="5"][data-r="3"]')).toHaveText('data');
  await page.locator('#of-undo').click();

  await zone(3, 4, 3, 6);
  await expect(page.locator('#of-output [data-c="3"][data-r="4"]')).toHaveText('data');
  await expect(page.locator('#of-output [data-c="3"][data-r="6"]')).toHaveText('data');
  await page.screenshot({ path: path.join(shots, 'w11-zone-below.png') });
  await page.locator('#of-undo').click();

  await zone(0, 3, 2, 3);
  await expect(page.locator('#of-output [data-c="0"][data-r="3"]')).toHaveText('data');
  await expect(page.locator('#of-output [data-c="2"][data-r="3"]')).toHaveText('data');
  await page.screenshot({ path: path.join(shots, 'w12-zone-left.png') });
  await page.locator('#of-undo').click();

  await zone(3, 1, 3, 2);
  await expect(page.locator('#of-output [data-c="3"][data-r="1"]')).toHaveText('data');
  await page.screenshot({ path: path.join(shots, 'w13-zone-above.png') });
  await page.locator('#of-undo').click();

  await zone(5, 5, 5, 5);
  await expect(page.locator('#of-output .of-data')).toHaveCount(1);
  await page.screenshot({ path: path.join(shots, 'w14-zone-cell.png') });
  const dataHandle = await box(page.locator('.of-data-fill'));
  await drag(page, { x: dataHandle.x + 4, y: dataHandle.y + 4 }, { x: dataHandle.x + 4, y: dataHandle.y + 46 }, 8);
  await page.mouse.up();
  await expect(page.locator('#of-output .of-extend')).toHaveText('Extends to last row');
  await page.screenshot({ path: path.join(shots, 'w15-zone-column.png') });

  await page.locator('#of-output .of-htext').click();
  const types = ['Tariff number', 'Article number', 'Tariff key', 'Preference', 'Country of origin', 'Goods description', 'Value', 'Currency', 'Gross weight', 'Net weight', 'Quantity', 'Invoice number', 'Number of packages', 'Internal reference', 'Invoice date', 'Other'];
  for (const name of types) {
    await page.locator('#of-type-pop .of-type', { hasText: name }).click();
    await expect(page.locator('#of-type-pop .of-type', { hasText: name })).toBeVisible();
  }
  await page.locator('#of-type-pop .of-type', { hasText: 'Tariff number' }).click();
  await expect(page.locator('#of-zeros')).toBeChecked();
  await expect(page.locator('#of-save')).toBeEnabled();
  await page.locator('#of-zeros').uncheck();
  await expect(page.locator('#of-zeros')).not.toBeChecked();
  await page.screenshot({ path: path.join(shots, 'w16-tariff.png') });
  await page.locator('#of-save').click();
  await expect(page.locator('#modal-format-save')).toHaveClass(/open/);
  await page.locator('[data-action="format-pick-file"][data-format="csv"]').click();
  const plainPromise = page.waitForEvent('download');
  await page.locator('#of-test-file').click();
  const plain = await plainPromise;
  const plainPath = path.join(root, 'test-results', 'walk-zeros-off.csv');
  await plain.saveAs(plainPath);
  const plainText = fs.readFileSync(plainPath, 'utf8');
  expect(plainText).toContain('1234');
  expect(plainText).not.toContain('00001234');
  expect(plainText).toContain('8471300000');
  await page.locator('[data-action="close-format-save"]').click();
  await page.locator('#of-undo').click();
  await page.locator('#of-output .of-htext').click();
  await expect(page.locator('#of-zeros')).toBeChecked();

  await page.locator('.of-win-t', { hasText: 'Model file' }).click();
  await expect(page.locator('#of-type-pop')).toBeHidden();
  await page.locator('th.of-m-col', { hasText: /^B$/ }).click();
  const second = await box(page.locator('th.of-m-col', { hasText: /^B$/ }));
  const free = await box(page.locator('#of-output [data-of-cell][data-c="0"][data-r="1"]'));
  await drag(page, mid(second), mid(free), 12);
  await page.mouse.up();
  await expect(page.locator('#of-save')).toBeDisabled();
  await expect(page.locator('#of-checklist')).toContainText('Choose a field type for block A1');
  await page.locator('#of-output .of-htext', { hasText: 'Description' }).click();
  await expect(page.locator('#of-type-pop .of-type', { hasText: 'Tariff number' })).toBeDisabled();
  await expect(page.locator('#of-type-pop .of-type', { hasText: 'Tariff number' })).toContainText('Already used');
  await page.locator('#of-type-pop .of-type', { hasText: /^Other$/ }).click();
  await page.locator('#of-output .of-htext', { hasText: 'Origin' }).click();
  await page.locator('#of-type-pop .of-type', { hasText: /^Other$/ }).click();
  await expect(page.locator('#of-checklist')).toContainText('Tariff number is required');
  await page.locator('#of-type-pop .of-type', { hasText: 'Tariff number' }).click();
  await expect(page.locator('#of-save')).toBeEnabled();
  await page.screenshot({ path: path.join(shots, 'w17-checklist-ok.png') });

  await page.locator('#of-save').click();
  await expect(page.locator('#modal-format-save')).toHaveClass(/open/);
  await page.locator('#of-name').fill('WALK_TEST');
  for (const format of ['csv', 'xls', 'xlsx']) {
    await page.locator(`[data-action="format-pick-file"][data-format="${format}"]`).click();
    const downloadPromise = page.waitForEvent('download');
    await page.locator('#of-test-file').click();
    const download = await downloadPromise;
    expect(download.suggestedFilename()).toBe('WALK_TEST_test.' + format);
    const saved = path.join(root, 'test-results', 'walk-test.' + format);
    await download.saveAs(saved);
    if (format === 'csv') {
      const text = fs.readFileSync(saved, 'utf8');
      expect(text).toContain('00001234');
      expect(text).toContain('8471300000');
    } else {
      const book = XLSX.readFile(saved);
      const grid = XLSX.utils.sheet_to_json(book.Sheets[book.SheetNames[0]], { header: 1, raw: false, defval: '' });
      const flat = grid.flat().map(String);
      expect(flat.some(cell => cell.includes('00001234'))).toBe(true);
      expect(flat.some(cell => cell.includes('8471300000'))).toBe(true);
    }
  }
  await page.screenshot({ path: path.join(shots, 'w18-save.png') });
  await page.locator('#of-confirm-save').click();
  await page.reload();
  const stored = await page.evaluate(() => JSON.parse(localStorage.getItem('ld_output_formats_v1') || 'null'));
  expect(stored).toHaveLength(1);
  expect(stored[0].name).toBe('WALK_TEST');
  expect(stored[0].columns.some(column => column.type === 'metier-tarifnr')).toBe(true);
  expect(stored[0].columns.some(column => column.headerAt && column.header === 'Origin' && column.data)).toBe(true);

  const model = page.locator('#of-model');
  const output = page.locator('#of-output');
  await page.locator('#create-output-profile').click();
  await loadBuffer(page, 'walk-wide.csv', [
    Array.from({ length: 16 }, (_, i) => 'H' + i),
    ...Array.from({ length: 24 }, (_, r) => Array.from({ length: 16 }, (_, c) => 'r' + r + 'c' + c)),
  ], 'csv');
  await page.addStyleTag({ content: '.of-sheet td,.of-sheet th{min-width:120px}' });
  await model.evaluate(el => { el.scrollTop = 90; el.scrollLeft = 50; });
  await expect.poll(() => output.evaluate(el => el.scrollTop)).toBe(90);
  await expect.poll(() => output.evaluate(el => el.scrollLeft)).toBe(50);
});
