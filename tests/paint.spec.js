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

function mid(box) {
  return { x: box.x + box.width / 2, y: box.y + Math.min(12, box.height / 2) };
}

async function box(locator) {
  const value = await locator.boundingBox();
  if (!value) throw new Error('no box');
  return value;
}

async function tool(page, name) {
  await page.locator(`#pf-palette [data-tool="${name}"]`).click();
}

async function stroke(page, from, to) {
  await page.mouse.move(from.x, from.y);
  await page.mouse.down();
  if (to) await page.mouse.move(to.x, to.y, { steps: 8 });
  await page.mouse.up();
}

async function paintFile(page, file, shot, tariffLabel) {
  await page.locator('#create-output-profile').click();
  await expect(page.locator('#ph-format')).toHaveClass(/active/);
  await page.setInputFiles('#pf-file', file);
  await expect(page.locator('#pf-editor')).toBeVisible();
  await expect(page.locator('#pf-grid td.hd', { hasText: tariffLabel })).toBeVisible();
  await expect(page.locator('#pf-grid td.dt').first()).toBeVisible();
  await expect(page.locator('#pf-grid', { hasText: 'Shipment' })).toBeVisible();
  await page.locator('#pf-grid td.hd', { hasText: tariffLabel }).click();
  await expect(page.locator('#pType')).toHaveValue('');
  await page.locator('#pf-palette [data-tool="ptr"]').click();
  const startN = (await page.locator('#pf-stxt').innerText()).trim();
  await page.screenshot({ path: path.join(shots, shot + '-detected.png') });

  const header = page.locator('#pf-grid td.hd', { hasText: 'VOC' });
  await tool(page, 'er');
  await stroke(page, mid(await box(header)));
  await expect(page.locator('#pf-grid td.hd', { hasText: 'VOC' })).toHaveCount(0);
  await page.screenshot({ path: path.join(shots, shot + '-erased.png') });

  await tool(page, 'hd');
  const again = page.locator('#pf-grid td', { hasText: /^VOC/ }).first();
  await stroke(page, mid(await box(again)));
  await expect(page.locator('#pf-grid td.hd', { hasText: 'VOC' })).toBeVisible();
  await tool(page, 'dt');
  const under = page.locator('#pf-grid td[data-r="4"][data-c="2"]');
  const under2 = page.locator('#pf-grid td[data-r="6"][data-c="3"]');
  await stroke(page, mid(await box(under)), mid(await box(under2)));
  await page.keyboard.down('Shift');
  await page.mouse.click(mid(await box(page.locator('#pf-grid td[data-r="8"][data-c="4"]'))).x, mid(await box(page.locator('#pf-grid td[data-r="8"][data-c="4"]'))).y);
  await page.keyboard.up('Shift');
  await stroke(page, mid(await box(page.locator('#pf-grid th[data-row="10"]'))));
  await stroke(page, mid(await box(page.locator('#pf-grid th[data-col="5"]'))));
  await page.locator('#pf-undo').click();
  await page.locator('#pf-undo').click();

  const pin = page.locator('#pf-pins .hdl').first();
  await pin.dblclick();
  const handle = page.locator('#pf-grid .hdl.stop').first();
  await handle.scrollIntoViewIfNeeded();
  await expect(handle).toBeVisible();
  await handle.dblclick();
  await expect(page.locator('#pf-pins .hdl').first()).toBeVisible();
  await page.waitForTimeout(600);
  for (let i = 0; i < 12; i++) {
    const text = (await page.locator('#pf-stxt').innerText()).trim();
    if (text === startN) break;
    await page.locator('#pf-undo').click();
  }

  await tool(page, 'ig');
  await page.locator('#pf-status-link').click();
  const loose = page.locator('#pf-grid td.un').first();
  await expect(loose).toBeVisible();
  await stroke(page, mid(await box(loose)));
  await page.locator('#pf-pop button', { hasText: 'Keep as is' }).click();
  await page.screenshot({ path: path.join(shots, shot + '-keep.png') });
  await page.locator('#pf-undo').click();

  for (let i = 0; i < 12 && await page.locator('#pf-status-link').count(); i++) {
    await tool(page, 'ig');
    const cell = page.locator('#pf-grid td.un').first();
    await expect(cell).toBeVisible();
    const row = await cell.getAttribute('data-r');
    const head = page.locator(`#pf-grid th[data-row="${row}"]`);
    const hb = await head.boundingBox();
    const b = hb || await cell.boundingBox();
    await stroke(page, { x: b.x + b.width / 2, y: b.y + Math.min(12, b.height / 2) });
    await page.locator('#pf-pop button', { hasText: 'Remove from output' }).click();
  }
  await expect(page.locator('#pf-save')).toBeDisabled();

  await tool(page, 'ptr');
  await page.locator('#pf-grid td.hd', { hasText: tariffLabel }).click();
  await expect(page.locator('#pType')).toHaveValue('');
  await page.locator('#pType').selectOption('Tariff number');
  await expect(page.locator('#pDigits')).toHaveValue('8');
  await page.locator('#pDigits').fill('11');
  await page.locator('#pDigits').press('Tab');
  await expect(page.locator('#pZeros')).toBeChecked();
  await page.locator('#pType').selectOption('Other');
  await expect(page.locator('#pf-save')).toBeDisabled();
  await page.locator('#pType').selectOption('Tariff number');
  await page.locator('#pDigits').fill('11');
  await page.locator('#pDigits').press('Tab');
  await expect(page.locator('#pf-save')).toBeEnabled();
  await page.screenshot({ path: path.join(shots, shot + '-ready.png') });

  const downloadPromise = page.waitForEvent('download');
  await page.locator('#pf-down').click();
  const download = await downloadPromise;
  const saved = path.join(root, 'test-results', shot + '-test.xlsx');
  await download.saveAs(saved);
  const book = XLSX.readFile(saved);
  const grid = XLSX.utils.sheet_to_json(book.Sheets[book.SheetNames[0]], { header: 1, raw: false, defval: '' });
  const flat = grid.flat().map(String);
  expect(flat.includes('00017049041') || flat.includes('00007122000')).toBe(true);

  const profileDownload = page.waitForEvent('download');
  await page.locator('#pf-save').click();
  await page.locator('#pf-name').fill(shot.toUpperCase());
  await page.locator('#pf-dlg-ok').click();
  const profileFile = await profileDownload;
  expect(profileFile.suggestedFilename()).toBe(shot.toUpperCase() + '.ucprofile.json');
  await expect(page.locator('#pf-dlg')).toBeHidden();
  const stored = await page.evaluate(() => localStorage.getItem('ld_output_formats_v1'));
  expect(stored).toBe(null);
}

test('paint the real xlsx template with the mouse', async ({ page }) => {
  test.setTimeout(180000);
  fs.mkdirSync(shots, { recursive: true });
  await useLocalLibraries(page);
  await page.goto('/');
  await page.evaluate(() => localStorage.clear());
  await page.reload();
  await paintFile(page, path.join(root, 'tests/fixtures/post-livraison.xlsx'), 'paint-xlsx', 'Customs Code CH');
});

test('two headers can share a type and the panel metadata reloads', async ({ page }) => {
  test.setTimeout(90000);
  fs.mkdirSync(shots, { recursive: true });
  await useLocalLibraries(page);
  await page.goto('/');
  await page.evaluate(() => localStorage.clear());
  await page.reload();
  await page.locator('#create-output-profile').click();
  await page.setInputFiles('#pf-file', path.join(root, 'tests/fixtures/post-livraison.xlsx'));
  await page.locator('#pf-grid td.hd', { hasText: 'Customs Code CH' }).click();
  await expect(page.locator('#pType')).toHaveValue('');
  await page.locator('#pType').selectOption('Tariff number');
  const header = page.locator('#pf-grid td.hd', { hasText: /Gross\s*Weight/ }).last();
  await header.click();
  await expect(page.locator('#pType')).toHaveValue('');
  await page.screenshot({ path: path.join(shots, 'meta-before.png') });
  await page.locator('#pf-grid td.hd', { hasText: 'Gross Unit weight' }).click();
  await page.locator('#pType').selectOption('Gross weight');
  await header.click();
  await page.locator('#pType').selectOption('Gross weight');
  await page.locator('#pDec').fill('3');
  await page.locator('#pf-more').locator('summary').click();
  await page.locator('#pEmpty').selectOption('default');
  await page.locator('#pEmptyValue').fill('0');
  await page.locator('#pGroup').selectOption('sum');
  await page.locator('[data-map="from"]').first().fill('yes');
  await page.locator('[data-map="to"]').first().fill('1');
  await page.screenshot({ path: path.join(shots, 'meta-after.png') });
  for (let i = 0; i < 4 && await page.locator('#pf-status-link').count(); i++) {
    await page.locator('#pf-status-link').click();
    const cell = page.locator('#pf-grid td.un').first();
    const row = await cell.getAttribute('data-r');
    await page.locator('#pf-palette [data-tool="ig"]').click();
    const th = await page.locator(`#pf-grid th[data-row="${row}"]`).boundingBox();
    await page.mouse.click(th.x + th.width / 2, th.y + 8);
    await page.locator('#pf-pop button', { hasText: 'Remove from output' }).click();
  }
  await expect(page.locator('#pf-save')).toBeEnabled();
  const downloadPromise = page.waitForEvent('download');
  await page.locator('#pf-save').click();
  await page.locator('#pf-name').fill('META');
  await page.locator('#pf-dlg-ok').click();
  const download = await downloadPromise;
  const savedFile = path.join(root, 'test-results', 'META.ucprofile.json');
  await download.saveAs(savedFile);
  expect(await page.evaluate(() => localStorage.getItem('ld_output_formats_v1'))).toBe(null);
  await page.reload();
  await page.locator('#create-output-profile').click();
  await page.setInputFiles('#pf-file', path.join(root, 'tests/fixtures/post-livraison.xlsx'));
  await expect(page.locator('#pf-profile-title')).toHaveText('New profile');
  await page.locator('#pf-other').click();
  const chooserPromise = page.waitForEvent('filechooser');
  await page.locator('#pf-open').click();
  const chooser = await chooserPromise;
  await chooser.setFiles(savedFile);
  await page.locator('#pf-grid td.hd', { hasText: /Gross\s*Weight/ }).last().click();
  await expect(page.locator('#pType')).toHaveValue('Gross weight');
  await expect(page.locator('#pDec')).toHaveValue('3');
  await page.locator('#pf-more').locator('summary').click();
  await expect(page.locator('#pEmptyValue')).toHaveValue('0');
  await expect(page.locator('#pGroup')).toHaveValue('sum');
  const packed = JSON.parse(fs.readFileSync(savedFile, 'utf8'));
  const col = packed.columns.find(item => item.header === 'Gross Weight');
  expect(col.type).toBe('metier-gross-weight');
  expect(col.options.paint.decimals).toBe(3);
  expect(col.options.paint.emptyValue).toBe('0');
  expect(col.options.paint.group).toBe('sum');
  expect(col.options.paint.map[0].to).toBe('1');
  expect(packed.columns.filter(item => item.type === 'metier-gross-weight').length).toBeGreaterThan(1);
});

test('paint the real csv template with the mouse', async ({ page }) => {
  test.setTimeout(180000);
  fs.mkdirSync(shots, { recursive: true });
  await useLocalLibraries(page);
  await page.goto('/');
  await paintFile(page, path.join(root, 'tests/fixtures/post-livraison.csv'), 'paint-csv', 'Customes code CH');
});

test('partial profile generates a full test workbook from a real xlsx', async ({ page }) => {
  test.setTimeout(90000);
  fs.mkdirSync(shots, { recursive: true });
  await useLocalLibraries(page);
  await page.goto('/');
  await page.evaluate(() => localStorage.clear());
  await page.reload();
  await page.locator('#create-output-profile').click();
  await page.setInputFiles('#pf-file', path.join(root, 'tests/fixtures/paint-partial.xlsx'));
  await expect(page.locator('#pf-editor')).toBeVisible();
  await expect(page.locator('#pf-grid td.hd', { hasText: 'HS8' })).toBeVisible();
  await page.screenshot({ path: path.join(shots, 'partial-before.png') });

  await page.locator('#pf-grid td.hd', { hasText: 'HS8' }).click();
  await page.locator('#pType').selectOption('Tariff number');
  await page.locator('#pDigits').fill('12');
  await page.locator('#pDigits').press('Tab');
  await expect(page.locator('#pZeros')).toBeChecked();

  await page.locator('#pf-grid td.hd', { hasText: 'HS11' }).click();
  await page.locator('#pType').selectOption('Tariff number');
  await page.locator('#pDigits').fill('11');
  await page.locator('#pDigits').press('Tab');

  await page.locator('#pf-grid td.hd', { hasText: 'Amount' }).click();
  await page.locator('#pType').selectOption('Value');
  await expect(page.locator('#pFormat')).toHaveValue('number');
  await page.locator('#pDec').fill('2');
  await page.locator('#pDec').press('Tab');

  await page.locator('#pf-grid td.hd', { hasText: 'Invoice date' }).click();
  await page.locator('#pType').selectOption('Invoice date');
  await expect(page.locator('#pFormat')).toHaveValue('date');
  const formats = await page.locator('#pDate option').allTextContents();
  expect(formats.slice(0, 3)).toEqual(['DD.MM.YYYY', 'YYYY-MM-DD', 'DD/MM/YYYY']);
  expect(formats).toContain('MM/DD/YYYY');
  await page.locator('#pDate').selectOption('MM/DD/YYYY');
  await page.screenshot({ path: path.join(shots, 'partial-configured.png') });

  await page.locator('#pf-grid td.hd', { hasText: 'Origin' }).click();
  await expect(page.locator('#pType')).toHaveValue('');
  await page.locator('#pf-grid td.hd', { hasText: 'Note' }).click();
  await expect(page.locator('#pType')).toHaveValue('');
  await expect(page.locator('#pf-down')).toBeEnabled();
  await expect(page.locator('#pf-down')).toHaveText('Generate test output');
  await page.screenshot({ path: path.join(shots, 'partial-ready.png') });

  const downloadPromise = page.waitForEvent('download');
  await page.locator('#pf-down').click();
  const download = await downloadPromise;
  const saved = path.join(root, 'test-results', 'partial-test.xlsx');
  await download.saveAs(saved);

  const book = XLSX.readFile(saved, { cellText: true, cellDates: false });
  const sheet = book.Sheets[book.SheetNames[0]];
  const grid = XLSX.utils.sheet_to_json(sheet, { header: 1, raw: false, defval: '' });
  expect(grid.length).toBe(4);
  expect(grid[0].map(String)).toEqual(['HS8', 'HS11', 'Amount', 'Invoice date', 'Origin', 'Note']);
  expect(grid[1].map(String)).toEqual(['000000001234', '00000000012', '1.24', '06/15/2024', 'CN', 'keep-me']);
  expect(grid[2].map(String)).toEqual(['123456789012', '1234567890123', '12.50', '06/15/2024', 'DE', 'also-keep']);
  expect(grid[3].map(String)).toEqual(['000000000099', '00084713000', '0.10', '12/01/2024', 'FR', 'last-row']);
  expect(sheet.A2.t).toBe('s');
  expect(sheet.B2.t).toBe('s');
  expect(String(sheet.A2.v)).toBe('000000001234');
  expect(String(sheet.A3.v)).toBe('123456789012');
  await page.screenshot({ path: path.join(shots, 'partial-after.png') });
});

async function downloadGrid(page, name) {
  const downloadPromise = page.waitForEvent('download');
  await page.locator('#pf-down').click();
  const download = await downloadPromise;
  const saved = path.join(root, 'test-results', name);
  await download.saveAs(saved);
  const book = XLSX.readFile(saved, { cellText: true, cellDates: false });
  return XLSX.utils.sheet_to_json(book.Sheets[book.SheetNames[0]], { header: 1, raw: false, defval: '' });
}

test('feedback fixes: mixed dates, arrows, mapping, empty cells, loaded profile', async ({ page }) => {
  test.setTimeout(120000);
  fs.mkdirSync(shots, { recursive: true });
  await useLocalLibraries(page);
  await page.goto('/');
  await page.evaluate(() => localStorage.clear());
  await page.reload();
  await page.locator('#create-output-profile').click();
  await page.setInputFiles('#pf-file', path.join(root, 'tests/fixtures/paint-feedback.xlsx'));
  await expect(page.locator('#pf-editor')).toBeVisible();
  await expect(page.locator('#pf-profile-title')).toHaveText('New profile');
  await page.screenshot({ path: path.join(shots, 'feedback-before.png') });

  const headers = page.locator('#pf-grid td.hd');
  await expect(headers).toHaveCount(6);
  await expect(page.locator('#pf-pins .hdl.rel')).toHaveCount(1);
  await page.screenshot({ path: path.join(shots, 'feedback-arrows.png') });

  await page.locator('#pf-grid td.hd', { hasText: 'Tariff' }).click();
  await page.locator('#pType').selectOption('Tariff number');
  await expect(page.locator('#pEmpty')).toBeVisible();
  await page.locator('#pDigits').fill('8');
  await page.locator('#pDigits').press('Tab');

  await page.locator('#pf-grid td.hd', { hasText: 'Invoice date' }).click();
  await page.locator('#pType').selectOption('Invoice date');
  await expect(page.locator('#pEmpty')).toBeVisible();
  await page.locator('#pDate').selectOption('MM/DD/YYYY');

  let grid = await downloadGrid(page, 'feedback-dates.xlsx');
  expect(grid.map(row => String(row[1]))).toEqual([
    'Invoice date', '12/24/2026', '12/24/2026', '12/24/2026', '12/24/2026', '12/24/2026', 'not-a-date',
  ]);
  await page.locator('#pDate').selectOption('YYYYMMDD');
  grid = await downloadGrid(page, 'feedback-dates-ymd.xlsx');
  expect(String(grid[1][1])).toBe('20261224');
  expect(String(grid[2][1])).toBe('20261224');
  expect(String(grid[6][1])).toBe('not-a-date');
  await page.screenshot({ path: path.join(shots, 'feedback-dates.png') });

  await page.locator('#pf-grid td.hd', { hasText: 'Origin' }).click();
  await page.locator('#pType').selectOption('Country of origin');
  await expect(page.locator('#pEmpty')).toBeVisible();
  await page.locator('#pf-more').locator('summary').click();
  await expect(page.locator('[data-map="from"]')).toHaveCount(1);
  await page.locator('[data-map="from"]').nth(0).fill('FR');
  await page.locator('[data-map="to"]').nth(0).fill('France');
  await expect(page.locator('[data-map="from"]')).toHaveCount(2);
  await page.locator('[data-map="from"]').nth(1).fill('DE');
  await page.locator('[data-map="to"]').nth(1).fill('Germany');
  await expect(page.locator('[data-map="from"]')).toHaveCount(3);
  await page.locator('[data-map="from"]').nth(2).fill('CH');
  await page.locator('[data-map="to"]').nth(2).fill('Switzerland');
  await expect(page.locator('[data-map="from"]')).toHaveCount(4);
  await page.screenshot({ path: path.join(shots, 'feedback-mapping.png') });

  await page.locator('#pf-grid td.hd', { hasText: 'Goods' }).click();
  await page.locator('#pType').selectOption('Goods description');
  await expect(page.locator('#pEmpty')).toBeVisible();
  await page.locator('#pEmpty').selectOption('default');
  await page.locator('#pEmptyValue').fill('N/A');

  await page.locator('#pf-grid td.hd', { hasText: 'Amount' }).click();
  await page.locator('#pType').selectOption('Value');
  await expect(page.locator('#pEmpty')).toBeVisible();
  await page.locator('#pEmpty').selectOption('autonumber');

  await page.locator('#pf-grid td.hd', { hasText: 'Note' }).click();
  await page.locator('#pType').selectOption('Other');
  await expect(page.locator('#pEmpty')).toBeVisible();
  await page.locator('#pEmpty').selectOption('default');
  await page.locator('#pEmptyValue').fill('none');

  grid = await downloadGrid(page, 'feedback-empty-map.xlsx');
  expect(String(grid[1][3])).toBe('FRANCE');
  expect(String(grid[2][3])).toBe('GERMANY');
  expect(String(grid[3][3])).toBe('SWITZERLAND');
  expect(String(grid[2][2])).toBe('N/A');
  expect(String(grid[1][4])).toBe('12.50');
  expect(String(grid[2][5])).toBe('none');
  await page.screenshot({ path: path.join(shots, 'feedback-empty.png') });

  const downloadPromise = page.waitForEvent('download');
  await page.locator('#pf-save').click();
  await expect(page.locator('#pf-dlg-now')).toContainText('This profile');
  await expect(page.locator('#pf-dlg-now')).toContainText('Tariff');
  await page.screenshot({ path: path.join(shots, 'feedback-save.png') });
  await page.locator('#pf-name').fill('FEEDBACK');
  await page.locator('#pf-dlg-ok').click();
  const download = await downloadPromise;
  const savedFile = path.join(root, 'test-results', 'FEEDBACK.ucprofile.json');
  await download.saveAs(savedFile);
  await expect(page.locator('#pf-profile-title')).toHaveText('Loaded profile: FEEDBACK');
  expect(await page.evaluate(() => localStorage.getItem('ld_output_formats_v1'))).toBe(null);

  await page.reload();
  await page.locator('#create-output-profile').click();
  await page.setInputFiles('#pf-file', path.join(root, 'tests/fixtures/paint-feedback.xlsx'));
  await expect(page.locator('#pf-profile-title')).toHaveText('New profile');
  await page.locator('#pf-other').click();
  const chooserPromise = page.waitForEvent('filechooser');
  await page.locator('#pf-open').click();
  const chooser = await chooserPromise;
  await chooser.setFiles(savedFile);
  await expect(page.locator('#pf-profile-title')).toHaveText('Loaded profile: FEEDBACK');
  await page.screenshot({ path: path.join(shots, 'feedback-reload.png') });
  await page.locator('#pf-grid td.hd', { hasText: 'Tariff' }).click();
  await expect(page.locator('#pType')).toHaveValue('Tariff number');
  await page.locator('#pf-save').click();
  await expect(page.locator('#pf-dlg-now')).toContainText('Invoice date');
  await expect(page.locator('#pf-dlg-now')).toContainText('Tariff number');
  await page.screenshot({ path: path.join(shots, 'feedback-save-again.png') });
});

test('save a profile file, open it, save again, reject a broken file', async ({ page }) => {
  test.setTimeout(120000);
  fs.mkdirSync(shots, { recursive: true });
  await useLocalLibraries(page);
  await page.goto('/');
  await page.evaluate(() => localStorage.clear());
  await page.reload();
  await page.locator('#create-output-profile').click();
  await expect(page.locator('#pf-open')).toBeVisible();
  await expect(page.locator('#pf-saved')).toHaveCount(0);
  await expect(page.getByText('Saved in this browser')).toHaveCount(0);
  await page.screenshot({ path: path.join(shots, 'open-landing-before.png') });

  await page.setInputFiles('#pf-file', path.join(root, 'tests/fixtures/paint-feedback.xlsx'));
  await expect(page.locator('#pf-editor')).toBeVisible();
  await page.locator('#pf-grid td.hd', { hasText: 'Tariff' }).click();
  await page.locator('#pType').selectOption('Tariff number');
  await page.locator('#pDigits').fill('11');
  await page.locator('#pDigits').press('Tab');
  await page.locator('#pf-grid td.hd', { hasText: 'Invoice date' }).click();
  await page.locator('#pType').selectOption('Invoice date');
  await page.locator('#pDate').selectOption('MM/DD/YYYY');
  await page.locator('#pf-grid td.hd', { hasText: 'Origin' }).click();
  await page.locator('#pType').selectOption('Country of origin');
  await page.locator('#pf-more').locator('summary').click();
  await page.locator('[data-map="from"]').first().fill('FR');
  await page.locator('[data-map="to"]').first().fill('France');
  await page.locator('#pf-grid td.hd', { hasText: 'Goods' }).click();
  await page.locator('#pType').selectOption('Goods description');
  await page.locator('#pf-grid td.hd', { hasText: 'Amount' }).click();
  await page.locator('#pType').selectOption('Value');
  await page.locator('#pf-grid td.hd', { hasText: 'Note' }).click();
  await page.locator('#pType').selectOption('Other');
  await expect(page.locator('#pf-save')).toBeEnabled();
  await page.screenshot({ path: path.join(shots, 'open-painted.png') });

  const downloadPromise = page.waitForEvent('download');
  await page.locator('#pf-save').click();
  await page.locator('#pf-name').fill('OPENME');
  await page.locator('#pf-dlg-ok').click();
  const download = await downloadPromise;
  expect(download.suggestedFilename()).toBe('OPENME.ucprofile.json');
  const savedFile = path.join(root, 'test-results', 'OPENME.ucprofile.json');
  await download.saveAs(savedFile);
  const packed = JSON.parse(fs.readFileSync(savedFile, 'utf8'));
  expect(packed.name).toBe('OPENME');
  expect(packed.layout.cells.length).toBeGreaterThan(0);
  expect(packed.layout.R).toBeGreaterThan(0);
  expect(packed.layout.C).toBeGreaterThan(0);
  expect(await page.evaluate(() => localStorage.getItem('ld_output_formats_v1'))).toBe(null);
  await expect(page.locator('#pf-profile-title')).toHaveText('Loaded profile: OPENME');
  await page.screenshot({ path: path.join(shots, 'open-saved.png') });

  await page.reload();
  await page.locator('#create-output-profile').click();
  await expect(page.locator('#pf-saved')).toHaveCount(0);
  await expect(page.getByText('Saved in this browser')).toHaveCount(0);
  await page.screenshot({ path: path.join(shots, 'open-landing-after-reload.png') });
  const chooserPromise = page.waitForEvent('filechooser');
  await page.locator('#pf-open').click();
  const chooser = await chooserPromise;
  await chooser.setFiles(savedFile);
  await expect(page.locator('#pf-editor')).toBeVisible();
  await expect(page.locator('#pf-profile-title')).toHaveText('Loaded profile: OPENME');
  await expect(page.locator('#pf-grid td.hd', { hasText: 'Tariff' })).toBeVisible();
  await expect(page.locator('#pf-grid')).toContainText('24/12/2026');
  await page.locator('#pf-grid td.hd', { hasText: 'Tariff' }).click();
  await expect(page.locator('#pType')).toHaveValue('Tariff number');
  await expect(page.locator('#pDigits')).toHaveValue('11');
  await page.locator('#pf-grid td.hd', { hasText: 'Invoice date' }).click();
  await expect(page.locator('#pDate')).toHaveValue('MM/DD/YYYY');
  await page.locator('#pf-grid td.hd', { hasText: 'Origin' }).click();
  await page.locator('#pf-more').locator('summary').click();
  await expect(page.locator('[data-map="to"]').first()).toHaveValue('France');
  await page.screenshot({ path: path.join(shots, 'open-from-file.png') });

  await page.locator('#pEmpty').selectOption('default');
  await page.locator('#pEmptyValue').fill('XX');
  const downloadAgain = page.waitForEvent('download');
  await page.locator('#pf-save').click();
  await page.locator('#pf-dlg-ok').click();
  const updated = await downloadAgain;
  const updatedFile = path.join(root, 'test-results', 'OPENME-updated.ucprofile.json');
  await updated.saveAs(updatedFile);
  expect(await page.evaluate(() => localStorage.getItem('ld_output_formats_v1'))).toBe(null);
  await expect(page.locator('#pf-profile-title')).toHaveText('Loaded profile: OPENME');
  await page.screenshot({ path: path.join(shots, 'open-saved-again.png') });

  await page.reload();
  await page.locator('#create-output-profile').click();
  const againPromise = page.waitForEvent('filechooser');
  await page.locator('#pf-open').click();
  const againChooser = await againPromise;
  await againChooser.setFiles(updatedFile);
  await expect(page.locator('#pf-profile-title')).toHaveText('Loaded profile: OPENME');
  await page.locator('#pf-grid td.hd', { hasText: 'Origin' }).click();
  await expect(page.locator('#pEmptyValue')).toHaveValue('XX');
  if (!(await page.locator('#pf-more').evaluate(el => el.open))) {
    await page.locator('#pf-more').locator('summary').click();
  }
  await expect(page.locator('[data-map="to"]').first()).toHaveValue('France');
  await page.screenshot({ path: path.join(shots, 'open-updated-file.png') });

  await page.locator('#pf-other').click();
  const broken = path.join(root, 'test-results', 'broken.ucprofile.json');
  fs.writeFileSync(broken, '{');
  const brokenChooserPromise = page.waitForEvent('filechooser');
  await page.locator('#pf-open').click();
  const brokenChooser = await brokenChooserPromise;
  await brokenChooser.setFiles(broken);
  await expect(page.locator('#pf-open-err')).toHaveText('This file is not valid JSON.');
  await expect(page.locator('#pf-landing')).toBeVisible();
  await expect(page.locator('#pf-editor')).toBeHidden();
  expect(await page.evaluate(() => localStorage.getItem('ld_output_formats_v1'))).toBe(null);
  await page.screenshot({ path: path.join(shots, 'open-broken.png') });

  await page.setInputFiles('#pf-file', path.join(root, 'tests/fixtures/paint-feedback.xlsx'));
  await expect(page.locator('#pf-profile-title')).toHaveText('New profile');
  await page.locator('#pf-grid td.hd', { hasText: 'Tariff' }).click();
  await expect(page.locator('#pType')).toHaveValue('');
  await page.screenshot({ path: path.join(shots, 'open-drop-starts-new.png') });
});

test('profile format, consolidation, and a side-by-side cell survive save and open', async ({ page }) => {
  test.setTimeout(120000);
  fs.mkdirSync(shots, { recursive: true });
  const errors = [];
  page.on('pageerror', err => errors.push(String(err)));
  page.on('console', msg => {
    if (msg.type() !== 'error') return;
    const text = msg.text();
    if (/Failed to load resource: net::ERR_FAILED/.test(text)) return;
    errors.push(text);
  });
  await useLocalLibraries(page);
  await page.goto('/');
  await page.evaluate(() => localStorage.clear());
  await page.reload();
  await page.locator('#create-output-profile').click();
  await page.screenshot({ path: path.join(shots, 'engine-landing-before.png') });
  await page.setInputFiles('#pf-file', path.join(root, 'tests/fixtures/side-cell.xlsx'));
  await expect(page.locator('#pf-editor')).toBeVisible();
  await expect(page.locator('#pf-grid td', { hasText: 'Kundenreferenz:' })).toBeVisible();
  await page.screenshot({ path: path.join(shots, 'engine-before-paint.png') });

  const headerCell = page.locator('#pf-grid td[data-r="2"][data-c="1"]');
  if (!(await headerCell.evaluate(el => el.classList.contains('hd')))) {
    await tool(page, 'hd');
    await stroke(page, mid(await box(headerCell)));
  }
  await expect(headerCell).toHaveClass(/hd/);
  await headerCell.click();
  await expect(page.locator('#pType')).toBeVisible();
  await page.locator('#pType').selectOption('Internal reference');
  await page.locator('input[name="src"][value="ask"]').check();
  await expect(page.locator('#pf-grid td[data-r="2"][data-c="1"] .hdl.assign')).toBeVisible();
  const dataCell = page.locator('#pf-grid td[data-r="2"][data-c="2"]');
  await page.locator('#pf-grid td[data-r="0"][data-c="0"]').click();
  await expect(page.locator('#pf-panel')).toBeHidden();
  await expect(dataCell).not.toHaveClass(/dt/);
  await headerCell.click();
  await expect(page.locator('#pf-grid td[data-r="2"][data-c="1"] .hdl.assign')).toBeVisible();
  await stroke(page, mid(await box(page.locator('#pf-grid td[data-r="2"][data-c="1"] .hdl.assign'))), mid(await box(dataCell)));
  await expect(dataCell).toHaveClass(/pv-assign/);
  await expect(page.locator('#pf-assign-pop')).toBeVisible();
  await expect(page.locator('#pf-assign-arrow')).toBeVisible();
  await expect(page.locator('#pf-assign-title')).toHaveText('Assign to Kundenreferenz:');
  await page.screenshot({ path: path.join(shots, 'engine-assign-preview.png') });
  await page.locator('#pf-assign-pop button[data-assign="cancel"]').click();
  await expect(page.locator('#pf-assign-pop')).toBeHidden();
  await expect(page.locator('#pf-assign-arrow')).toBeHidden();
  await expect(dataCell).not.toHaveClass(/dt/);
  await headerCell.click();
  await page.locator('#pf-grid td[data-r="2"][data-c="1"] .hdl.assign').click();
  await dataCell.click();
  await expect(page.locator('#pf-assign-pop')).toBeVisible();
  await page.locator('#pf-assign-pop button[data-assign="stop"]').click();
  await expect(page.locator('#pf-assign-arrow')).toBeHidden();
  await expect(dataCell).toHaveClass(/dt/);
  await headerCell.click();
  await expect(dataCell).toHaveClass(/link-dt/);
  await expect(page.locator('#pf-grid .hdl.stop').first()).toBeVisible();
  await expect(page.locator('#pf-grid .hdl.stop').first()).toHaveAttribute('title', 'Data must stop here');

  await page.locator('#pf-cons-light').check();
  await expect(page.locator('#pf-cons-wait')).toHaveText('Set a type on every header first.');
  await expect(page.locator('#pf-cons-keys [data-cons-key="A5"]')).toHaveCount(0);
  await page.locator('#pf-cons-off').check();

  await page.locator('#pf-palette [data-tool="ptr"]').click();
  await page.locator('#pf-grid td.hd', { hasText: 'Tariff' }).click();
  await page.locator('#pType').selectOption('Tariff number');
  await page.locator('#pf-grid td.hd', { hasText: 'Origin' }).click();
  await page.locator('#pType').selectOption('Country of origin');
  await page.locator('#pf-grid td.hd', { hasText: 'Goods' }).click();
  await page.locator('#pType').selectOption('Goods description');
  await page.locator('#pf-more').locator('summary').click();
  await page.locator('#pGroup').selectOption('join');
  await page.locator('#pf-grid td.hd', { hasText: 'Value' }).click();
  await page.locator('#pType').selectOption('Value');
  await page.locator('#pf-grid td.hd', { hasText: 'Invoice date' }).click();
  await page.locator('#pType').selectOption('Invoice date');
  await page.locator('#pf-grid td.hd', { hasText: 'Note' }).click();
  await page.locator('#pType').selectOption('Other');

  await page.locator('#pf-out-csv').check();
  await expect(page.locator('#pf-csv-opts')).toBeVisible();
  await page.locator('#pf-sep-comma').check();
  await page.locator('#pf-enc-utf8').check();
  await page.locator('#pf-out-xlsx').check();
  await expect(page.locator('#pf-csv-opts')).toBeHidden();
  await page.locator('#pf-out-csv').check();
  await page.locator('#pf-sep-semi').check();
  await page.locator('#pf-enc-1252').check();

  await page.locator('#pf-cons-light').check();
  await expect(page.locator('#pf-cons-hint')).toHaveText('More positions, full description.');
  await expect(page.locator('#pf-maxchars')).toBeVisible();
  await page.locator('#pf-maxchars').fill('40');
  await page.locator('#pf-maxchars').press('Tab');
  const tariffKey = page.locator('#pf-cons-keys [data-cons-add="A5"]');
  const originKey = page.locator('#pf-cons-keys [data-cons-add="B5"]');
  if (await tariffKey.count()) await tariffKey.click();
  if (await originKey.count()) await originKey.click();
  await expect(page.locator('#pf-cons-keys .cascade .chip')).toHaveCount(2);
  await page.locator('#pf-cons-full').check();
  await expect(page.locator('#pf-cons-hint')).toHaveText('Less positions, description joined in one cell.');
  await expect(page.locator('#pf-max-wrap')).toBeHidden();
  await page.locator('#pf-cons-light').check();
  await expect(page.locator('#pf-cons-keys .ord').first()).toHaveText('1');
  await expect(page.locator('#pf-maxchars')).toHaveValue('40');
  await page.screenshot({ path: path.join(shots, 'engine-configured.png') });

  await expect(page.locator('#pf-save')).toBeEnabled();
  const downloadPromise = page.waitForEvent('download');
  await page.locator('#pf-save').click();
  await page.locator('#pf-name').fill('SIDEBY');
  await page.locator('#pf-dlg-ok').click();
  const download = await downloadPromise;
  expect(download.suggestedFilename()).toBe('SIDEBY.ucprofile.json');
  const savedFile = path.join(root, 'test-results', 'SIDEBY.ucprofile.json');
  await download.saveAs(savedFile);
  const packed = JSON.parse(fs.readFileSync(savedFile, 'utf8'));
  expect(packed.format).toBe('csv');
  expect(packed.csvSeparator).toBe(';');
  expect(packed.encoding).toBe('windows-1252');
  expect(packed.consolidation.mode).toBe('light');
  expect(packed.consolidation.maxChars).toBe(40);
  expect(packed.consolidation.keys).toEqual(expect.arrayContaining(['A5', 'B5']));
  const ref = packed.columns.find(c => c.header === 'Kundenreferenz:');
  expect(ref.headerRow).toBe(3);
  expect(ref.headerCol).toBe('B');
  expect(ref.col).toBe('C');
  expect(ref.dataStartRow).toBe(3);
  expect(ref.dataEndRow).toBe(3);
  expect(ref.source.kind).toBe('ask');
  expect(await page.evaluate(() => localStorage.getItem('ld_output_formats_v1'))).toBe(null);
  await page.screenshot({ path: path.join(shots, 'engine-saved.png') });

  await page.reload();
  await page.locator('#create-output-profile').click();
  const chooserPromise = page.waitForEvent('filechooser');
  await page.locator('#pf-open').click();
  const chooser = await chooserPromise;
  await chooser.setFiles(savedFile);
  await expect(page.locator('#pf-profile-title')).toHaveText('Loaded profile: SIDEBY');
  await expect(page.locator('#pf-out-csv')).toBeChecked();
  await expect(page.locator('#pf-csv-opts')).toBeVisible();
  await expect(page.locator('#pf-sep-semi')).toBeChecked();
  await expect(page.locator('#pf-enc-1252')).toBeChecked();
  await expect(page.locator('#pf-cons-light')).toBeChecked();
  await expect(page.locator('#pf-maxchars')).toHaveValue('40');
  await expect(page.locator('#pf-cons-keys .cascade [data-cons-key="A5"]')).toBeVisible();
  await expect(page.locator('#pf-cons-keys .cascade [data-cons-key="B5"]')).toBeVisible();
  await expect(page.locator('#pf-cons-hint')).toHaveText('More positions, full description.');
  await expect(page.locator('#pf-grid td[data-r="2"][data-c="1"]')).toHaveClass(/hd/);
  await expect(page.locator('#pf-grid td[data-r="2"][data-c="2"]')).toHaveClass(/dt/);
  await expect(page.locator('#pf-grid .hdl.stop').first()).toHaveAttribute('title', 'Data must stop here');
  await expect(page.locator('#pf-pins .hdl.rel').first()).toHaveAttribute('title', 'Unlimited');
  await page.locator('#pf-grid td[data-r="2"][data-c="1"]').click();
  await expect(page.locator('#pType')).toHaveValue('Internal reference');
  await expect(page.locator('input[name="src"][value="ask"]')).toBeChecked();
  await page.screenshot({ path: path.join(shots, 'engine-reopened.png') });
  expect(errors, errors.join('\n')).toEqual([]);
});

async function openSideCell(page) {
  await useLocalLibraries(page);
  await page.goto('/');
  await page.evaluate(() => localStorage.clear());
  await page.reload();
  await page.locator('#create-output-profile').click();
  await page.setInputFiles('#pf-file', path.join(root, 'tests/fixtures/side-cell.xlsx'));
  await expect(page.locator('#pf-editor')).toBeVisible();
  const headerCell = page.locator('#pf-grid td[data-r="2"][data-c="1"]');
  if (!(await headerCell.evaluate(el => el.classList.contains('hd')))) {
    await tool(page, 'hd');
    await stroke(page, mid(await box(headerCell)));
  }
  await headerCell.click();
  await expect(page.locator('#pf-grid td[data-r="2"][data-c="1"] .hdl.assign')).toBeVisible();
  await expect(page.locator('#pf-grid td[data-r="2"][data-c="1"] .hdl.assign svg circle')).toHaveCount(1);
  return headerCell;
}

async function highlightedCells(page) {
  return page.locator('#pf-grid td.pv-assign').evaluateAll(tds =>
    tds.map(td => td.dataset.r + ':' + td.dataset.c).sort()
  );
}

async function cellsOwnedBy(page, r, c) {
  return page.evaluate(({ r, c }) => {
    const state = window.pfPaint.state();
    const header = state.headers.find(h => h.r === r && h.c === c);
    const owned = [];
    for (const block of state.blocks) {
      if (block.kind !== 'dt') continue;
      for (let row = block.r1; row <= block.r2; row++) {
        for (let col = block.c1; col <= block.c2; col++) {
          if (block.links[col] === header.id) owned.push(row + ':' + col);
        }
      }
    }
    return owned.sort();
  }, { r, c });
}

test('assign arrow highlights the zone and assigns every highlighted cell', async ({ page }) => {
  test.setTimeout(120000);
  fs.mkdirSync(shots, { recursive: true });
  const errors = [];
  page.on('pageerror', err => errors.push(String(err)));
  page.on('console', msg => {
    if (msg.type() !== 'error') return;
    const text = msg.text();
    if (/Failed to load resource: net::ERR_FAILED/.test(text)) return;
    errors.push(text);
  });

  const headerCell = await openSideCell(page);
  const handle = page.locator('#pf-grid td[data-r="2"][data-c="1"] .hdl.assign');
  const beforeBlocks = await page.evaluate(() => window.pfPaint.state().blocks.length);
  const handleBox = await box(handle);
  await page.mouse.move(handleBox.x + handleBox.width / 2, handleBox.y + handleBox.height / 2);
  await page.mouse.down();
  expect(await page.evaluate(() => window.pfPaint.state().blocks.length)).toBe(beforeBlocks);
  await page.mouse.up();
  await page.keyboard.press('Escape');

  await headerCell.click();
  const downRight = page.locator('#pf-grid td[data-r="3"][data-c="2"]');
  await stroke(page, mid(await box(page.locator('#pf-grid td[data-r="2"][data-c="1"] .hdl.assign'))), mid(await box(downRight)));
  await expect(page.locator('#pf-assign-arrow')).toBeVisible();
  await expect(page.locator('#pf-assign-pop')).toBeVisible();
  expect(await highlightedCells(page)).toEqual(['2:2', '3:1', '3:2']);
  await expect(page.locator('#pf-grid td[data-r="2"][data-c="1"]')).not.toHaveClass(/pv-assign/);
  await page.screenshot({ path: path.join(shots, 'engine-zone-arrow.png') });
  await page.locator('#pf-assign-pop button[data-assign="stop"]').click();
  expect(await cellsOwnedBy(page, 2, 1)).toEqual(['2:2', '3:1', '3:2']);
  await expect(page.locator('#pf-grid td[data-r="2"][data-c="2"]')).toHaveClass(/dt/);
  await expect(page.locator('#pf-grid td[data-r="3"][data-c="1"]')).toHaveClass(/dt/);
  await expect(page.locator('#pf-grid td[data-r="3"][data-c="2"]')).toHaveClass(/dt/);

  await headerCell.click();
  await expect(page.locator('#pf-grid td[data-r="2"][data-c="2"]')).toHaveClass(/link-dt/);
  await expect(page.locator('#pf-grid td[data-r="3"][data-c="1"]')).toHaveClass(/link-dt/);
  await expect(page.locator('#pf-grid td[data-r="3"][data-c="2"]')).toHaveClass(/link-dt/);
  await page.screenshot({ path: path.join(shots, 'engine-header-link.png') });

  await page.locator('#pf-undo').click();
  await headerCell.click();
  const upLeft = page.locator('#pf-grid td[data-r="1"][data-c="0"]');
  await stroke(page, mid(await box(page.locator('#pf-grid td[data-r="2"][data-c="1"] .hdl.assign'))), mid(await box(upLeft)));
  await expect(page.locator('#pf-assign-pop')).toBeVisible();
  expect(await highlightedCells(page)).toEqual(['1:0', '1:1', '2:0']);
  await page.locator('#pf-assign-pop button[data-assign="stop"]').click();
  expect(await cellsOwnedBy(page, 2, 1)).toEqual(['1:0', '1:1', '2:0']);

  await page.locator('#pf-undo').click();
  await headerCell.click();
  const side = page.locator('#pf-grid td[data-r="2"][data-c="2"]');
  await stroke(page, mid(await box(page.locator('#pf-grid td[data-r="2"][data-c="1"] .hdl.assign'))), mid(await box(side)));
  await expect(page.locator('#pf-assign-pop')).toBeVisible();
  expect(await highlightedCells(page)).toEqual(['2:2']);
  await expect(page.locator('#pf-assign-pop button[data-assign="rel"]')).toHaveText('∞ Unlimited in this direction (→)');
  await page.locator('#pf-assign-pop button[data-assign="rel"]').hover();
  const rightward = await highlightedCells(page);
  expect(rightward).toContain('2:2');
  expect(rightward).toContain('2:3');
  expect(rightward).toContain('2:5');
  expect(rightward).not.toContain('3:2');
  expect(rightward).not.toContain('4:2');
  await expect(page.locator('#pf-grid td[data-r="2"][data-c="3"]')).toHaveClass(/pv-assign/);
  await page.screenshot({ path: path.join(shots, 'engine-unlimited-right.png') });
  await page.locator('#pf-assign-pop button[data-assign="stop"]').hover();
  expect(await highlightedCells(page)).toEqual(['2:2']);
  await page.locator('#pf-assign-pop button[data-assign="rel"]').click();
  expect(await cellsOwnedBy(page, 2, 1)).toEqual(expect.arrayContaining(['2:2', '2:3', '2:4', '2:5']));
  expect(await cellsOwnedBy(page, 2, 1)).not.toContain('3:2');
  await expect(page.locator('#pf-pins .hdl.rel').last()).toBeVisible();

  await page.locator('#pf-undo').click();
  await headerCell.click();
  const below = page.locator('#pf-grid td[data-r="3"][data-c="1"]');
  await stroke(page, mid(await box(page.locator('#pf-grid td[data-r="2"][data-c="1"] .hdl.assign'))), mid(await box(below)));
  await expect(page.locator('#pf-assign-pop')).toBeVisible();
  await expect(page.locator('#pf-assign-pop button[data-assign="rel"]')).toHaveText('∞ Unlimited in this direction (↓)');
  await page.locator('#pf-assign-pop button[data-assign="rel"]').hover();
  const downward = await highlightedCells(page);
  expect(downward).toContain('3:1');
  expect(downward).toContain('5:1');
  expect(downward).not.toContain('3:2');
  expect(downward).not.toContain('4:1');
  await page.locator('#pf-assign-pop button[data-assign="stop"]').hover();
  expect(await highlightedCells(page)).toEqual(['3:1']);
  await page.locator('#pf-assign-pop button[data-assign="cancel"]').click();

  await headerCell.click();
  await stroke(page, mid(await box(page.locator('#pf-grid td[data-r="2"][data-c="1"] .hdl.assign'))), mid(await box(upLeft)));
  await expect(page.locator('#pf-assign-pop')).toBeVisible();
  await expect(page.locator('#pf-assign-pop button[data-assign="rel"]')).toHaveText('∞ Unlimited in this direction (↑←)');
  await page.locator('#pf-assign-pop button[data-assign="rel"]').hover();
  const upward = await highlightedCells(page);
  expect(upward).toContain('1:0');
  expect(upward).toContain('0:0');
  expect(upward).toContain('0:1');
  expect(upward).not.toContain('3:0');
  await page.screenshot({ path: path.join(shots, 'engine-connector-handle.png') });
  await page.locator('#pf-assign-pop button[data-assign="cancel"]').click();
  expect(errors, errors.join('\n')).toEqual([]);
});

async function arrowVector(page) {
  return page.locator('#pf-assign-arrow').evaluate(svg => ({
    x1: Number(svg.dataset.x1),
    y1: Number(svg.dataset.y1),
    x2: Number(svg.dataset.x2),
    y2: Number(svg.dataset.y2),
    endR: Number(svg.dataset.endR),
    endC: Number(svg.dataset.endC),
  }));
}

async function badgesOnCells(page, cells) {
  return page.evaluate(owned => {
    const set = new Set(owned);
    const stops = [...document.querySelectorAll('#pf-grid .hdl.stop')].filter(el => {
      const td = el.closest('td[data-r]');
      return td && set.has(td.dataset.r + ':' + td.dataset.c);
    });
    const pins = [...document.querySelectorAll('#pf-pins .hdl.rel')].map(el => {
      const box = el.getBoundingClientRect();
      const td = [...document.querySelectorAll('#pf-grid td[data-r]')].find(cell => {
        const bb = cell.getBoundingClientRect();
        return box.left < bb.right && box.right > bb.left && box.top < bb.bottom && box.bottom > bb.top
          && set.has(cell.dataset.r + ':' + cell.dataset.c);
      });
      return td ? td.dataset.r + ':' + td.dataset.c : null;
    }).filter(Boolean);
    return { stops: stops.length, pins };
  }, cells);
}

async function badgeMetrics(page, selector) {
  return page.locator(selector).first().evaluate(el => {
    const box = el.getBoundingClientRect();
    const style = getComputedStyle(el);
    return {
      width: box.width,
      height: box.height,
      background: style.backgroundColor,
      color: style.color,
    };
  });
}

test('unlimited badges stay clean, frozen arrow keeps the release direction, and icons stay compact', async ({ page }) => {
  test.setTimeout(120000);
  fs.mkdirSync(shots, { recursive: true });
  const errors = [];
  page.on('pageerror', err => errors.push(String(err)));
  page.on('console', msg => {
    if (msg.type() !== 'error') return;
    const text = msg.text();
    if (/Failed to load resource: net::ERR_FAILED/.test(text)) return;
    errors.push(text);
  });

  await useLocalLibraries(page);
  await page.goto('/');
  await page.evaluate(() => localStorage.clear());
  await page.reload();
  await page.locator('#create-output-profile').click();
  await page.setInputFiles('#pf-file', path.join(root, 'tests/fixtures/post-livraison.xlsx'));
  await expect(page.locator('#pf-editor')).toBeVisible();

  const headerB = page.locator('#pf-grid td.hd', { hasText: 'Customs Code CH' });
  await headerB.click();
  const handle = page.locator('#pf-grid td.hd.sel .hdl.assign');
  await expect(handle).toBeVisible();
  await expect(handle.locator('svg circle')).toHaveCount(1);
  await expect(handle.locator('svg path')).toHaveCount(0);
  const handleSize = await badgeMetrics(page, '#pf-grid td.hd.sel .hdl.assign');
  expect(handleSize.width).toBeLessThanOrEqual(18);
  expect(handleSize.height).toBeLessThanOrEqual(18);
  expect(handleSize.background).toMatch(/rgba?\(255,\s*255,\s*255/);

  const headerBox = await headerB.evaluate(el => ({ r: +el.dataset.r, c: +el.dataset.c }));
  const neighborBefore = await page.locator(`#pf-grid td[data-r="${headerBox.r + 3}"][data-c="${headerBox.c - 1}"] .bdg`).innerText();
  const downCell = page.locator(`#pf-grid td[data-r="${headerBox.r + 6}"][data-c="${headerBox.c}"]`);
  await stroke(page, mid(await box(handle)), mid(await box(downCell)));
  await expect(page.locator('#pf-assign-pop')).toBeVisible();
  await page.locator('#pf-assign-pop button[data-assign="rel"]').click();
  const downOwned = await cellsOwnedBy(page, headerBox.r, headerBox.c);
  const downBadges = await badgesOnCells(page, downOwned);
  expect(downBadges.stops).toBe(0);
  expect(downBadges.pins).toHaveLength(1);
  await expect(page.locator(`#pf-grid td[data-r="${headerBox.r + 3}"][data-c="${headerBox.c - 1}"] .bdg`)).toHaveText(neighborBefore);
  const relSize = await badgeMetrics(page, '#pf-pins .hdl.rel');
  expect(relSize.width).toBeLessThanOrEqual(18);
  expect(relSize.height).toBeLessThanOrEqual(18);
  expect(relSize.background).toMatch(/rgba?\(255,\s*255,\s*255/);
  const covered = await downCell.evaluate(td => (td.childNodes[0] ? td.childNodes[0].textContent : td.textContent).trim());
  expect(covered.length).toBeGreaterThan(0);
  await page.screenshot({ path: path.join(shots, 'engine-unlimited-clean-badges.png') });

  const headerCell = await openSideCell(page);
  const e3 = page.locator('#pf-grid td[data-r="2"][data-c="4"]');
  await stroke(page, mid(await box(page.locator('#pf-grid td[data-r="2"][data-c="1"] .hdl.assign'))), mid(await box(e3)));
  await expect(page.locator('#pf-assign-pop')).toBeVisible();
  await expect(page.locator('#pf-assign-arrow')).toBeVisible();
  const frozen = await arrowVector(page);
  expect(frozen.endR).toBe(2);
  expect(frozen.endC).toBe(4);
  expect(frozen.x2).toBeGreaterThan(frozen.x1);
  expect(Math.abs(frozen.y2 - frozen.y1)).toBeLessThan(12);
  await page.screenshot({ path: path.join(shots, 'engine-frozen-arrow-right.png') });
  await page.locator('#pf-assign-pop button[data-assign="rel"]').click();
  const rightOwned = await cellsOwnedBy(page, 2, 1);
  const rightBadges = await badgesOnCells(page, rightOwned);
  expect(rightBadges.stops).toBe(0);
  expect(rightBadges.pins).toHaveLength(1);

  await page.locator('#pf-undo').click();
  await headerCell.click();
  const stopCell = page.locator('#pf-grid td[data-r="3"][data-c="1"]');
  await stroke(page, mid(await box(page.locator('#pf-grid td[data-r="2"][data-c="1"] .hdl.assign'))), mid(await box(stopCell)));
  await expect(page.locator('#pf-assign-pop')).toBeVisible();
  await page.locator('#pf-assign-pop button[data-assign="stop"]').click();
  const stopSize = await badgeMetrics(page, '#pf-grid .hdl.stop');
  expect(stopSize.width).toBeLessThanOrEqual(18);
  expect(stopSize.height).toBeLessThanOrEqual(18);
  expect(stopSize.background).toMatch(/rgba?\(255,\s*255,\s*255/);
  await expect(page.locator('#pf-grid .hdl.stop').first().locator('svg path')).toHaveCount(3);
  await page.screenshot({ path: path.join(shots, 'engine-stop-arrow-bar.png') });
  expect(errors, errors.join('\n')).toEqual([]);
});
