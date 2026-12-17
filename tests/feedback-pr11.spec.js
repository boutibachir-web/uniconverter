import { test, expect } from '@playwright/test';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const shots = path.join(root, 'test-results', 'screenshots');
const artifacts = '/opt/cursor/artifacts';

test.use({ permissions: ['clipboard-read', 'clipboard-write'] });

function saveShot(name) {
  return async function (source) {
    fs.mkdirSync(shots, { recursive: true });
    fs.mkdirSync(artifacts, { recursive: true });
    const file = path.join(shots, name);
    await source.screenshot({ path: file });
    fs.copyFileSync(file, path.join(artifacts, name));
  };
}

function item(page, id) {
  return page.locator('[data-item="' + id + '"]');
}

async function expectSummary(text) {
  expect(text).toContain('**Works**');
  expect(text).toContain('**Broken**');
  expect(text).toContain('**Mixed**');
  expect(text).toContain('[pfPaint:no-preassign]');
  expect(text).toContain('[ofApplyTariff]');
  expect(text).toContain('[ofPaintShape:number]');
  expect(text).toContain('Columns start empty.');
  expect(text).toContain('Leading zero was dropped.');
  expect(text).toContain('Rounding looks right on most rows.');
  expect(text).toContain('Add a short example file next to each test.');
  expect(text).toContain('Unanswered: 12');
  expect(text).toContain('## Suggestions');
  expect(text).not.toContain('Date note before a status.');
}

test('records results with the mouse and builds a report', async ({ page }) => {
  await page.goto('/feedback-pr11.html');
  await page.evaluate(() => localStorage.clear());
  await page.reload();

  await expect(page.locator('h1')).toHaveText('UniConverter — PR #11 Test Feedback');
  await expect(page.locator('[data-item]')).toHaveCount(15);
  await expect(page.getByRole('heading', { name: 'What changed (high risk)' })).toBeVisible();
  await expect(page.getByRole('heading', { name: 'Happy path' })).toBeVisible();
  await expect(page.getByRole('heading', { name: 'Edge cases touched by the diff' })).toBeVisible();
  await expect(page.getByRole('heading', { name: 'Suggestions' })).toBeVisible();
  await expect(page.locator('#progress')).toHaveText('0 / 15 checked');
  await expect(page.locator('#counts')).toHaveText('Works 0 · Broken 0 · Mixed 0');

  const app = page.getByRole('link', { name: 'Open Test App (PR #11)' });
  await expect(app).toHaveAttribute('href', 'https://raw.githack.com/boutibachir-web/uniconverter/cursor/paint-all-95d8/index.html');
  await expect(app).toHaveAttribute('target', '_blank');
  const pr = page.getByRole('link', { name: 'Open PR #11 on GitHub' });
  await expect(pr).toHaveAttribute('href', 'https://github.com/boutibachir-web/uniconverter/pull/11');
  await expect(pr).toHaveAttribute('target', '_blank');

  await expect(item(page, 1).locator('.sentence')).toHaveText('Open Create output profile and drop a real .xlsx — no column has a pre-assigned type.');
  await expect(item(page, 1).locator('.zone')).toHaveText('[pfPaint:no-preassign]');
  await expect(item(page, 9).locator('.zone')).toHaveText('[groupPaintedRecords]');
  await expect(item(page, 11).locator('.zone')).toHaveText('[extractRowsLD/DE]');
  await expect(item(page, 14).locator('.zone')).toHaveText('[applyOutputField:map+shape]');
  await expect(item(page, 15).locator('.zone')).toHaveText('[ofPaintDate:fallback]');
  await expect(item(page, 1).locator('input.note')).toHaveAttribute('placeholder', 'Notes or improvement ideas (optional)...');

  await saveShot('feedback_before.png')(page);

  const first = item(page, 1);
  await first.getByRole('button', { name: 'Works', exact: true }).click();
  await first.getByRole('button', { name: 'Broken', exact: true }).click();
  await expect(first.getByRole('button', { name: 'Works', exact: true })).toHaveAttribute('aria-pressed', 'false');
  await expect(first.getByRole('button', { name: 'Broken', exact: true })).toHaveAttribute('aria-pressed', 'true');
  await first.getByRole('button', { name: 'Works', exact: true }).click();
  await first.getByRole('textbox').fill('Columns start empty.');

  const second = item(page, 2);
  await second.getByRole('button', { name: 'Broken', exact: true }).click();
  await second.getByRole('textbox').fill('Leading zero was dropped.');

  const third = item(page, 3);
  await third.getByRole('button', { name: 'Mixed', exact: true }).click();
  await third.getByRole('textbox').fill('Noted while Mixed is selected.');
  await third.getByRole('button', { name: 'Works', exact: true }).click();
  await expect(third.getByRole('button', { name: 'Mixed', exact: true })).toHaveAttribute('aria-pressed', 'false');
  await expect(third.getByRole('button', { name: 'Works', exact: true })).toHaveAttribute('aria-pressed', 'true');
  await expect(third.getByRole('textbox')).toHaveValue('Noted while Mixed is selected.');
  await third.getByRole('textbox').fill('Noted while Works is selected.');
  await third.getByRole('button', { name: 'Works', exact: true }).click();
  await expect(third.getByRole('button', { name: 'Works', exact: true })).toHaveAttribute('aria-pressed', 'false');
  await expect(third.getByRole('textbox')).toHaveValue('Noted while Works is selected.');
  await third.getByRole('textbox').fill('Noted with no status.');
  await third.getByRole('button', { name: 'Mixed', exact: true }).click();
  await third.getByRole('textbox').fill('Rounding looks right on most rows.');

  await item(page, 4).getByRole('textbox').fill('Date note before a status.');
  await page.locator('#suggestions').fill('Add a short example file next to each test.');

  await expect(page.locator('#progress')).toHaveText('3 / 15 checked');
  await expect(page.locator('#counts')).toHaveText('Works 1 · Broken 1 · Mixed 1');

  await page.setViewportSize({ width: 1280, height: 1280 });
  await page.evaluate(() => window.scrollTo(0, 0));
  await saveShot('feedback_after.png')(page);
  await page.setViewportSize({ width: 1280, height: 900 });

  await page.locator('#preview-block summary').click();
  const preview = page.locator('#preview');
  await expect(preview).toContainText('[pfPaint:no-preassign]');
  await expect(preview).toContainText('Rounding looks right on most rows.');
  await expect(preview).toContainText('Unanswered: 12');
  await expectSummary(await preview.innerText());
  await saveShot('feedback_preview.png')(page.locator('#preview-block'));

  await page.reload();
  await expect(first.getByRole('button', { name: 'Works', exact: true })).toHaveAttribute('aria-pressed', 'true');
  await expect(first.getByRole('textbox')).toHaveValue('Columns start empty.');
  await expect(second.getByRole('button', { name: 'Broken', exact: true })).toHaveAttribute('aria-pressed', 'true');
  await expect(second.getByRole('textbox')).toHaveValue('Leading zero was dropped.');
  await expect(third.getByRole('button', { name: 'Mixed', exact: true })).toHaveAttribute('aria-pressed', 'true');
  await expect(third.getByRole('textbox')).toHaveValue('Rounding looks right on most rows.');
  await expect(item(page, 4).getByRole('textbox')).toHaveValue('Date note before a status.');
  await expect(item(page, 4).getByRole('button', { name: 'Works', exact: true })).toHaveAttribute('aria-pressed', 'false');
  await expect(page.locator('#suggestions')).toHaveValue('Add a short example file next to each test.');
  await expect(page.locator('#progress')).toHaveText('3 / 15 checked');

  const stored = await page.evaluate(() => localStorage.getItem('uniconverter_feedback_pr11'));
  const data = JSON.parse(stored);
  expect(data.items['1'].status).toBe('works');
  expect(data.items['1'].comment).toBe('Columns start empty.');
  expect(data.items['2'].status).toBe('broken');
  expect(data.items['2'].comment).toBe('Leading zero was dropped.');
  expect(data.items['3'].status).toBe('mixed');
  expect(data.items['3'].comment).toBe('Rounding looks right on most rows.');
  expect(data.items['4'].status).toBe('');
  expect(data.items['4'].comment).toBe('Date note before a status.');
  expect(data.suggestions).toBe('Add a short example file next to each test.');

  const href = await page.locator('#email').getAttribute('href');
  expect(href.startsWith('mailto:bouti.bachir@gmail.com?subject=')).toBe(true);
  expect(href).toContain('body=');
  await expectSummary(decodeURIComponent(href));

  await page.getByRole('button', { name: 'Copy summary' }).click();
  await expect(page.locator('#confirm')).toHaveText('Summary copied');
  const copied = await page.evaluate(() => navigator.clipboard.readText());
  await expectSummary(copied);

  const popupPromise = page.waitForEvent('popup');
  await page.getByRole('button', { name: 'Send to PR #11' }).click();
  const popup = await popupPromise;
  await expect.poll(() => popup.url()).toContain('github.com/boutibachir-web/uniconverter/pull/11');
  await page.bringToFront();
  await expect(page.locator('#confirm')).toHaveText('Summary copied — paste into the PR #11 comment box');
  const sent = await page.evaluate(() => navigator.clipboard.readText());
  await expectSummary(sent);
  await saveShot('feedback_sent.png')(page.locator('#actions'));
  await popup.close();

  page.once('dialog', dialog => dialog.accept());
  await page.locator('#reset').click();
  await expect(page.locator('#progress')).toHaveText('0 / 15 checked');
  await expect(page.locator('#counts')).toHaveText('Works 0 · Broken 0 · Mixed 0');
  await expect(first.getByRole('textbox')).toHaveValue('');
  await expect(page.locator('#suggestions')).toHaveValue('');
  await expect.poll(() => page.evaluate(() => localStorage.getItem('uniconverter_feedback_pr11'))).toBeNull();
});

test('stays usable on a narrow screen', async ({ page }) => {
  await page.setViewportSize({ width: 390, height: 844 });
  await page.goto('/feedback-pr11.html');
  await page.evaluate(() => localStorage.clear());
  await page.reload();
  await item(page, 12).getByRole('button', { name: 'Mixed', exact: true }).click();
  await item(page, 12).getByRole('textbox').fill('Both tariff columns stayed separate.');
  await expect(page.locator('#progress')).toHaveText('1 / 15 checked');
  const overflow = await page.evaluate(() => document.documentElement.scrollWidth - document.documentElement.clientWidth);
  expect(overflow).toBeLessThanOrEqual(1);
  await item(page, 12).scrollIntoViewIfNeeded();
  await saveShot('feedback_phone.png')(page);
});
