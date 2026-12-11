import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { createRequire } from 'node:module';
import { fileURLToPath } from 'node:url';
import { loadApp } from './load-app.mjs';

const require = createRequire(import.meta.url);
const XLSX = require('xlsx');
const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');

function workbook(name) {
  const file = path.join(root, 'tests', 'fixtures', name);
  if (name.endsWith('.csv')) {
    const text = fs.readFileSync(file, 'utf8');
    return XLSX.read(text, { type: 'string', raw: true, FS: ';' });
  }
  return XLSX.read(fs.readFileSync(file), { type: 'buffer' });
}

test('obvious headers are guessed, including a short customs code', () => {
  const w = loadApp();
  assert.equal(w.pfPaint.guessType('Customs Code CH', ['17049041']), 'Tariff number');
  assert.equal(w.pfPaint.guessType('Customes code CH', ['7122000']), 'Tariff number');
  assert.equal(w.pfPaint.guessType('Customs Code', ['1704907100']), null);
  assert.equal(w.pfPaint.guessType('Gross Unit weight', ['0.03']), 'Gross weight');

  const sheet = XLSX.utils.aoa_to_sheet([
    ['Customs Code CH', 'Origin', 'Gross Unit weight'],
    ['1234', 'CN', '0.20'],
    ['8471300000', 'DE', '0.30'],
    ['12', 'FR', '0.10'],
  ]);
  const book = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(book, sheet, 'Lines');
  w.pfPaint.loadWorkbook(book, 'short.xlsx');
  const out = w.pfPaint.buildOutput(10).flat().map(v => String(v));
  assert.ok(out.includes('0000001234'));
  assert.ok(out.includes('0000000012'));
  assert.ok(out.includes('8471300000'));
  assert.equal(out.includes('847130'), false);
});

test('the real template keeps its shape and saves into the format store', () => {
  const w = loadApp();
  w.pfPaint.loadWorkbook(workbook('post-livraison.xlsx'), 'post-livraison.xlsx');
  const state = w.pfPaint.state();
  assert.equal(state.headerRow, 2);
  assert.equal(state.headers.find(h => h.label === 'Customs Code CH').type, 'Tariff number');
  assert.equal(state.headers.find(h => h.label === 'Gross Unit weight').type, 'Gross weight');
  assert.equal(state.headers.some(h => h.label === 'Shipment'), true);
  assert.ok(state.tableEnd < 1590);
  assert.ok(w.pfPaint.unassigned() > 0);
  const cells = w.pfPaint.buildOutput(4).flat().map(v => String(v));
  assert.ok(cells.includes('17049041'));
  assert.ok(cells.includes('1704907100'));
  const saved = w.saveOutputFormat(w.pfPaint.toEngine('POST_X'));
  assert.equal(saved.ok, true);
  const stored = JSON.parse(w.localStorage.getItem('ld_output_formats_v1'));
  assert.equal(stored[0].name, 'POST_X');
  assert.equal(stored[0].columns.some(c => c.type === 'metier-tarifnr' && c.end.mode === 'last'), true);
  assert.equal(stored[0].layout.file, 'post-livraison.xlsx');
  w.pfPaint.loadWorkbook(workbook('post-livraison.xlsx'), 'post-livraison.xlsx');
  assert.equal(w.pfPaint.state().headers.find(h => h.label === 'Customs Code CH').type, 'Tariff number');
});

test('the same type can be saved twice, with header metadata', () => {
  const w = loadApp();
  w.pfPaint.loadWorkbook(workbook('post-livraison.xlsx'), 'post-livraison.xlsx');
  const state = w.pfPaint.state();
  const weights = state.headers.filter(h => h.type === 'Gross weight');
  assert.ok(weights.length >= 2);
  const second = weights.find(h => h.label === 'Gross Weight');
  second.decimals = 3;
  second.upper = true;
  second.empty = 'default';
  second.emptyValue = '0';
  second.group = 'sum';
  second.map = [{ from: 'yes', to: '1' }];
  const saved = w.saveOutputFormat(w.pfPaint.toEngine('META'));
  assert.equal(saved.ok, true, (saved.errors || []).join('; '));
  const stored = JSON.parse(w.localStorage.getItem('ld_output_formats_v1'));
  assert.equal(stored[0].repeatTypes, true);
  assert.ok(stored[0].columns.filter(c => c.type === 'metier-gross-weight').length >= 2);
  const col = stored[0].columns.find(c => c.header === 'Gross Weight');
  assert.equal(col.options.paint.decimals, 3);
  assert.equal(col.options.paint.upper, true);
  assert.equal(col.options.paint.empty, 'default');
  assert.equal(col.options.paint.emptyValue, '0');
  assert.equal(col.options.paint.map[0].to, '1');
  const refused = w.validateOutputProfile({
    name: 'Twice', format: 'xlsx', columns: [
      { col: 'A', startRow: 1, header: 'A', type: 'metier-tarifnr' },
      { col: 'B', startRow: 1, header: 'B', type: 'metier-tarifnr' },
    ],
  });
  assert.equal(refused.ok, false);
  const allowed = w.validateOutputProfile(Object.assign({ repeatTypes: true }, refused.profile));
  assert.equal(allowed.ok, true, allowed.errors.join('; '));
  w.pfPaint.loadWorkbook(workbook('post-livraison.xlsx'), 'post-livraison.xlsx');
  const again = w.pfPaint.state().headers.find(h => h.label === 'Gross Weight');
  assert.equal(again.decimals, 3);
  assert.equal(again.upper, true);
  assert.equal(again.emptyValue, '0');
});

test('the csv template guesses the same tariff and weight headers', () => {
  const w = loadApp();
  w.pfPaint.loadWorkbook(workbook('post-livraison.csv'), 'post-livraison.csv');
  const state = w.pfPaint.state();
  assert.equal(state.headers.find(h => h.label === 'Customes code CH').type, 'Tariff number');
  assert.equal(state.headers.find(h => h.label === 'Gross Unit weight').type, 'Gross weight');
  assert.equal(state.headers.some(h => h.label === 'Shipment'), true);
});
