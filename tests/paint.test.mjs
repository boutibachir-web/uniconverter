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

test('detected headers keep their row and start with no type', () => {
  const w = loadApp();
  const sheet = XLSX.utils.aoa_to_sheet([
    ['Customs Code CH', 'Origin', 'Gross Unit weight'],
    ['1234', 'CN', '0.20'],
    ['8471300000', 'DE', '0.30'],
    ['12', 'FR', '0.10'],
  ]);
  const book = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(book, sheet, 'Lines');
  w.pfPaint.loadWorkbook(book, 'short.xlsx');
  const state = w.pfPaint.state();
  assert.equal(state.headerRow, 0);
  assert.equal(state.headers.length, 3);
  assert.ok(state.headers.every(h => h.type === ''));
  const out = w.pfPaint.buildOutput(10).flat().map(v => String(v));
  assert.ok(out.includes('1234'));
  assert.ok(out.includes('8471300000'));
});

test('the real template keeps its shape and a profile file keeps the tariff digits', () => {
  const w = loadApp();
  w.localStorage.removeItem('ld_output_formats_v1');
  w.pfPaint.loadWorkbook(workbook('post-livraison.xlsx'), 'post-livraison.xlsx');
  const state = w.pfPaint.state();
  assert.equal(state.headerRow, 2);
  assert.ok(state.headers.every(h => h.type === ''));
  assert.equal(state.headers.some(h => h.label === 'Customs Code CH'), true);
  assert.equal(state.headers.some(h => h.label === 'Shipment'), true);
  const tariff = state.headers.find(h => h.label === 'Customs Code CH');
  tariff.type = 'Tariff number';
  tariff.digits = 11;
  tariff.zeros = true;
  assert.ok(state.tableEnd < 1590);
  assert.ok(w.pfPaint.unassigned() > 0);
  const cells = w.pfPaint.buildOutput(4).flat().map(v => String(v));
  assert.ok(cells.includes('00017049041'));
  assert.ok(cells.includes('1704907100'));
  const saved = w.pfPaint.profileForFile('POST_X');
  assert.equal(saved.ok, true, (saved.errors || []).join('; '));
  assert.equal(w.localStorage.getItem('ld_output_formats_v1'), null);
  assert.equal(saved.profile.columns.some(c => c.type === 'metier-tarifnr' && c.end.mode === 'last' && c.options.paint.digits === 11), true);
  assert.equal(saved.profile.layout.file, 'post-livraison.xlsx');
  assert.ok(saved.profile.layout.cells.length > 0);
  assert.ok(saved.profile.layout.R > 0);
  assert.ok(saved.profile.layout.C > 0);
  const json = w.exportOutputFormat(saved.profile);
  w.pfPaint.loadWorkbook(workbook('post-livraison.xlsx'), 'post-livraison.xlsx');
  assert.equal(w.pfPaint.state().profileName, '');
  assert.equal(w.pfPaint.state().headers.find(h => h.label === 'Customs Code CH').type, '');
  assert.equal(w.pfPaint.openProfileText(json), true);
  assert.equal(w.pfPaint.state().headers.find(h => h.label === 'Customs Code CH').digits, 11);
  assert.equal(w.localStorage.getItem('ld_output_formats_v1'), null);
});

test('the same type can be saved twice, with header metadata', () => {
  const w = loadApp();
  w.pfPaint.loadWorkbook(workbook('post-livraison.xlsx'), 'post-livraison.xlsx');
  const state = w.pfPaint.state();
  const tariff = state.headers.find(h => h.label === 'Customs Code CH');
  tariff.type = 'Tariff number';
  tariff.digits = 8;
  tariff.zeros = true;
  for (const label of ['Gross Unit weight', 'Gross Weight']) {
    const header = state.headers.find(h => h.label === label);
    header.type = 'Gross weight';
    header.outFormat = 'number';
    header.decimals = 2;
    header.group = 'sum';
  }
  const weights = state.headers.filter(h => h.type === 'Gross weight');
  assert.ok(weights.length >= 2);
  const second = weights.find(h => h.label === 'Gross Weight');
  second.decimals = 3;
  second.upper = true;
  second.empty = 'default';
  second.emptyValue = '0';
  second.group = 'sum';
  second.map = [{ from: 'yes', to: '1' }];
  const saved = w.pfPaint.profileForFile('META');
  assert.equal(saved.ok, true, (saved.errors || []).join('; '));
  assert.equal(w.localStorage.getItem('ld_output_formats_v1'), null);
  assert.equal(saved.profile.repeatTypes, true);
  assert.ok(saved.profile.columns.filter(c => c.type === 'metier-gross-weight').length >= 2);
  const col = saved.profile.columns.find(c => c.header === 'Gross Weight');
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
  assert.equal(w.pfPaint.openProfileText(w.exportOutputFormat(saved.profile)), true);
  const again = w.pfPaint.state().headers.find(h => h.label === 'Gross Weight');
  assert.equal(again.decimals, 3);
  assert.equal(again.upper, true);
  assert.equal(again.emptyValue, '0');
});

function paintOf(type, raw, paint, rowIndex) {
  const w = loadApp();
  return w.applyOutputField(type, raw, {
    restoreLeadingZeros: true,
    paint: Object.assign({ outFormat: 'text', decimals: 2, dateFormat: 'DD.MM.YYYY', empty: 'blank', map: [] }, paint),
  }, { rowIndex: rowIndex || 0 });
}

test('painted settings format a cell and leave the plain engine path alone', () => {
  const w = loadApp();
  assert.equal(paintOf('metier-tarifnr', '1234', { digits: 11, outFormat: 'number' }).value, '00000001234');
  assert.equal(paintOf('metier-value', '1.235', { outFormat: 'number', decimals: 2 }).value, '1.24');
  assert.equal(paintOf('metier-invoice-date', '2024-06-15', { outFormat: 'date', dateFormat: 'YYYY-MM-DD' }).value, '2024-06-15');
  assert.equal(paintOf('metier-invoice-date', '2024-06-15', { outFormat: 'date', dateFormat: 'DD/MM/YYYY' }).value, '15/06/2024');
  assert.equal(paintOf('metier-article', '123', { zeros: true, padTo: 8 }).value, '00000123');
  assert.equal(paintOf('metier-goods', 'Café', { strip: true, upper: true }).value, 'CAFE');
  assert.equal(paintOf('metier-preference', 'yes', { map: [{ from: 'yes', to: '300' }] }).value, '300');
  assert.equal(paintOf('metier-goods', '', { empty: 'default', emptyValue: 'N/A' }).value, 'N/A');
  assert.equal(paintOf('metier-goods', '', { empty: 'autonumber' }, 2).value, '3');
  assert.equal(paintOf('metier-goods', 'Keep', { firstRow: true }, 1).value, '');
  assert.equal(w.applyOutputField('metier-tarifnr', '1234', {}).value, '00001234');
});

test('a typed tariff length pads short codes and keeps a longer code', () => {
  assert.equal(paintOf('metier-tarifnr', '1234', { digits: 12, zeros: true }).value, '000000001234');
  assert.equal(paintOf('metier-tarifnr', '99', { digits: 8, zeros: true }).value, '00000099');
  assert.equal(paintOf('metier-tarifnr', '1234567890123', { digits: 12, zeros: true }).value, '1234567890123');
  assert.equal(paintOf('metier-tarifnr', '123456789012', { digits: 8, zeros: true }).value, '123456789012');
  assert.equal(typeof paintOf('metier-tarifnr', '1234', { digits: 12 }).value, 'string');
});

test('painted dates use every listed format, with the three original choices first', () => {
  const w = loadApp();
  const formats = [
    'DD.MM.YYYY', 'YYYY-MM-DD', 'DD/MM/YYYY',
    'MM/DD/YYYY', 'DD-MM-YYYY', 'YYYY.MM.DD', 'YYYY/MM/DD', 'DD.MM.YY', 'DD/MM/YY', 'YYYYMMDD',
  ];
  const expected = {
    'DD.MM.YYYY': '15.06.2024',
    'YYYY-MM-DD': '2024-06-15',
    'DD/MM/YYYY': '15/06/2024',
    'MM/DD/YYYY': '06/15/2024',
    'DD-MM-YYYY': '15-06-2024',
    'YYYY.MM.DD': '2024.06.15',
    'YYYY/MM/DD': '2024/06/15',
    'DD.MM.YY': '15.06.24',
    'DD/MM/YY': '15/06/24',
    'YYYYMMDD': '20240615',
  };
  for (const format of formats) {
    assert.equal(w.ofPaintDate('2024-06-15', format), expected[format]);
    assert.equal(paintOf('metier-invoice-date', '15.06.2024', { outFormat: 'date', dateFormat: format }).value, expected[format]);
  }
});

test('a mixed date column is rewritten in the chosen format and an unreadable value stays', () => {
  const w = loadApp();
  assert.equal(w.ofPaintDate('24/12/2026', 'MM/DD/YYYY'), '12/24/2026');
  assert.equal(w.ofPaintDate('24122026', 'MM/DD/YYYY'), '12/24/2026');
  assert.equal(w.ofPaintDate(24122026, 'YYYYMMDD'), '20261224');
  assert.equal(w.ofPaintDate('20261224', 'DD.MM.YYYY'), '24.12.2026');
  assert.equal(w.ofPaintDate('not-a-date', 'MM/DD/YYYY'), 'not-a-date');
  assert.equal(w.ofPaintDate('99999999', 'MM/DD/YYYY'), '99999999');
  const sheet = XLSX.utils.aoa_to_sheet([
    ['Tariff', 'Invoice date', 'Origin'],
    ['1234', '24/12/2026', 'FR'],
    ['99', '24122026', 'DE'],
    ['55', 'not-a-date', 'CH'],
  ]);
  const book = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(book, sheet, 'Lines');
  w.pfPaint.loadWorkbook(book, 'mixed-dates.xlsx');
  const state = w.pfPaint.state();
  const tariff = state.headers.find(h => h.label === 'Tariff');
  tariff.type = 'Tariff number';
  tariff.digits = 8;
  tariff.zeros = true;
  const date = state.headers.find(h => h.label === 'Invoice date');
  date.type = 'Invoice date';
  date.outFormat = 'date';
  date.dateFormat = 'MM/DD/YYYY';
  const rows = w.pfPaint.buildOutput();
  assert.equal(String(rows[1][1]), '12/24/2026');
  assert.equal(String(rows[2][1]), '12/24/2026');
  assert.equal(String(rows[3][1]), 'not-a-date');
});

test('if empty and several mapping rules apply to more than goods description', () => {
  assert.equal(paintOf('metier-tarifnr', '', { digits: 8, empty: 'default', emptyValue: '00000000' }).value, '00000000');
  assert.equal(paintOf('metier-value', '', { outFormat: 'number', decimals: 2, empty: 'autonumber' }, 2).value, '3');
  assert.equal(paintOf('metier-origins', '', { empty: 'default', emptyValue: 'XX' }).value, 'XX');
  assert.equal(paintOf('metier-invoice-date', '', { outFormat: 'date', empty: 'default', emptyValue: '24/12/2026', dateFormat: 'YYYYMMDD' }).value, '20261224');
  assert.equal(paintOf('metier-origins', 'FR', { map: [{ from: 'FR', to: 'France' }, { from: 'DE', to: 'Germany' }, { from: 'CH', to: 'Switzerland' }] }).value, 'France');
  assert.equal(paintOf('metier-origins', 'DE', { map: [{ from: 'FR', to: 'France' }, { from: 'DE', to: 'Germany' }, { from: 'CH', to: 'Switzerland' }] }).value, 'Germany');
  assert.equal(paintOf('metier-origins', 'CH', { map: [{ from: 'FR', to: 'France' }, { from: 'DE', to: 'Germany' }, { from: 'CH', to: 'Switzerland' }] }).value, 'Switzerland');
});

test('a partial painted profile converts every sample row and keeps duplicate types apart', () => {
  const w = loadApp();
  const sheet = XLSX.utils.aoa_to_sheet([
    ['HS8', 'HS11', 'Amount', 'Invoice date', 'Origin', 'Note'],
    ['1234', '12', '1.235', '2024-06-15', 'CN', 'keep-me'],
    ['123456789012', '1234567890123', '12.5', '15.06.2024', 'DE', 'also-keep'],
    ['99', '84713000', '0.1', '2024-12-01', 'FR', 'last-row'],
  ]);
  const book = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(book, sheet, 'Lines');
  w.pfPaint.loadWorkbook(book, 'partial.xlsx');
  const state = w.pfPaint.state();
  const byLabel = label => state.headers.find(h => h.label === label);
  const hs8 = byLabel('HS8');
  hs8.type = 'Tariff number';
  hs8.digits = 12;
  hs8.zeros = true;
  const hs11 = byLabel('HS11');
  hs11.type = 'Tariff number';
  hs11.digits = 11;
  hs11.zeros = true;
  const amount = byLabel('Amount');
  amount.type = 'Value';
  amount.outFormat = 'number';
  amount.decimals = 2;
  const date = byLabel('Invoice date');
  date.type = 'Invoice date';
  date.outFormat = 'date';
  date.dateFormat = 'MM/DD/YYYY';
  assert.equal(byLabel('Origin').type, '');
  assert.equal(byLabel('Note').type, '');
  const rows = w.pfPaint.buildOutput();
  assert.equal(rows.length, 4);
  assert.equal(JSON.stringify(Array.from(rows[1], String)), JSON.stringify(['000000001234', '00000000012', '1.24', '06/15/2024', 'CN', 'keep-me']));
  assert.equal(JSON.stringify(Array.from(rows[2], String)), JSON.stringify(['123456789012', '1234567890123', '12.50', '06/15/2024', 'DE', 'also-keep']));
  assert.equal(JSON.stringify(Array.from(rows[3], String)), JSON.stringify(['000000000099', '00084713000', '0.10', '12/01/2024', 'FR', 'last-row']));
});

test('a painted profile groups each column, including two tariff columns', () => {
  const w = loadApp();
  const columns = [
    { id: 'a', type: 'metier-tarifnr', options: { paint: { group: 'group', digits: 8 } } },
    { id: 'b', type: 'metier-tarifnr', options: { paint: { group: 'group', digits: 8 } } },
    { id: 'v', type: 'metier-value', options: { paint: { group: 'sum', decimals: 2, outFormat: 'number' } } },
    { id: 'g', type: 'metier-goods', options: { paint: { group: 'join' } } },
    { id: 'n', type: 'metier-article', options: { paint: { group: 'first' } } },
  ];
  const rows = w.consolidateOutputRows({
    name: 'Painted', format: 'xlsx', repeatTypes: true, columns,
  }, [
    { a: '11111111', b: '22222222', v: '1.50', g: 'Red', n: 'A' },
    { a: '11111111', b: '22222222', v: '2.25', g: 'Blue', n: 'B' },
    { a: '33333333', b: '22222222', v: '4.00', g: 'Red', n: 'C' },
  ]).rows;
  assert.equal(rows.length, 2);
  assert.equal(rows[0].a, '11111111');
  assert.equal(rows[0].b, '22222222');
  assert.equal(rows[0].v, '3.75');
  assert.equal(rows[0].g, 'Red / Blue');
  assert.equal(rows[0].n, 'A');
  assert.equal(rows[1].a, '33333333');
});

test('Switzerland and Germany sample rows stay the same', () => {
  const w = loadApp();
  function arrayBuffer(file) {
    const buf = fs.readFileSync(file);
    return buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.byteLength);
  }
  function mapHeaders(headers, names) {
    const mapping = {};
    for (const name of names) mapping[name] = { colIndex: headers.indexOf(name), skipped: false };
    return mapping;
  }
  const chParsed = w.parseFile(arrayBuffer(path.join(root, 'tests/fixtures/sample.csv')), 'sample.csv');
  w.S.hsEnabled = false;
  w.S.hsDb = null;
  w.S.prMode = '10';
  w.S.waehrung = 'EUR';
  w.S.unterlagenDatum = '15.06.2024';
  w.S.shipCounters = {};
  w.S.mapping = mapHeaders(chParsed.headers, ['Tarifnummer', 'TN Schlüssel', 'PR', 'Ursprung', 'Warenbeschreibung', 'Rechnungsbetrag', 'Rohmasse', 'Eigenmasse', 'Invoice No', 'Währung']);
  const ch = w.extractRowsLD({ name: 'sample.csv', rows: chParsed.rows }, 3, true, '', { __counter: 0 });
  assert.equal(JSON.stringify(ch.rows), JSON.stringify([[null, null, 3, 'PAK', '84713000', '1', 'KEY1', 1, 'CN', 'Laptop', 1.234, 'USD', 2.5, 2, '', 862, 'INV-9', '15.06.2024', '', '', '']]));
  const deParsed = w.parseFile(arrayBuffer(path.join(root, 'tests/fixtures/de-sample.csv')), 'de-sample.csv');
  w.S.prMode = 'all0';
  w.S.betrieblicheId = 'BID1';
  w.S.mapping = mapHeaders(deParsed.headers, ['Warennr', 'Artikelnr', 'Menge', 'Preis', 'Ursprungsland', 'Eigenmasse', 'Rohmasse', 'Warenbezeichnung']);
  const de = w.extractRowsDE({ name: 'de-sample.csv', rows: deParsed.rows }, 3, true);
  assert.equal(JSON.stringify(de), JSON.stringify([['SKU9', 4, 'NAR', 12.5, 'DE', 1.1, 2.2, 'KG', 'KG', '84713000', 'Cable', '100', 3, 'PK', 'BID1', '']]));
});

test('the csv template guesses the same tariff and weight headers', () => {
  const w = loadApp();
  w.pfPaint.loadWorkbook(workbook('post-livraison.csv'), 'post-livraison.csv');
  const state = w.pfPaint.state();
  assert.equal(state.headerRow, 2);
  assert.ok(state.headers.every(h => h.type === ''));
  assert.equal(state.headers.some(h => h.label === 'Customes code CH'), true);
  assert.equal(state.headers.some(h => h.label === 'Shipment'), true);
});

test('a saved profile keeps the model cells and opens without the sample file', () => {
  const w = loadApp();
  w.pfPaint.loadWorkbook(workbook('paint-feedback.xlsx'), 'paint-feedback.xlsx');
  const state = w.pfPaint.state();
  const tariff = state.headers.find(h => h.label === 'Tariff');
  tariff.type = 'Tariff number';
  tariff.digits = 11;
  tariff.zeros = true;
  const date = state.headers.find(h => h.label === 'Invoice date');
  date.type = 'Invoice date';
  date.outFormat = 'date';
  date.dateFormat = 'MM/DD/YYYY';
  const origin = state.headers.find(h => h.label === 'Origin');
  origin.type = 'Country of origin';
  origin.map = [{ from: 'FR', to: 'France' }];
  const saved = w.pfPaint.profileForFile('OPENME');
  assert.equal(saved.ok, true, (saved.errors || []).join('; '));
  assert.equal(w.localStorage.getItem('ld_output_formats_v1'), null);
  const json = w.exportOutputFormat(saved.profile);
  const parsed = JSON.parse(json);
  assert.equal(parsed.name, 'OPENME');
  assert.ok(parsed.layout.cells.length > 0);
  assert.ok(parsed.layout.R > 0);
  assert.ok(parsed.layout.C > 0);

  const other = loadApp();
  const opened = other.pfPaint.openProfileText(json);
  assert.equal(opened, true);
  const again = other.pfPaint.state();
  assert.equal(again.profileName, 'OPENME');
  assert.equal(other.document.getElementById('pf-profile-title').textContent, 'Loaded profile: OPENME');
  assert.equal(again.headers.find(h => h.label === 'Tariff').digits, 11);
  assert.equal(again.headers.find(h => h.label === 'Invoice date').dateFormat, 'MM/DD/YYYY');
  assert.equal(again.headers.find(h => h.label === 'Origin').map[0].to, 'France');
  const tariffCell = again.cells[again.headers.find(h => h.label === 'Tariff').r][again.headers.find(h => h.label === 'Tariff').c];
  assert.equal(tariffCell.text, 'Tariff');
  assert.equal(other.document.getElementById('pf-editor').hidden, false);
});

test('a broken profile file shows an error and changes nothing', () => {
  const w = loadApp();
  w.localStorage.setItem('ld_output_formats_v1', JSON.stringify([{ id: 'keep', name: 'KEEP' }]));
  w.openFormatBuilder();
  const before = w.localStorage.getItem('ld_output_formats_v1');
  assert.equal(w.pfPaint.openProfileText('{'), false);
  assert.equal(w.document.getElementById('pf-open-err').textContent, 'This file is not valid JSON.');
  assert.equal(w.localStorage.getItem('ld_output_formats_v1'), before);
  assert.equal(w.document.getElementById('pf-landing').hidden, false);
  assert.equal(w.pfPaint.openProfileText('[]'), false);
  assert.equal(w.document.getElementById('pf-open-err').textContent, 'This file is not an output profile.');
  assert.equal(w.pfPaint.openProfileText(JSON.stringify({ name: 'Empty', columns: [] })), false);
  assert.match(w.document.getElementById('pf-open-err').textContent, /Tariff number is required/);
  w.pfPaint.loadWorkbook(workbook('paint-feedback.xlsx'), 'paint-feedback.xlsx');
  w.pfPaint.state().headers.find(h => h.label === 'Tariff').type = 'Tariff number';
  const good = w.pfPaint.profileForFile('NAMED');
  const noName = JSON.parse(w.exportOutputFormat(good.profile));
  noName.name = '';
  w.pfPaint.showLanding();
  assert.equal(w.pfPaint.openProfileText(JSON.stringify(noName)), false);
  assert.equal(w.document.getElementById('pf-open-err').textContent, 'A profile needs a name.');
  const noCells = JSON.parse(w.exportOutputFormat(good.profile));
  delete noCells.layout.cells;
  assert.equal(w.pfPaint.openProfileText(JSON.stringify(noCells)), false);
  assert.equal(w.document.getElementById('pf-open-err').textContent, 'This profile file has no table cells.');
  assert.equal(w.localStorage.getItem('ld_output_formats_v1'), before);
  assert.equal(w.document.getElementById('pf-landing').hidden, false);
});

test('dropping the same sample file does not restore a profile from the browser', () => {
  const w = loadApp();
  w.pfPaint.loadWorkbook(workbook('paint-feedback.xlsx'), 'paint-feedback.xlsx');
  const tariff = w.pfPaint.state().headers.find(h => h.label === 'Tariff');
  tariff.type = 'Tariff number';
  tariff.digits = 8;
  tariff.zeros = true;
  const saved = w.saveOutputFormat(w.pfPaint.toEngine('OLDONE'));
  assert.equal(saved.ok, true, (saved.errors || []).join('; '));
  w.pfPaint.loadWorkbook(workbook('paint-feedback.xlsx'), 'paint-feedback.xlsx');
  const again = w.pfPaint.state();
  assert.equal(again.profileName, '');
  assert.equal(again.headers.find(h => h.label === 'Tariff').type, '');
});

test('output format, separator, and encoding save, load, and validate', () => {
  const w = loadApp();
  w.pfPaint.loadWorkbook(workbook('paint-feedback.xlsx'), 'paint-feedback.xlsx');
  const tariff = w.pfPaint.state().headers.find(h => h.label === 'Tariff');
  tariff.type = 'Tariff number';
  tariff.digits = 8;
  tariff.zeros = true;
  const state = w.pfPaint.state();
  state.format = 'csv';
  state.csvSeparator = ',';
  state.encoding = 'utf-8';
  const saved = w.pfPaint.profileForFile('CSVPROF');
  assert.equal(saved.ok, true, (saved.errors || []).join('; '));
  assert.equal(saved.profile.format, 'csv');
  assert.equal(saved.profile.csvSeparator, ',');
  assert.equal(saved.profile.encoding, 'utf-8');
  const json = w.exportOutputFormat(saved.profile);
  const imported = w.importOutputFormat(json);
  assert.equal(imported.ok, true, imported.errors.join('; '));
  assert.equal(imported.profile.format, 'csv');
  assert.equal(imported.profile.csvSeparator, ',');
  assert.equal(imported.profile.encoding, 'utf-8');
  const other = loadApp();
  assert.equal(other.pfPaint.openProfileText(json), true);
  assert.equal(other.pfPaint.state().format, 'csv');
  assert.equal(other.pfPaint.state().csvSeparator, ',');
  assert.equal(other.pfPaint.state().encoding, 'utf-8');
  assert.equal(other.document.getElementById('pf-out-csv').checked, true);
  assert.equal(other.document.getElementById('pf-csv-opts').hidden, false);
  assert.equal(other.document.getElementById('pf-sep-comma').checked, true);
  assert.equal(other.document.getElementById('pf-enc-utf8').checked, true);

  const badSep = w.validateOutputProfile(Object.assign({}, saved.profile, { csvSeparator: '|' }));
  assert.equal(badSep.ok, false);
  assert.ok(badSep.errors.includes('The CSV separator must be a semicolon or a comma.'));
  const badEnc = w.validateOutputProfile(Object.assign({}, saved.profile, { encoding: 'latin1' }));
  assert.equal(badEnc.ok, false);
  assert.ok(badEnc.errors.includes('The CSV encoding must be UTF-8 or Windows-1252.'));
  const badFmt = w.validateOutputProfile(Object.assign({}, saved.profile, { format: 'pdf' }));
  assert.equal(badFmt.ok, false);
  assert.ok(badFmt.errors.includes('Choose CSV, XLS, or XLSX.'));

  const table = w.buildOutputTable(Object.assign({}, saved.profile, { format: 'csv', csvSeparator: ',', encoding: 'utf-8' }), [['1234']], {}, {});
  assert.equal(table.format, 'csv');
  assert.equal(table.bytes[0], 0xEF);
});

test('profile consolidation honours off, light, full, and criteria fields', () => {
  const w = loadApp();
  const columns = [
    { id: 't', header: 'Tariff', headerRow: 1, headerCol: 'A', type: 'metier-tarifnr', options: { paint: { group: 'group', digits: 8 } } },
    { id: 'o', header: 'Origin', headerRow: 1, headerCol: 'B', type: 'metier-origins', options: { paint: { group: 'group' } } },
    { id: 'g', header: 'Goods', headerRow: 1, headerCol: 'C', type: 'metier-goods', options: { paint: { group: 'join' } } },
    { id: 'v', header: 'Value', headerRow: 1, headerCol: 'D', type: 'metier-value', options: { paint: { group: 'sum', decimals: 2, outFormat: 'number' } } },
  ];
  const records = [
    { t: '11111111', o: 'FR', g: 'AAAA', v: '1.50' },
    { t: '11111111', o: 'FR', g: 'BBBB', v: '2.25' },
    { t: '11111111', o: 'DE', g: 'CCCC', v: '4.00' },
  ];
  const off = w.consolidateOutputRows({
    name: 'Off', format: 'xlsx', repeatTypes: true, columns,
    consolidation: { mode: 'off', maxChars: 256, keys: ['A1'] },
  }, records).rows;
  assert.equal(off.length, 3);

  const full = w.consolidateOutputRows({
    name: 'Full', format: 'xlsx', repeatTypes: true, columns,
    consolidation: { mode: 'full', maxChars: 256, keys: ['A1', 'B1'] },
  }, records).rows;
  assert.equal(full.length, 2);
  assert.equal(full[0].g, 'AAAA / BBBB');
  assert.equal(full[0].v, '3.75');
  assert.equal(full[1].o, 'DE');

  const tariffOnly = w.consolidateOutputRows({
    name: 'TariffOnly', format: 'xlsx', repeatTypes: true, columns,
    consolidation: { mode: 'full', maxChars: 256, keys: ['A1'] },
  }, records).rows;
  assert.equal(tariffOnly.length, 1);
  assert.equal(tariffOnly[0].v, '7.75');
  const ordered = w.consolidateOutputRows({
    name: 'Ordered', format: 'xlsx', repeatTypes: true, columns,
    consolidation: { mode: 'full', maxChars: 256, keys: ['A1', 'B1'] },
  }, records).rows;
  assert.equal(ordered.length, 2);
  assert.equal(ordered[0].t, '11111111');
  assert.equal(ordered[0].o, 'FR');

  const lightFit = w.consolidateOutputRows({
    name: 'LightFit', format: 'xlsx', repeatTypes: true, columns,
    consolidation: { mode: 'light', maxChars: 11, keys: ['A1', 'B1'] },
  }, records).rows;
  assert.equal(lightFit.length, 2);
  assert.equal(lightFit[0].g, 'AAAA / BBBB');

  const lightSplit = w.consolidateOutputRows({
    name: 'LightSplit', format: 'xlsx', repeatTypes: true, columns,
    consolidation: { mode: 'light', maxChars: 10, keys: ['A1', 'B1'] },
  }, records).rows;
  assert.equal(lightSplit.length, 3);
  assert.equal(lightSplit[0].g, 'AAAA');
  assert.equal(lightSplit[1].g, 'BBBB');
  assert.equal(lightSplit[0].v, '3.75');
  assert.equal(lightSplit[1].t, '11111111');

  const defaultGoods = [
    { id: 't', header: 'Tariff', headerRow: 1, headerCol: 'A', type: 'metier-tarifnr', options: { paint: { group: 'group', digits: 8 } } },
    { id: 'g', header: 'Goods', headerRow: 1, headerCol: 'B', type: 'metier-goods', options: { paint: { group: 'first' } } },
  ];
  const goodsSplit = w.consolidateOutputRows({
    name: 'GoodsLight', format: 'xlsx', repeatTypes: true, columns: defaultGoods,
    consolidation: { mode: 'light', maxChars: 10, keys: ['A1'] },
  }, [
    { t: '11111111', g: 'AAAA' },
    { t: '11111111', g: 'BBBB' },
  ]).rows;
  assert.equal(goodsSplit.length, 2);
  assert.equal(goodsSplit[0].g, 'AAAA');
  assert.equal(goodsSplit[1].g, 'BBBB');

  const badMode = w.validateOutputProfile({
    name: 'Bad', format: 'xlsx', repeatTypes: true,
    columns: [{ col: 'A', startRow: 1, header: 'HS', type: 'metier-tarifnr' }],
    consolidation: { mode: 'medium', maxChars: 256, keys: [] },
  });
  assert.equal(badMode.ok, true);
  assert.equal(badMode.profile.consolidation.mode, 'off');
});

test('a header in B3 can own a single cell in C3 without a row overflow', () => {
  const w = loadApp();
  const profile = {
    name: 'Side', format: 'xlsx', repeatTypes: true,
    consolidation: { mode: 'off', maxChars: 256, keys: [] },
    columns: [
      {
        id: 'hs', col: 'A', startRow: 5, headerRow: 5, headerCol: 'A',
        dataStartRow: 6, end: { mode: 'last' },
        header: 'Tariff', type: 'metier-tarifnr', source: { kind: 'client' },
      },
      {
        id: 'ref', col: 'C', startRow: 3, headerRow: 3, headerCol: 'B',
        dataStartRow: 3, dataEndRow: 3, end: { mode: 'fixed', row: 3 },
        header: 'Kundenreferenz:', type: 'metier-internal-reference',
        source: { kind: 'ask' },
      },
    ],
  };
  const checked = w.validateOutputProfile(profile);
  assert.equal(checked.ok, true, checked.errors.join('; '));
  const clientRows = Array.from({ length: 50 }, (_, i) => [String(1000 + i)]);
  const grid = w.renderOutputGrid(profile, clientRows, { hs: 0 }, { ref: 'SHIP-50' });
  assert.equal(grid.ok, true, grid.errors.join('; '));
  assert.equal(grid.errors.some(e => /do not fit/.test(e)), false);
  assert.equal(grid.rows[2][1], 'Kundenreferenz:');
  assert.equal(grid.rows[2][2], 'SHIP-50');
  assert.equal(grid.rows[4][0], 'Tariff');
  assert.equal(grid.rows[5][0], '00001000');
  assert.equal(grid.rows[54][0], '00001049');
  assert.equal(grid.rows[3][2], '');
  const again = w.renderOutputGrid(profile, clientRows, { hs: 0 }, { ref: 'SHIP-50' });
  assert.equal(again.rows[2][2], 'SHIP-50');

  const repeating = w.renderOutputGrid({
    name: 'Repeat', format: 'xlsx',
    columns: [{ id: 'hs', col: 'A', startRow: 1, header: 'HS Code', type: 'metier-tarifnr' }],
  }, [['1234'], ['8471300000']], { hs: 0 }, {});
  assert.equal(repeating.rows[0][0], 'HS Code');
  assert.equal(repeating.rows[1][0], '00001234');
  assert.equal(repeating.rows[2][0], '8471300000');

  const many = Array.from({ length: 50 }, (_, i) => [i < 6 ? '1111' : '2222', i < 6 ? 'FR' : 'DE']);
  const consolidated = w.renderOutputGrid({
    name: 'Trim', format: 'csv', csvSeparator: ';', repeatTypes: true,
    consolidation: { mode: 'full', maxChars: 256, keys: ['A1', 'B1'] },
    columns: [
      { id: 'hs', col: 'A', startRow: 1, headerRow: 1, headerCol: 'A', dataStartRow: 2, end: { mode: 'last' }, header: 'Tariff', type: 'metier-tarifnr', source: { kind: 'client' } },
      { id: 'og', col: 'B', startRow: 1, headerRow: 1, headerCol: 'B', dataStartRow: 2, end: { mode: 'last' }, header: 'Origin', type: 'metier-origins', source: { kind: 'client' } },
      { id: 'ref', col: 'E', startRow: 3, headerRow: 3, headerCol: 'D', dataStartRow: 3, dataEndRow: 3, end: { mode: 'fixed', row: 3 }, header: 'Kundenreferenz:', type: 'metier-internal-reference', source: { kind: 'ask' } },
    ],
  }, many, { hs: 0, og: 1 }, { ref: 'KEEP' });
  assert.equal(consolidated.ok, true, consolidated.errors.join('; '));
  assert.equal(consolidated.errors.some(e => /do not fit/.test(e)), false);
  assert.equal(consolidated.rows.length, 3);
  assert.equal(consolidated.rows[2][4], 'KEEP');
  assert.equal(consolidated.rows[1][0], '00001111');
  assert.equal(consolidated.rows[2][0], '00002222');
  const csv = w.buildOutputTable({
    name: 'Trim', format: 'csv', csvSeparator: ';', repeatTypes: true,
    consolidation: { mode: 'full', maxChars: 256, keys: ['A1', 'B1'] },
    columns: [
      { id: 'hs', col: 'A', startRow: 1, headerRow: 1, headerCol: 'A', dataStartRow: 2, end: { mode: 'last' }, header: 'Tariff', type: 'metier-tarifnr', source: { kind: 'client' } },
      { id: 'og', col: 'B', startRow: 1, headerRow: 1, headerCol: 'B', dataStartRow: 2, end: { mode: 'last' }, header: 'Origin', type: 'metier-origins', source: { kind: 'client' } },
    ],
  }, many, { hs: 0, og: 1 }, {});
  assert.equal(csv.text.split('\r\n').filter(line => /^;*$/.test(line)).length, 0);
  assert.equal(csv.text.split('\r\n').length, 3);
});

test('painted side-by-side cells save exact coordinates and reopen', () => {
  const w = loadApp();
  w.pfPaint.loadWorkbook(workbook('side-cell.xlsx'), 'side-cell.xlsx');
  const state = w.pfPaint.state();
  let header = state.headers.find(h => h.r === 2 && h.c === 1);
  if (!header) {
    header = { id: state.nextId++, r: 2, c: 1, label: 'Kundenreferenz:', type: '', source: 'client', fixedValue: '' };
    state.headers.push(header);
  }
  header.label = 'Kundenreferenz:';
  header.type = 'Internal reference';
  header.source = 'ask';
  state.blocks = state.blocks.filter(b => !(b.r1 === 2 && b.c1 === 2 && b.r2 === 2 && b.c2 === 2));
  state.blocks.push({ id: state.nextBid++, kind: 'dt', r1: 2, c1: 2, r2: 2, c2: 2, rel: false, links: { 2: header.id }, manual: true });
  const tariff = state.headers.find(h => h.label === 'Tariff');
  tariff.type = 'Tariff number';
  tariff.digits = 8;
  tariff.zeros = true;
  state.format = 'csv';
  state.csvSeparator = ';';
  state.encoding = 'windows-1252';
  state.consolidation = { mode: 'light', maxChars: 40, keys: ['A5', 'B5'] };
  const saved = w.pfPaint.profileForFile('SIDE');
  assert.equal(saved.ok, true, (saved.errors || []).join('; '));
  const ref = saved.profile.columns.find(c => c.header === 'Kundenreferenz:');
  assert.equal(ref.headerRow, 3);
  assert.equal(ref.headerCol, 'B');
  assert.equal(ref.col, 'C');
  assert.equal(ref.dataStartRow, 3);
  assert.equal(ref.dataEndRow, 3);
  assert.equal(ref.source.kind, 'ask');
  assert.equal(saved.profile.format, 'csv');
  assert.equal(saved.profile.consolidation.mode, 'light');
  assert.equal(saved.profile.consolidation.maxChars, 40);
  assert.deepEqual(saved.profile.consolidation.keys, ['A5', 'B5']);
  const json = w.exportOutputFormat(saved.profile);
  const other = loadApp();
  assert.equal(other.pfPaint.openProfileText(json), true);
  const again = other.pfPaint.state();
  assert.equal(again.format, 'csv');
  assert.equal(again.consolidation.mode, 'light');
  assert.equal(again.consolidation.maxChars, 40);
  assert.equal(again.headers.find(h => h.label === 'Kundenreferenz:').source, 'ask');
  const block = again.blocks.find(b => b.kind === 'dt' && b.r1 === 2 && b.c1 === 2 && b.r2 === 2 && b.c2 === 2);
  assert.ok(block);
  const clientRows = Array.from({ length: 50 }, () => ['1234', 'FR', 'Lamp', '1', '24/12/2026', 'n']);
  const grid = other.renderOutputGrid(saved.profile, clientRows, {}, { [ref.id]: 'ASKED' });
  assert.equal(grid.errors.some(e => /do not fit/.test(e)), false);
  assert.equal(grid.rows[2][1], 'Kundenreferenz:');
  assert.equal(grid.rows[2][2], 'ASKED');
});

test('a header zone assigns every non-header cell and skips other headers', () => {
  const w = loadApp();
  w.pfPaint.loadWorkbook(workbook('side-cell.xlsx'), 'side-cell.xlsx');
  const state = w.pfPaint.state();
  let header = state.headers.find(h => h.r === 2 && h.c === 1);
  if (!header) {
    header = { id: state.nextId++, r: 2, c: 1, label: 'Kundenreferenz:', type: 'Internal reference', source: 'ask', fixedValue: '' };
    state.headers.push(header);
  }
  const zone = { r1: 1, r2: 3, c1: 0, c2: 2 };
  const cells = w.pfPaint.assignableCells(zone);
  assert.deepEqual(Array.from(cells, x => x.r + ':' + x.c).sort(), ['1:0', '1:1', '1:2', '2:0', '2:2', '3:0', '3:1', '3:2']);
  assert.equal(cells.some(x => state.headers.some(h => h.r === x.r && h.c === x.c)), false);
  w.pfPaint.assignHeaderData(header.id, zone, false);
  const owned = [];
  for (const b of state.blocks) {
    if (b.kind !== 'dt') continue;
    for (let r = b.r1; r <= b.r2; r++) for (let c = b.c1; c <= b.c2; c++) {
      if (b.links[c] === header.id) owned.push(r + ':' + c);
    }
  }
  assert.deepEqual(owned.sort(), ['1:0', '1:1', '1:2', '2:0', '2:2', '3:0', '3:1', '3:2']);
  assert.equal(state.headers.some(h => h.r === 2 && h.c === 1), true);
  assert.equal(state.headers.some(h => h.r === 4 && h.c === 1), true);

  const fresh = loadApp();
  fresh.pfPaint.loadWorkbook(workbook('side-cell.xlsx'), 'side-cell.xlsx');
  const again = fresh.pfPaint.state();
  let ref = again.headers.find(h => h.r === 2 && h.c === 1);
  if (!ref) {
    ref = { id: again.nextId++, r: 2, c: 1, label: 'Kundenreferenz:', type: 'Internal reference', source: 'ask', fixedValue: '' };
    again.headers.push(ref);
  }
  fresh.pfPaint.assignHeaderData(ref.id, { r1: 2, r2: 2, c1: 1, c2: 2 }, true, { r: 2, c: 2 });
  const ownedRight = [];
  for (const b of again.blocks) {
    if (b.kind !== 'dt') continue;
    for (let r = b.r1; r <= b.r2; r++) for (let c = b.c1; c <= b.c2; c++) {
      if (b.links[c] === ref.id) ownedRight.push(r + ':' + c);
    }
  }
  assert.deepEqual(ownedRight.sort(), ['2:2', '2:3', '2:4', '2:5']);
});

test('unlimited assign keeps one open range and no fixed leftover on that column', () => {
  const w = loadApp();
  w.pfPaint.loadWorkbook(workbook('post-livraison.xlsx'), 'post-livraison.xlsx');
  const state = w.pfPaint.state();
  const header = state.headers.find(h => h.label === 'Customs Code CH');
  assert.ok(header);
  const endRow = header.r + 6;
  w.pfPaint.assignHeaderData(header.id, { r1: header.r, r2: endRow, c1: header.c, c2: header.c }, true, { r: endRow, c: header.c });
  const own = [];
  for (const b of state.blocks) {
    if (b.kind !== 'dt') continue;
    if (header.c < b.c1 || header.c > b.c2) continue;
    if (b.links[header.c] !== header.id) continue;
    own.push(b);
  }
  assert.ok(own.length);
  assert.equal(own.some(b => !b.rel && !b.unlim), false);
  const neighborStops = state.blocks.filter(b => b.kind === 'dt' && b.c1 === 0 && b.c2 === 0 && !b.rel && !b.unlim && b.r2 === endRow);
  assert.equal(neighborStops.length, 0);
});

test('assigning highlighted cells leaves every other column on its own header', () => {
  const w = loadApp();
  w.pfPaint.loadWorkbook(workbook('post-livraison.xlsx'), 'post-livraison.xlsx');
  const state = w.pfPaint.state();
  const header = state.headers.find(h => h.label === 'Customs Code CH');
  const left = state.headers.find(h => h.c === header.c - 1 && h.r === header.r);
  const right = state.headers.find(h => h.c === header.c + 1 && h.r === header.r);
  const ownerAt = (r, c) => {
    for (const b of state.blocks) {
      if (b.kind !== 'dt' || r < b.r1 || r > b.r2 || c < b.c1 || c > b.c2) continue;
      if (b.links[c]) return b.links[c];
    }
    return null;
  };
  const sampleRow = header.r + 3;
  const leftBefore = ownerAt(sampleRow, left.c);
  const rightBefore = ownerAt(sampleRow, right.c);
  const belowBefore = ownerAt(header.r + 20, header.c);
  w.pfPaint.assignHeaderData(header.id, { r1: header.r + 1, r2: header.r + 6, c1: header.c, c2: header.c }, false, { r: header.r + 6, c: header.c });
  assert.equal(ownerAt(sampleRow, header.c), header.id);
  assert.equal(ownerAt(sampleRow, left.c), leftBefore);
  assert.equal(ownerAt(sampleRow, right.c), rightBefore);
  assert.equal(ownerAt(header.r + 20, header.c), belowBefore);
  assert.equal(ownerAt(left.c === 0 ? sampleRow : sampleRow, left.c), left.id);
});

test('older profile files without the new settings still open and render', () => {
  const w = loadApp();
  w.pfPaint.loadWorkbook(workbook('paint-feedback.xlsx'), 'paint-feedback.xlsx');
  const tariff = w.pfPaint.state().headers.find(h => h.label === 'Tariff');
  tariff.type = 'Tariff number';
  tariff.digits = 8;
  tariff.zeros = true;
  const saved = w.pfPaint.profileForFile('LEGACY');
  assert.equal(saved.ok, true, (saved.errors || []).join('; '));
  const legacy = JSON.parse(w.exportOutputFormat(saved.profile));
  delete legacy.consolidation;
  delete legacy.layout.consolidation;
  delete legacy.layout.format;
  delete legacy.layout.csvSeparator;
  delete legacy.layout.encoding;
  legacy.format = 'xlsx';
  legacy.csvSeparator = ';';
  legacy.encoding = 'windows-1252';
  legacy.columns.forEach(col => {
    delete col.headerRow;
    delete col.headerCol;
    delete col.dataStartRow;
    delete col.dataEndRow;
  });
  const other = loadApp();
  assert.equal(other.pfPaint.openProfileText(JSON.stringify(legacy)), true);
  assert.equal(other.pfPaint.state().format, 'xlsx');
  assert.equal(other.pfPaint.state().headers.find(h => h.label === 'Tariff').type, 'Tariff number');
  const grid = other.renderOutputGrid({
    name: 'LegacyEngine', format: 'xlsx',
    columns: [{ id: 'hs', col: 'A', startRow: 2, header: 'HS Code', type: 'metier-tarifnr' }],
  }, [['1234'], ['99']], { hs: 0 }, {});
  assert.equal(grid.rows[1][0], 'HS Code');
  assert.equal(grid.rows[2][0], '00001234');
  assert.equal(grid.rows[3][0], '00000099');
  const grouped = other.consolidateOutputRows({
    name: 'Painted', format: 'xlsx', repeatTypes: true,
    columns: [
      { id: 'a', type: 'metier-tarifnr', options: { paint: { group: 'group', digits: 8 } } },
      { id: 'v', type: 'metier-value', options: { paint: { group: 'sum', decimals: 2 } } },
    ],
  }, [
    { a: '11111111', v: '1.50' },
    { a: '11111111', v: '2.25' },
  ]).rows;
  assert.equal(grouped.length, 1);
  assert.equal(grouped[0].v, '3.75');
});
