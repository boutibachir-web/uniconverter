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
