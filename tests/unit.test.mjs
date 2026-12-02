import { test, before } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { createRequire } from 'node:module';
import { fileURLToPath } from 'node:url';
import { loadApp, bytes, sheetBuffer } from './load-app.mjs';
import { frenchHits, readBaseline, compareHits, isFrenchUi } from '../scripts/check-english.mjs';

const require = createRequire(import.meta.url);
const XLSX = require('xlsx');

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');

let w;

before(() => {
  w = loadApp();
});

test('1.234 is a decimal, and a comma is not a thousands separator', () => {
  assert.equal(w.fmtNumStr('1.234'), 1.234);
  assert.equal(w.fmtNumStr('1,234'), 1.234);
  assert.equal(w.fmtNumStr('1.234,56'), 1.234);
  assert.equal(w.fmtNumStr(12.5), 12.5);
  assert.equal(w.fmtNumStr(''), '');
});

test('parseFile keeps the text 1.234 as the number 1.234', () => {
  const parsed = w.parseFile(bytes('Amount\n1.234\n'), 'amounts.csv');
  assert.equal(w.fmtNumStr(parsed.rows[0][0]), 1.234);
  assert.notEqual(w.fmtNumStr(parsed.rows[0][0]), 1234);
});

test('a file with 201 columns is parsed', () => {
  const headers = Array.from({ length: 201 }, (_, i) => `C${i + 1}`);
  const parsed = w.parseFile(bytes(headers.join(',') + '\n' + headers.map(() => '1').join(',') + '\n'), 'wide.csv');
  assert.equal(parsed.headers.length, 201);
  assert.equal(parsed.rows.length, 1);
});

test('amount and weight headers are not auto-assigned on the mapping screen', () => {
  const parsed = w.parseFile(bytes('amount,gross weight,net weight\n10,2,1\n'), 'weights.csv');
  w.localStorage.clear();
  w.S.files = [{ name: 'weights.csv', headers: parsed.headers, rows: parsed.rows, ext: 'csv' }];
  w.S.mapping = {};
  w.S.isConsignment = false;
  w.S.selectedProfile = w.OUTPUT_PROFILES.find(p => p.id === 'CH');
  w.goMapping();
  assert.equal(Object.keys(w.S.mapping).length, 0);
  assert.equal(w.document.getElementById('ph-mapping').classList.contains('active'), true);
});

test('consignment goods items match price and mass by header name', () => {
  const ab = sheetBuffer([
    ['Article Description', 'Total Price', 'Total Gross Mass', 'Total Net Mass', 'Commodity Code', 'Country of Origin'],
    ['Lamp', 10, 2, 1, '94051000', 'CN'],
  ], 'GoodsItems');
  const fd = { name: 'tms.xlsx', arrayBuffer: ab };
  const { C, dataRows } = w.readGoodsItemsSheet(fd);
  assert.equal(dataRows.length, 1);
  assert.equal(C.totalPrice, 1);
  assert.equal(C.totalGrossMass, 2);
  assert.equal(C.totalNetMass, 3);
  assert.equal(w.defaultSheet(ab), 'GoodsItems');
  assert.equal(w.isConsignmentFile('plain.xlsx', ab), true);
  assert.equal(w.isConsignmentFile('consign-export.csv', new ArrayBuffer(0)), true);
  assert.equal(w.isConsignmentFile('invoice.csv', new ArrayBuffer(0)), false);
});

test('header row detection skips a title line', () => {
  const idx = w.detectHeaderRow([
    ['Packing list'],
    ['HS Code', 'Origin', 'Amount'],
    [84713000, 'CN', 10],
  ]);
  assert.equal(idx, 1);
});

test('HS codes are padded to 8 digits and a leading quote is removed', () => {
  assert.equal(w.formatHsCode('1234'), '00001234');
  assert.equal(w.formatHsCode("'84713000"), '84713000');
  assert.equal(w.formatHsCode('8471300000'), '8471300000');
});

test('preference resolves yes/no, 1/0, and EU origin', () => {
  assert.equal(w.resolvePR('yes', 'yesno', ''), 1);
  assert.equal(w.resolvePR('non', 'yesno', ''), 0);
  assert.equal(w.resolvePR('1', '10', ''), 1);
  assert.equal(w.resolvePR('0', '10', ''), 0);
  assert.equal(w.resolvePR('', 'eu', 'DE'), 1);
  assert.equal(w.resolvePR('', 'eu', 'CN'), 0);
  assert.equal(w.resolvePR('', 'all0', 'DE'), 0);
});

test('text sanitising and header normalisation', () => {
  assert.equal(w.sanitizeText('äöü'), 'aeoeue');
  assert.equal(w.sanitizeText('café'), 'cafe');
  assert.equal(w.norm('HS_Code'), 'hs code');
  assert.equal(w.cleanHeaderName('Name_x000D_\n'), 'Name');
  assert.equal(w.isFormula('=A1'), true);
  assert.equal(w.isFormula('A1'), false);
});

test('CP1252 encoding maps the euro sign and replaces unknown characters', () => {
  const euro = w.toCP1252('€');
  assert.equal(euro[0], 0x80);
  const eAcute = w.toCP1252('é');
  assert.equal(eAcute[0], 0xE9);
  assert.equal(w.toCP1252('あ')[0], 0x3F);
});

test('input CSV is UTF-8 only with a BOM, and a CP1252 euro byte is not decoded', () => {
  const asFile = raw => raw.buffer.slice(raw.byteOffset, raw.byteOffset + raw.byteLength);
  const cell = (raw, name) => String(w.parseFile(asFile(raw), name).rows[0][0]);
  const utf8 = new Uint8Array([
    0x4E, 0x61, 0x6D, 0x65, 0x2C, 0x51, 0x74, 0x79, 0x0A,
    0x63, 0x61, 0x66, 0xC3, 0xA9, 0x2C, 0x31, 0x0A,
  ]);
  const bom = new Uint8Array([0xEF, 0xBB, 0xBF, ...utf8]);
  const cp1252 = new Uint8Array([
    0x4E, 0x61, 0x6D, 0x65, 0x2C, 0x51, 0x74, 0x79, 0x0A,
    0x63, 0x61, 0x66, 0xE9, 0x2C, 0x31, 0x0A,
  ]);
  const euro = new Uint8Array([0x4E, 0x2C, 0x51, 0x0A, 0x80, 0x2C, 0x31, 0x0A]);
  assert.equal(cell(utf8, 'utf8.csv'), 'caf\u00c3\u00a9');
  assert.equal(cell(bom, 'bom.csv'), 'café');
  assert.equal(cell(cp1252, 'cp.csv'), 'café');
  assert.equal(cell(euro, 'euro.csv').charCodeAt(0), 0x80);
  assert.notEqual(cell(euro, 'euro.csv'), '€');
});

test('saved profiles match column names and stay in localStorage', () => {
  w.localStorage.clear();
  const headers = ['HS Code', 'Amount'];
  w.S.files = [{ name: 'invoice_2024.csv', headers, ext: 'csv', sheetName: 'Sheet1' }];
  w.S.mapping = { Tarifnummer: { colIndex: 0, skipped: false } };
  w.S.selectedSheet = null;
  w.saveProfile('Broker');
  const stored = JSON.parse(w.localStorage.getItem('ld_profiles_v1'));
  assert.equal(stored.length, 1);
  assert.equal(stored[0].mapping.Tarifnummer, 'HS Code');
  assert.equal(stored[0].name, 'Broker');

  const applied = w.applyProfileData(stored[0].mapping, ['Notes', 'HS Code']);
  assert.equal(applied.Tarifnummer.colIndex, 1);

  w.S.files = [{ name: 'invoice_2024.csv', headers, ext: 'csv' }];
  assert.equal(w.bestProfile(headers).p.name, 'Broker');
  w.S.files = [{ name: 'invoice_2024.csv', headers: ['Amount', 'HS Code'], ext: 'csv' }];
  assert.equal(w.bestProfile(['Amount', 'HS Code']), null);

  for (let i = 0; i < 30; i++) w.saveProfile('P' + i);
  assert.equal(JSON.parse(w.localStorage.getItem('ld_profiles_v1')).length, 25);
});

test('consolidation sums amounts for the same tariff, origin, and preference', () => {
  w.S.selectedProfile = w.OUTPUT_PROFILES.find(p => p.id === 'CH');
  w.S.profileSettings = {};
  const blank = () => Array(21).fill('');
  const a = blank();
  const b = blank();
  a[2] = 1; a[4] = '84713000'; a[5] = 'A1'; a[7] = '1'; a[8] = 'CN'; a[9] = 'Lamp'; a[10] = 10; a[12] = 2; a[13] = 1;
  b[2] = 0; b[4] = '84713000'; b[5] = 'A2'; b[7] = '1'; b[8] = 'CN'; b[9] = 'Bulb'; b[10] = 2.5; b[12] = 1; b[13] = 0.5;
  const other = blank();
  other[4] = '11111111'; other[7] = '0'; other[8] = 'US'; other[9] = 'Box'; other[10] = 9;
  const rows = w.consolidateRows([a, b, other], 'full');
  assert.equal(rows.length, 2);
  const grouped = rows.find(r => r[4] === '84713000');
  assert.equal(grouped[10], 12.5);
  assert.equal(grouped[12], 3);
  assert.match(String(grouped[9]), /Lamp/);
  assert.match(String(grouped[9]), /Bulb/);
});

test('HS lookup reads the reference sheet by column name', () => {
  const ab = sheetBuffer([
    ['Customer BU', 'SKU', 'HS Code', 'Description', 'Key'],
    ['543032', 'ABC', '84713000', 'Laptop', 'K9'],
  ]);
  w.S.hsDb = w.parseHsDb(ab);
  w.S.hsBU = '543032';
  assert.equal(JSON.stringify(w.lookupHs('ABC', '')), JSON.stringify({ hs: '84713000', tnKey: 'K9' }));
  assert.equal(w.lookupHs('missing', 'nope'), null);
  assert.equal(w.hsValidate('123'), 'HS code must be 8–10 digits (got 3).');
  assert.equal(w.hsValidate('84713000'), null);
});

test('output profiles on this branch are the built-in country list', () => {
  const ids = w.OUTPUT_PROFILES.map(p => p.id);
  assert.equal(JSON.stringify(ids), JSON.stringify(['CH', 'DE', 'NL', 'PL', 'AT', 'BE']));
  assert.equal(JSON.stringify(w.OUTPUT_PROFILES.filter(p => p.ready).map(p => p.id)), JSON.stringify(['CH', 'DE']));
  assert.equal(w.LD_HEADER_TITLES.length, 21);
  assert.equal(w.DBH_HEADERS.length, 16);
});

test('the English check flags French UI and allows German customs labels', () => {
  assert.equal(isFrenchUi('Währung'), false);
  assert.equal(isFrenchUi('Anzahl'), false);
  assert.equal(isFrenchUi('Drop your file.'), false);
  assert.equal(isFrenchUi('Référence expédition'), true);
  assert.equal(isFrenchUi('Veuillez choisir un fichier'), true);

  const sample = '<p>Währung</p><input placeholder="Référence expédition"><script>showErr("enregistrer le fichier");</script>';
  const hits = frenchHits(sample);
  assert.deepEqual(hits, ['Référence expédition', 'enregistrer le fichier']);

  const html = fs.readFileSync(path.join(root, 'index.html'), 'utf8');
  const baseline = readBaseline(fs.readFileSync(path.join(root, 'scripts', 'french-ui-baseline.txt'), 'utf8'));
  const { added, removed } = compareHits(frenchHits(html), baseline);
  assert.deepEqual(added, []);
  assert.deepEqual(removed, []);
});

// Values built inside index.html belong to the page, so deepEqual rejects them
// even when every cell matches. Compare the JSON text instead.
function same(actual, expected) {
  assert.equal(JSON.stringify(actual), JSON.stringify(expected));
}

function workbook(sheets) {
  const wb = XLSX.utils.book_new();
  for (const [name, rows] of Object.entries(sheets)) {
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(rows), name);
  }
  const out = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
  return out.buffer.slice(out.byteOffset, out.byteOffset + out.byteLength);
}

function withTariff(name, extra) {
  let profile = w.blankOutputProfile(name);
  const placed = w.placeOutputBlock(profile, Object.assign({
    col: 'A', startRow: 1, header: 'HS Code', type: 'metier-tarifnr',
  }, extra || {}));
  assert.equal(placed.ok, true, placed.error);
  return placed.profile;
}

test('output format field types are explicit and tariff number is required', () => {
  const types = w.outputFormatFieldTypes();
  assert.equal(types.length, 16);
  types.forEach(t => assert.equal(t.id.startsWith('metier-'), true, t.id));
  const byId = Object.fromEntries(types.map(t => [t.id, t]));
  assert.equal(byId['metier-tarifnr'].token, 'tarifnr');
  assert.equal(byId['metier-tarifnr-key'].token, 'tarifnrKey');
  assert.equal(byId['metier-origins'].token, 'origins');
  assert.equal(byId['metier-quantities'].token, 'quantities');
  assert.equal(byId['metier-tarifnr'].label, 'Tariff number');
  assert.equal(byId['metier-other'].once, false);
  types.filter(t => t.id !== 'metier-other').forEach(t => assert.equal(t.once, true, t.id));

  const used = types.filter(t => t.consolidate).map(t => t.id).sort();
  same(used, [
    'metier-article', 'metier-goods', 'metier-gross-weight', 'metier-net-weight',
    'metier-origins', 'metier-preference', 'metier-quantities', 'metier-tarifnr',
    'metier-tarifnr-key', 'metier-value',
  ].sort());
  ['metier-currency', 'metier-invoice-number', 'metier-packages', 'metier-internal-reference', 'metier-invoice-date', 'metier-other']
    .forEach(id => assert.equal(byId[id].consolidate, false, id));

  const missing = w.validateOutputProfile(w.blankOutputProfile('Bare'));
  assert.equal(missing.ok, false);
  assert.ok(missing.errors.includes('Tariff number is required on the profile.'));

  const ready = w.validateOutputProfile(withTariff('Ready'));
  assert.equal(ready.ok, true, ready.errors.join('; '));

  const second = w.placeOutputBlock(ready.profile, {
    col: 'B', startRow: 1, header: 'HS again', type: 'metier-tarifnr',
  });
  assert.equal(second.ok, false);
  assert.equal(second.error, 'Tariff number is already used.');
  assert.equal(second.profile.columns.length, 1);

  let other = w.placeOutputBlock(ready.profile, {
    id: 'o1', col: 'B', startRow: 1, header: 'Note', type: 'metier-other',
  });
  other = w.placeOutputBlock(other.profile, {
    id: 'o2', col: 'C', startRow: 1, header: 'Note 2', type: 'metier-other',
  });
  assert.equal(other.ok, true, other.error);
  assert.equal(other.profile.columns.filter(c => c.type === 'metier-other').length, 2);
});

test('blocks cannot share a cell, and a refused move stays put', () => {
  let profile = withTariff('Park', { id: 'hs', col: 'A', startRow: 10, end: { mode: 'last' } });
  const blocked = w.placeOutputBlock(profile, {
    col: 'A', startRow: 12, header: 'Origin', type: 'metier-origins', end: { mode: 'last' },
  });
  assert.equal(blocked.ok, false);
  assert.equal(blocked.error, 'These cells are already used.');
  assert.equal(blocked.profile.columns.length, 1);

  const beside = w.placeOutputBlock(profile, {
    id: 'origin', col: 'B', startRow: 10, header: 'Origin', type: 'metier-origins',
  });
  assert.equal(beside.ok, true, beside.error);
  profile = beside.profile;

  const moved = w.moveOutputBlock(profile, 'origin', { col: 'A', startRow: 15 });
  assert.equal(moved.ok, false);
  assert.equal(moved.error, 'These cells are already used.');
  assert.equal(moved.profile.columns.find(c => c.id === 'origin').col, 'B');
  assert.equal(moved.profile.columns.find(c => c.id === 'origin').startRow, 10);

  const upper = w.placeOutputBlock(profile, {
    id: 'desc', col: 'A', startRow: 1, header: 'Goods', type: 'metier-goods',
    end: { mode: 'fixed', row: 3 },
  });
  assert.equal(upper.ok, true, upper.error);
  const overlapEnd = w.placeOutputBlock(upper.profile, {
    col: 'A', startRow: 3, header: 'Value', type: 'metier-value', end: { mode: 'fixed', row: 4 },
  });
  assert.equal(overlapEnd.ok, false);
  const below = w.placeOutputBlock(upper.profile, {
    col: 'C', startRow: 4, header: 'Value', type: 'metier-value', end: { mode: 'last' },
  });
  assert.equal(below.ok, true, below.error);

  const freed = w.removeOutputBlock(profile, 'hs');
  assert.equal(freed.ok, true);
  const taken = w.placeOutputBlock(freed.profile, {
    col: 'A', startRow: 10, header: 'Origin moved', type: 'metier-preference',
  });
  assert.equal(taken.ok, true, taken.error);

  let fixed = w.blankOutputProfile('Fixed');
  fixed.fixedRows = [['TYP', 'VZA'], ['SEND', 'Kunde']];
  fixed = w.normalizeOutputProfile(fixed);
  const onHeader = w.placeOutputBlock(fixed, {
    col: 'A', startRow: 2, header: 'HS Code', type: 'metier-tarifnr',
  });
  assert.equal(onHeader.ok, false);
  assert.equal(onHeader.error, 'These cells are already used.');
  const under = w.placeOutputBlock(fixed, {
    col: 'A', startRow: 3, header: 'HS Code', type: 'metier-tarifnr',
  });
  assert.equal(under.ok, true, under.error);
});

test('tariff numbers gain leading zeros and a longer code is not cut', () => {
  const on = opts => w.applyOutputField('metier-tarifnr', opts.raw, { restoreLeadingZeros: opts.restore !== false });
  assert.equal(on({ raw: '1234' }).value, w.formatHsCode('1234'));
  assert.equal(on({ raw: '1234' }).value, '00001234');
  assert.equal(on({ raw: '8471300000' }).value, '8471300000');
  assert.equal(on({ raw: '123456789012' }).value, '123456789012');
  assert.equal(on({ raw: '123456789012' }).value.length, 12);
  assert.equal(on({ raw: '123456789012' }).error, w.hsValidate('123456789012'));

  const off = w.applyOutputField('metier-tarifnr', '1234', { restoreLeadingZeros: false });
  assert.equal(off.value, '1234');
  assert.equal(off.error, 'HS code must be 8–10 digits (got 4).');
  const ten = w.applyOutputField('metier-tarifnr', '8471300000', { restoreLeadingZeros: false });
  assert.equal(ten.value, '8471300000');
  assert.equal(ten.error, null);
  const quoted = w.applyOutputField('metier-tarifnr', "'123456789012", { restoreLeadingZeros: false });
  assert.equal(quoted.value, '123456789012');

  const empty = w.applyOutputField('metier-tarifnr', '  ', {});
  assert.equal(empty.value, '');
  assert.equal(empty.error, 'HS code is required.');

  assert.equal(w.applyOutputField('metier-origins', 'de').value, 'DE');
  assert.equal(w.applyOutputField('metier-origins', 'ä').value, w.sanitizeText('ä').toUpperCase());
  assert.equal(w.applyOutputField('metier-goods', 'café').value, w.sanitizeText('café'));
  assert.equal(w.applyOutputField('metier-other', 'café').value, 'café');
  assert.equal(w.applyOutputField('metier-value', '1,234').value, w.fmtNumStr('1,234'));
  assert.equal(w.applyOutputField('metier-value', '1.5', { decimal: false }).value, 1.5);
  assert.equal(w.applyOutputField('metier-currency', 'usd').value, 'USD');
  assert.equal(w.applyOutputField('metier-invoice-date', '2024-06-15').value, '15.06.2024');
  assert.equal(w.resolvePR('yes', 'yesno', ''), 1);
  assert.equal(w.applyOutputField('metier-preference', 'yes', { mode: 'yesno', yesValue: 300, noValue: 100 }).value, 300);
  assert.equal(w.applyOutputField('metier-preference', 'no', { mode: 'yesno', yesValue: 300, noValue: 100 }).value, 100);
  assert.equal(w.applyOutputField('metier-preference', '', { mode: 'eu' }, { origin: 'DE' }).value, 1);
  assert.equal(w.applyOutputField('metier-preference', '', { mode: 'eu' }, { origin: 'CN' }).value, 0);
});

test('a model file with several sheets is refused before placement', () => {
  same(w.rejectMultiSheetModel(['Lines', 'Notes']), {
    ok: false,
    message: 'This file has several sheets. Use a file with a single sheet.',
  });
  assert.equal(w.rejectMultiSheetModel(['Lines']).ok, true);

  const many = workbook({ Lines: [['HS'], ['1']], Notes: [['A'], ['B']] });
  same(w.checkModelFile(many), {
    ok: false,
    message: 'This file has several sheets. Use a file with a single sheet.',
  });
  const one = workbook({ Lines: [['HS Code'], ['84713000']] });
  assert.equal(w.checkModelFile(one).ok, true);

  const parsed = w.parseFile(many, 'two.xlsx');
  assert.equal(parsed.headers[0], 'HS');
  assert.equal(parsed.rows.length, 1);
});

test('a placed profile renders cells, CSV, and a workbook', () => {
  let profile = w.blankOutputProfile('ACME');
  profile.format = 'csv';
  profile.csvSeparator = ';';
  profile.encoding = 'windows-1252';
  profile.fixedRows = [['TYP', 'VZA']];
  profile = w.placeOutputBlock(profile, {
    id: 'hs', col: 'A', startRow: 2, header: 'HS Code', type: 'metier-tarifnr',
  }).profile;
  profile = w.placeOutputBlock(profile, {
    id: 'note', col: 'B', startRow: 2, header: 'Note', type: 'metier-other',
    source: { kind: 'fixed', value: '€' },
  }).profile;
  profile = w.placeOutputBlock(profile, {
    id: 'cur', col: 'C', startRow: 2, header: 'Currency', type: 'metier-currency',
    source: { kind: 'ask' },
  }).profile;

  const grid = w.renderOutputGrid(profile, [['1234'], ['8471300000'], ['']], { hs: 0 }, { cur: 'usd' });
  assert.equal(grid.ok, false);
  assert.equal(grid.rows[0][0], 'TYP');
  assert.equal(grid.rows[0][1], 'VZA');
  assert.equal(grid.rows[1][0], 'HS Code');
  assert.equal(grid.rows[2][0], '00001234');
  assert.equal(grid.rows[3][0], '8471300000');
  assert.equal(grid.rows[2][1], '€');
  assert.equal(grid.rows[3][2], 'USD');
  assert.equal(grid.cellErrors.some(e => e.row === 5 && e.error === 'HS code is required.'), true);

  const csv = w.buildOutputTable(profile, [['84713000']], { hs: 0 }, { cur: 'usd' });
  assert.equal(csv.ok, true, csv.errors.join('; '));
  assert.equal(csv.text.split('\r\n')[1], 'HS Code;Note;Currency');
  assert.ok(csv.text.includes('84713000;€;USD'));
  const euroAt = csv.text.indexOf('€');
  // The euro sign is one character; CP1252 stores it as byte 0x80.
  const prefix = new TextEncoder().encode(csv.text.slice(0, euroAt));
  assert.equal(csv.bytes[prefix.length], 0x80);

  profile.encoding = 'utf-8';
  profile.csvSeparator = ',';
  const utf = w.buildOutputTable(profile, [['84713000']], { hs: 0 }, { cur: 'usd' });
  assert.equal(utf.bytes[0], 0xEF);
  assert.equal(utf.bytes[1], 0xBB);
  assert.equal(utf.bytes[2], 0xBF);
  assert.equal(new TextDecoder().decode(utf.bytes).includes('84713000,€,USD'), true);

  profile.format = 'xlsx';
  const xlsx = w.buildOutputTable(profile, [['1234']], { hs: 0 }, { cur: 'EUR' });
  const readBack = XLSX.read(xlsx.bytes, { type: 'array' });
  const aoa = XLSX.utils.sheet_to_json(readBack.Sheets.Output, { header: 1, raw: false, defval: '' });
  assert.equal(aoa[2][0], '00001234');

  profile.format = 'xls';
  const xls = w.buildOutputTable(profile, [['1234']], { hs: 0 }, { cur: 'EUR' });
  const xlsBook = XLSX.read(xls.bytes, { type: 'array' });
  const xlsRows = XLSX.utils.sheet_to_json(xlsBook.Sheets.Output, { header: 1, raw: false, defval: '' });
  assert.equal(xlsRows[2][0], '00001234');
});

test('output formats are stored apart from column mappings', () => {
  w.localStorage.setItem('ld_profiles_v1', JSON.stringify([{ id: 1, name: 'keep me', mapping: {} }]));
  w.localStorage.removeItem('ld_output_formats_v1');

  const rejected = w.saveOutputFormat(w.blankOutputProfile('No tariff'));
  assert.equal(rejected.ok, false);
  assert.equal(w.localStorage.getItem('ld_output_formats_v1'), null);

  let first = withTariff('ACME');
  first.columns[0].header = 'Tariff';
  const saved = w.saveOutputFormat(first);
  assert.equal(saved.ok, true, saved.errors.join('; '));
  assert.equal(w.loadOutputFormats().length, 1);
  assert.equal(w.loadOutputFormats()[0].name, 'ACME');
  assert.equal(JSON.parse(w.localStorage.getItem('ld_profiles_v1'))[0].name, 'keep me');

  let renamed = withTariff('ACME');
  renamed.columns[0].header = 'Code';
  w.saveOutputFormat(renamed);
  const stored = w.loadOutputFormats();
  assert.equal(stored.length, 1);
  assert.equal(stored[0].columns[0].header, 'Code');

  for (let i = 0; i < 30; i++) w.saveOutputFormat(withTariff('Fmt ' + i));
  const capped = JSON.parse(w.localStorage.getItem('ld_output_formats_v1'));
  assert.equal(capped.length, 25);
  assert.equal(capped[0].name, 'Fmt 29');
  assert.equal(capped.some(p => p.name === 'Fmt 0'), false);

  const json = w.exportOutputFormat(capped[0]);
  const imported = w.importOutputFormat(json);
  assert.equal(imported.ok, true, imported.errors.join('; '));
  assert.equal(imported.profile.name, 'Fmt 29');
  assert.equal(imported.profile.columns[0].type, 'metier-tarifnr');
  assert.equal(imported.profile.columns[0].options.restoreLeadingZeros, true);
  assert.equal(w.importOutputFormat('{').ok, false);
  assert.equal(w.importOutputFormat('[]').errors[0], 'This file is not an output profile.');
  const noTariff = w.importOutputFormat(JSON.stringify({ name: 'Empty', columns: [] }));
  assert.equal(noTariff.ok, false);
  assert.ok(noTariff.errors.includes('Tariff number is required on the profile.'));
  assert.equal(JSON.parse(w.localStorage.getItem('ld_profiles_v1'))[0].name, 'keep me');
});

test('consolidation uses the customs fields and still runs without the optional ones', () => {
  w.S.selectedProfile = w.OUTPUT_PROFILES.find(p => p.id === 'CH');
  w.S.profileSettings = {};
  let profile = w.blankOutputProfile('Group');
  const cols = [
    ['t', 'A', 'metier-tarifnr', 'HS'],
    ['a', 'B', 'metier-article', 'Article'],
    ['o', 'C', 'metier-origins', 'Origin'],
    ['pr', 'D', 'metier-preference', 'Preference'],
    ['g', 'E', 'metier-goods', 'Goods'],
    ['v', 'F', 'metier-value', 'Value'],
    ['c', 'G', 'metier-currency', 'Currency'],
  ];
  for (const [id, col, type, header] of cols) {
    const placed = w.placeOutputBlock(profile, { id, col, startRow: 1, header, type });
    assert.equal(placed.ok, true, placed.error);
    profile = placed.profile;
  }
  const grouped = w.consolidateOutputRows(profile, [
    { t: '84713000', a: 'A1', o: 'CN', pr: 1, g: 'Lamp', v: 10, c: 'USD' },
    { t: '84713000', a: 'B2', o: 'CN', pr: 1, g: 'Bulb', v: 2.5, c: 'EUR' },
    { t: '11111111', a: 'C3', o: 'US', pr: 0, g: 'Box', v: 9, c: 'USD' },
  ], 'full');
  assert.equal(grouped.rows.length, 2);
  const lamp = grouped.rows.find(r => r.t === '84713000');
  assert.equal(lamp.v, 12.5);
  assert.match(String(lamp.g), /Lamp/);
  assert.match(String(lamp.g), /Bulb/);
  assert.equal(lamp.a, '');
  assert.equal(lamp.c, 'USD');

  let amounts = w.blankOutputProfile('Amounts');
  amounts = w.placeOutputBlock(amounts, { id: 't', col: 'A', startRow: 1, header: 'HS', type: 'metier-tarifnr' }).profile;
  amounts = w.placeOutputBlock(amounts, { id: 'v', col: 'B', startRow: 1, header: 'Value', type: 'metier-value' }).profile;
  const summed = w.consolidateOutputRows(amounts, [
    { t: '84713000', v: 1 },
    { t: '84713000', v: 2 },
  ], 'full');
  assert.equal(summed.rows.length, 1);
  assert.equal(summed.rows[0].v, 3);
  assert.equal(summed.skipped, 0);

  const skipped = w.consolidateOutputRows(amounts, [{ t: '', v: 4 }], 'full');
  assert.equal(skipped.rows.length, 0);
  assert.equal(skipped.skipped, 1);
});

test('Switzerland and Germany row output stays the same', async () => {
  Object.keys(w.S.shipCounters).forEach(k => delete w.S.shipCounters[k]);
  w.S.hsEnabled = false;
  w.S.hsDb = null;
  w.S.prMode = '10';
  w.S.waehrung = 'EUR';
  w.S.unterlagenDatum = '15.06.2024';
  w.S.mapping = {
    'Tarifnummer': { colIndex: 0, skipped: false },
    'Artikelnummer': { colIndex: 1, skipped: false },
    'TN Schlüssel': { colIndex: 2, skipped: false },
    'PR': { colIndex: 3, skipped: false },
    'Ursprung': { colIndex: 4, skipped: false },
    'Warenbeschreibung': { colIndex: 5, skipped: false },
    'Rechnungsbetrag': { colIndex: 6, skipped: false },
    'Währung': { colIndex: 7, skipped: false },
    'Rohmasse': { colIndex: 8, skipped: false },
    'Eigenmasse': { colIndex: 9, skipped: false },
    'Invoice No': { colIndex: 10, skipped: false },
  };
  const ch = w.extractRowsLD({
    name: 'invoice.csv',
    rows: [
      ['84713000', 'SKU1', 'K1', '1', 'CN', 'Laptop', '10', 'USD', '2', '1', 'INV-9'],
      ['1234', '', 'K2', '0', 'de', 'Lampe', '1,5', 'EUR', '0,5', '0,25', 'INV-9'],
    ],
  }, 3, true, '', { __counter: 0 });
  assert.equal(ch.shipRef, 'INV-9');
  same(ch.rows[0], [
    null, null, 3, 'PAK', '84713000', 'SKU1', 'K1', 1, 'CN', 'Laptop',
    10, 'USD', 2, 1, '', 862, 'INV-9', '15.06.2024', '', '', '',
  ]);
  same(ch.rows[1], [
    null, null, 0, 'PAK', '00001234', '2', 'K2', 0, 'de', 'Lampe',
    1.5, 'EUR', 0.5, 0.25, '', 380, 'INV-9', '15.06.2024', '', '', '',
  ]);

  w.S.prMode = 'eu';
  w.S.betrieblicheId = 'BID';
  w.S.mapping = {
    'Artikelnr': { colIndex: 0, skipped: false },
    'Menge': { colIndex: 1, skipped: false },
    'Preis': { colIndex: 2, skipped: false },
    'Ursprungsland': { colIndex: 3, skipped: false },
    'Eigenmasse': { colIndex: 4, skipped: false },
    'Rohmasse': { colIndex: 5, skipped: false },
    'Warennr': { colIndex: 6, skipped: false },
    'Warenbezeichnung': { colIndex: 7, skipped: false },
  };
  const de = w.extractRowsDE({
    rows: [
      ['A1', '5', '10', 'de', '1', '2', '84713000', 'Lamp'],
      ['A2', '1', '2', 'CN', '0,5', '1', '1234', 'Box'],
    ],
  }, 4, true);
  same(de[0], [
    'A1', 5, 'NAR', 10, 'DE', 1, 2, 'KG', 'KG', '84713000', 'Lamp', '300', 4, 'PK', 'BID', '',
  ]);
  same(de[1], [
    'A2', 1, 'NAR', 2, 'CN', 0.5, 1, 'KG', 'KG', '00001234', 'Box', '100', '', 'PK', 'BID', '',
  ]);

  const ldFile = XLSX.read(Buffer.from(await w.buildWorkbookLD(ch.rows.map(r => r.slice()), ch.shipRef)), { type: 'buffer' });
  const ldCells = XLSX.utils.sheet_to_json(ldFile.Sheets.VZA_CSV, { header: 1, raw: false, defval: null });
  same(ldCells[2], [null, null, 'INV-9', null, null, null, null, null, null, null, null, null, null, null, null, null, null, null, null, null, null]);
  same(ldCells[9], [null, '1', '3', 'PAK', '84713000', 'SKU1', 'K1', '1', 'CN', 'Laptop', '10', 'USD', '2', '1', null, '862', 'INV-9', '15.06.2024', null, null, null]);
  same(ldCells[10], [null, '2', '0', 'PAK', '00001234', '2', 'K2', '0', 'de', 'Lampe', '1.5', 'EUR', '0.5', '0.25', null, '380', 'INV-9', '15.06.2024', null, null, null]);
});

test('the builder screen opens from the country list and keeps that list', () => {
  assert.equal(w.document.getElementById('ph-country') != null, true);
  assert.equal(w.document.getElementById('ph-format').classList.contains('active'), false);
  assert.equal(w.document.getElementById('create-output-profile').textContent, 'Create output profile');
  assert.equal(w.OUTPUT_PROFILES.map(p => p.id).join(','), 'CH,DE,NL,PL,AT,BE');

  w.openFormatBuilder();
  assert.equal(w.document.getElementById('ph-format').classList.contains('active'), true);
  assert.equal(w.document.getElementById('of-save').disabled, true);
  assert.equal(w.document.getElementById('of-checklist').textContent.includes('Tariff number is required'), true);
  assert.equal(w.document.getElementById('of-checklist').textContent.includes('Place a block'), true);
  w.closeFormatBuilder();
  assert.equal(w.document.getElementById('ph-country').classList.contains('active'), true);
});

test('the builder drops a block, refuses a busy cell, and writes a test file', () => {
  const many = workbook({ Lines: [['HS Code'], ['1']], Notes: [['A']] });
  const refused = w.formatReadModel(many, 'two.xlsx');
  assert.equal(refused.ok, false);
  assert.equal(refused.message, 'This file has several sheets. Use a file with a single sheet.');
  assert.equal(refused.model, null);

  const csv = w.formatReadModel(bytes('HS Code,Origin\n1234,cn\n8471300000,de\n'), 'model.csv');
  assert.equal(csv.ok, true, csv.message);
  assert.equal(csv.model.rows[0][0], 'HS Code');
  assert.equal(csv.model.rows.length, 3);

  const model = csv.model;
  const column = w.formatSelectionBlocks(model, { c1: 0, c2: 0, r1: 0, r2: 2 }, 0, 1, 'last');
  assert.equal(column[0].header, 'HS Code');
  assert.equal(column[0].end.mode, 'last');
  assert.equal(column[0].col, 'A');
  const single = w.formatSelectionBlocks(model, { c1: 1, c2: 1, r1: 2, r2: 2 }, 2, 4, 'last');
  assert.equal(single[0].end.mode, 'fixed');
  assert.equal(single[0].end.row, 4);
  assert.equal(single[0].col, 'C');
  assert.equal(single[0].header, 'Origin');

  const dropped = w.formatPreviewDrop(w.blankOutputProfile(''), column);
  assert.equal(dropped.ok, true, dropped.error);
  assert.equal(w.formatSaveHint(dropped.profile), 'Choose a field type to save');
  const busy = w.formatPreviewDrop(dropped.profile, w.formatSelectionBlocks(model, { c1: 1, c2: 1, r1: 0, r2: 2 }, 0, 1, 'last'));
  assert.equal(busy.ok, false);
  assert.equal(busy.error, 'These cells are already used.');
  assert.equal(busy.profile.columns.length, 1);

  const typed = w.moveOutputBlock(dropped.profile, dropped.profile.columns[0].id, { type: 'metier-tarifnr' });
  assert.equal(typed.ok, true, typed.error);
  typed.profile.name = 'ACME';
  typed.profile.format = 'csv';
  assert.equal(w.formatSaveHint(typed.profile), '');
  assert.equal(typed.profile.columns[0].options.restoreLeadingZeros, true);
  const file = w.formatTestFile(typed.profile);
  const lines = file.text.split('\r\n');
  assert.equal(lines[0], 'HS Code');
  assert.equal(lines[1], '00001234');
  assert.equal(lines[2], '8471300000');

  const ask = w.placeOutputBlock(typed.profile, {
    col: 'B', startRow: 1, header: 'Note', type: 'metier-other', source: { kind: 'ask' },
  });
  ask.profile.format = 'csv';
  ask.profile.name = 'ACME';
  const withAsk = w.formatTestFile(ask.profile);
  assert.equal(withAsk.text.includes('00001234'), true);
  assert.equal(withAsk.text.includes('8471300000'), true);
  assert.equal(withAsk.text.includes('Sample'), true);
  assert.equal(w.formatSuggestName('invoice_acme.xlsx'), 'INVOICE_ACME');

  const stretched = w.formatSelectionBlocks(model, { c1: 0, c2: 1, r1: 0, r2: 1, extend: true }, 0, 1, 'fixed');
  assert.equal(stretched[0].end.mode, 'last');
  assert.equal(stretched[1].end.mode, 'last');
  assert.equal(stretched[1].col, 'B');
  const fixedRange = w.formatSelectionBlocks(model, { c1: 0, c2: 1, r1: 0, r2: 1 }, 0, 2, 'fixed');
  assert.equal(fixedRange[0].end.mode, 'fixed');
  assert.equal(fixedRange[0].end.row, 3);
  const bare = w.formatChecklist(w.blankOutputProfile(''));
  assert.equal(bare.saveOk, false);
  assert.equal(bare.items.some(item => item.text === 'Tariff number is required' && item.ok === false), true);
  const untyped = w.formatChecklist(dropped.profile);
  assert.equal(untyped.saveOk, false);
  assert.equal(untyped.items.some(item => item.text === 'Choose a field type for block A1' && item.ok === false), true);
  const ready = w.formatChecklist(typed.profile);
  assert.equal(ready.saveOk, true);
  assert.equal(ready.items.every(item => item.ok), true);
});

test('a header keeps its data zone anywhere, and the saved file remembers it', () => {
  let profile = w.blankOutputProfile('Zone');
  profile.name = 'Zone';
  const placed = w.placeOutputBlock(profile, {
    col: 'B', startRow: 2, end: { mode: 'fixed', row: 2 },
    header: 'Weight', headerAt: { col: 'B', row: 2 }, type: 'metier-tarifnr',
  });
  assert.equal(placed.ok, true, placed.error);
  const waiting = w.formatChecklist(placed.profile);
  assert.equal(waiting.saveOk, false);
  assert.equal(waiting.items.some(item => item.text === 'Add a data zone for Weight' && item.ok === false), true);

  const covered = w.moveOutputBlock(placed.profile, placed.profile.columns[0].id, {
    data: { col: 'B', row: 2, cols: 1, end: { mode: 'fixed', row: 2 } },
  });
  assert.equal(covered.ok, false);

  const right = w.moveOutputBlock(placed.profile, placed.profile.columns[0].id, {
    data: { col: 'C', row: 2, cols: 2, end: { mode: 'fixed', row: 2 } },
  });
  assert.equal(right.ok, true, right.error);
  right.profile.format = 'csv';
  const sheet = w.formatTestFile(right.profile);
  assert.equal(sheet.rows[1][1], 'Weight');
  assert.equal(sheet.rows[1][2], '00001234');
  assert.equal(sheet.rows[1][3], '8471300000');

  const below = w.moveOutputBlock(placed.profile, placed.profile.columns[0].id, {
    data: { col: 'B', row: 3, cols: 1, end: { mode: 'fixed', row: 4 } },
  });
  const down = w.formatTestFile(Object.assign(below.profile, { format: 'csv' }));
  assert.equal(down.rows[1][1], 'Weight');
  assert.equal(down.rows[2][1], '00001234');
  assert.equal(down.rows[3][1], '8471300000');

  const one = w.moveOutputBlock(placed.profile, placed.profile.columns[0].id, {
    data: { col: 'D', row: 4, cols: 1, end: { mode: 'fixed', row: 4 } },
  });
  const single = w.formatTestFile(Object.assign(one.profile, { format: 'csv' }));
  assert.equal(single.rows[3][3], '00001234');
  assert.equal(single.rows[1][1], 'Weight');

  const column = w.moveOutputBlock(placed.profile, placed.profile.columns[0].id, {
    data: { col: 'A', row: 5, cols: 1, end: { mode: 'last' } },
  });
  const extended = w.formatTestFile(Object.assign(column.profile, { format: 'csv' }));
  assert.equal(extended.rows[4][0], '00001234');
  assert.equal(extended.rows[5][0], '8471300000');

  const saved = w.importOutputFormat(w.exportOutputFormat(right.profile));
  assert.equal(saved.ok, true, saved.errors.join('; '));
  assert.equal(saved.profile.columns[0].headerAt.col, 'B');
  assert.equal(saved.profile.columns[0].headerAt.row, 2);
  assert.equal(saved.profile.columns[0].data.col, 'C');
  assert.equal(saved.profile.columns[0].data.cols, 2);
  assert.equal(w.formatChecklist(saved.profile).items.some(item => item.text === 'Data zone added' && item.ok), true);
});
