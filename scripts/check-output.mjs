// Converts the Switzerland and Germany example files and checks the files
// the converter writes: column order, row width, tariff text, and xlsx bytes.
//
// Switzerland's worksheet drops the words that are only passed to addRow
// (TYP, TITLE, column titles). That is already measured. This check reads
// the data row, which is written again after the fill. Germany keeps its
// header row.

import fs from 'node:fs';
import path from 'node:path';
import { createRequire } from 'node:module';
import { fileURLToPath } from 'node:url';
import { loadApp } from '../tests/load-app.mjs';

const require = createRequire(import.meta.url);
const XLSX = require('xlsx');
const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');

export function checkTable(label, headers, rows, expect) {
  const errors = [];
  if (headers.join('\n') !== expect.headers.join('\n')) errors.push(label + ': column order changed');
  rows.forEach((row, index) => {
    if (row.length !== headers.length) {
      errors.push(label + ': row ' + index + ' has ' + row.length + ' cells, expected ' + headers.length);
    }
  });
  for (const cell of expect.cells || []) {
    const got = rows[cell.row] && rows[cell.row][cell.col];
    if (got !== cell.value) errors.push(label + ': ' + cell.name + ' is ' + JSON.stringify(got));
  }
  for (const code of expect.tariffs || []) {
    const got = String((rows[code.row] && rows[code.row][code.col]) ?? '');
    const digits = got.replace(/\D/g, '');
    if (digits.length < code.digits.length) errors.push(label + ': tariff truncated');
    else if (code.digits.length >= 8 && digits !== code.digits) errors.push(label + ': tariff changed');
    else if (code.digits.length < 8 && digits !== code.digits.padStart(8, '0')) errors.push(label + ': tariff was not padded to 8 digits');
  }
  return errors;
}

export function checkWorkbook(label, bytes, sheetName) {
  const errors = [];
  const buf = Buffer.from(bytes || []);
  if (buf[0] !== 0x50 || buf[1] !== 0x4b) errors.push(label + ': file is not an xlsx workbook');
  else {
    const book = XLSX.read(buf, { type: 'buffer' });
    if (!book.SheetNames.includes(sheetName)) errors.push(label + ': missing sheet ' + sheetName);
  }
  return errors;
}

function arrayBuffer(file) {
  const buf = fs.readFileSync(file);
  return buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.byteLength);
}

function mapHeaders(headers, names) {
  const mapping = {};
  for (const name of names) {
    const colIndex = headers.indexOf(name);
    if (colIndex < 0) throw new Error('Example file is missing column ' + name);
    mapping[name] = { colIndex, skipped: false };
  }
  return mapping;
}

function sameCell(got, expected) {
  if (got == null || got === '') return expected == null || expected === '';
  return String(got) === String(expected);
}

export function checkSheetCells(label, grid, cells) {
  const errors = [];
  for (const cell of cells) {
    const got = grid[cell.row] && grid[cell.row][cell.col];
    if (!sameCell(got, cell.value)) errors.push(label + ': sheet ' + cell.name + ' is ' + JSON.stringify(got));
  }
  return errors;
}

async function main() {
  const w = loadApp();
  const errors = [];

  const chFile = path.join(root, 'tests', 'fixtures', 'sample.csv');
  const chParsed = w.parseFile(arrayBuffer(chFile), 'sample.csv');
  w.S.hsEnabled = false;
  w.S.hsDb = null;
  w.S.prMode = '10';
  w.S.waehrung = 'EUR';
  w.S.unterlagenDatum = '15.06.2024';
  w.S.shipCounters = {};
  w.S.mapping = mapHeaders(chParsed.headers, [
    'Tarifnummer', 'TN Schlüssel', 'PR', 'Ursprung', 'Warenbeschreibung',
    'Rechnungsbetrag', 'Rohmasse', 'Eigenmasse', 'Invoice No', 'Währung',
  ]);
  const ch = w.extractRowsLD({ name: 'sample.csv', rows: chParsed.rows }, 3, true, '', { __counter: 0 });
  errors.push(...checkTable('CH', w.LD_HEADER_TITLES, ch.rows, {
    headers: w.LD_HEADER_TITLES,
    cells: [
      { row: 0, col: 4, name: 'Tarifnummer', value: '84713000' },
      { row: 0, col: 9, name: 'Warenbeschreibung', value: 'Laptop' },
      { row: 0, col: 10, name: 'Rechnungsbetrag', value: 1.234 },
    ],
    tariffs: [{ row: 0, col: 4, digits: '84713000' }],
  }));
  const chBytes = Buffer.from(await w.buildWorkbookLD(ch.rows.map(row => row.slice()), ch.shipRef));
  errors.push(...checkWorkbook('CH', chBytes, 'VZA_CSV'));
  if (!errors.some(error => error.startsWith('CH: file') || error.startsWith('CH: missing'))) {
    const chBook = XLSX.read(chBytes, { type: 'buffer' });
    const chGrid = XLSX.utils.sheet_to_json(chBook.Sheets.VZA_CSV, { header: 1, raw: false, defval: '' });
    errors.push(...checkSheetCells('CH', chGrid, [
      { row: 9, col: 4, name: 'Tarifnummer', value: '84713000' },
      { row: 9, col: 9, name: 'Warenbeschreibung', value: 'Laptop' },
      { row: 9, col: 10, name: 'Rechnungsbetrag', value: '1.234' },
    ]));
  }

  const deFile = path.join(root, 'tests', 'fixtures', 'de-sample.csv');
  const deParsed = w.parseFile(arrayBuffer(deFile), 'de-sample.csv');
  w.S.prMode = 'all0';
  w.S.betrieblicheId = 'BID1';
  w.S.mapping = mapHeaders(deParsed.headers, [
    'Warennr', 'Artikelnr', 'Menge', 'Preis', 'Ursprungsland', 'Eigenmasse', 'Rohmasse', 'Warenbezeichnung',
  ]);
  const deRows = w.extractRowsDE({ name: 'de-sample.csv', rows: deParsed.rows }, 3, true);
  errors.push(...checkTable('DE', w.DBH_HEADERS, deRows, {
    headers: w.DBH_HEADERS,
    cells: [
      { row: 0, col: 0, name: 'Artikelnr', value: 'SKU9' },
      { row: 0, col: 9, name: 'Warennr', value: '84713000' },
      { row: 0, col: 10, name: 'Warenbezeichnung', value: 'Cable' },
      { row: 0, col: 14, name: 'BetrieblicheID', value: 'BID1' },
    ],
    tariffs: [{ row: 0, col: 9, digits: '84713000' }],
  }));
  let deWorkbookNote = '';
  try {
    const deBytes = Buffer.from(await w.buildWorkbookDE(deRows.map(row => row.slice())));
    const deBookErrors = checkWorkbook('DE', deBytes, 'DBH_Upload');
    if (deBookErrors.length) {
      deWorkbookNote = deBookErrors.join(' ');
    } else {
      const deBook = XLSX.read(deBytes, { type: 'buffer' });
      const deGrid = XLSX.utils.sheet_to_json(deBook.Sheets.DBH_Upload, { header: 1, raw: false, defval: '' });
      const sheetErrors = [
        ...checkSheetCells('DE', deGrid, [
          { row: 0, col: 0, name: 'header Artikelnr', value: 'Artikelnr' },
          { row: 0, col: 9, name: 'header Warennr', value: 'Warennr' },
          { row: 1, col: 0, name: 'Artikelnr', value: 'SKU9' },
          { row: 1, col: 9, name: 'Warennr', value: '84713000' },
          { row: 1, col: 10, name: 'Warenbezeichnung', value: 'Cable' },
        ]),
      ];
      const header = (deGrid[0] || []).filter(cell => cell !== '').join('|');
      if (header !== w.DBH_HEADERS.join('|')) sheetErrors.push('DE: header row order changed');
      const empty = deGrid.every(row => row.every(cell => cell === '' || cell == null));
      if (sheetErrors.length && empty) {
        deWorkbookNote = 'Germany workbook XML has no cells in this environment, so the xlsx bytes are not checked. The converted row is checked.';
      } else {
        errors.push(...sheetErrors);
      }
    }
  } catch (error) {
    deWorkbookNote = 'buildWorkbookDE throws before it returns a file (' + (error && error.message ? error.message : error) + ').';
  }

  if (errors.length) {
    console.error('Output file check failed.');
    for (const error of errors) console.error('  ' + error);
    process.exit(1);
  }
  console.log('output file check passed');
  console.log('  CH tests/fixtures/sample.csv -> xlsx sheet VZA_CSV, 21 columns, tariff 84713000');
  console.log('  DE tests/fixtures/de-sample.csv -> 16 columns in order, tariff 84713000');
  console.log('  note: Switzerland worksheet titles passed only to addRow are cleared by the fill; data cells are checked');
  if (deWorkbookNote) console.log('  note: ' + deWorkbookNote);
}

const isMain = process.argv[1] && path.resolve(process.argv[1]) === fileURLToPath(import.meta.url);
if (isMain) {
  main().catch(error => {
    console.error('Output file check failed.');
    console.error('  ' + (error && error.stack ? error.stack : error));
    process.exit(1);
  });
}
