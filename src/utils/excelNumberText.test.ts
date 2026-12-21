import assert from 'node:assert/strict';
import test from 'node:test';
import * as XLSX from 'xlsx';
import {
  correctScientificNotation,
  expandScientificNotation,
  normalizeRecordScientificNumbers,
  normalizeScientificMatrix,
  plainExcelCellText,
  tsvFromExcelHtml,
} from './excelNumberText';
import { parseDelimitedText } from './transferLogic';

test('scientific Excel text expands to plain digits', () => {
  assert.equal(expandScientificNotation('2.58085E+14'), '258085000000000');
  assert.equal(expandScientificNotation('2.58E+14'), '258000000000000');
  assert.equal(expandScientificNotation('192100000'), null);
});

test('row context restores the original long reference number', () => {
  assert.equal(
    correctScientificNotation('2.58085E+14', [
      'delivery already 15 april 2019 258084748289650',
    ]),
    '258084748289650'
  );
  assert.equal(correctScientificNotation('IRV-NR11191E-FLD'), 'IRV-NR11191E-FLD');
});

test('pasted Excel rows correct scientific reference numbers', () => {
  const rows = parseDelimitedText(
    'Ref Number\tRemarks\n2.58085E+14\tdelivery already 15 april 2019 258084748289650'
  );
  assert.equal(rows[1][0], '258084748289650');
});

test('stored wholesale rows recover reference numbers from remarks', () => {
  const record = {
    refNumber: '2.55343E+14',
    remarksSo: 'Delivery Already on 8 April 2019 255342856342390',
  };
  assert.equal(normalizeRecordScientificNumbers(record), true);
  assert.equal(record.refNumber, '255342856342390');
});

test('scientific Excel cells keep the underlying full number', () => {
  const workbook = XLSX.utils.book_new();
  const sheet = XLSX.utils.aoa_to_sheet([[258084748289650]]);
  sheet.A1.z = '0.00E+00';
  XLSX.utils.book_append_sheet(workbook, sheet, 'SO');
  const bytes = XLSX.write(workbook, { bookType: 'xlsx', type: 'array' }) as ArrayBuffer;
  const read = XLSX.read(bytes, { type: 'array', cellText: true, cellNF: true });
  const cell = read.Sheets.SO.A1;
  assert.equal(plainExcelCellText(cell), '258084748289650');
});

test('Excel HTML paste prefers the full numeric value', () => {
  const html =
    '<table><tr><td x:num="258084748289650">2.58085E+14</td><td>delivery already 15 april 2019 258084748289650</td></tr></table>';
  assert.equal(
    tsvFromExcelHtml(html),
    '258084748289650\tdelivery already 15 april 2019 258084748289650'
  );
});

test('matrix normalization leaves ordinary codes unchanged', () => {
  const rows = normalizeScientificMatrix([['192100000', 'IRV-NR11191E-FLD']]);
  assert.deepEqual(rows, [['192100000', 'IRV-NR11191E-FLD']]);
});

test('expanded scientific paste restores the full number from remarks', () => {
  const rows = normalizeScientificMatrix([
    ['258085000000000', 'delivery already 15 april 2019 258084748289650'],
  ]);
  assert.equal(rows[0][0], '258084748289650');
});
