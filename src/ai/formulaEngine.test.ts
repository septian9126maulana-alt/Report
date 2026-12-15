import test from 'node:test';
import assert from 'node:assert/strict';
import ExcelJS from 'exceljs';
import {
  applyFlashFill,
  applyTextToColumns,
  buildChartSpec,
  buildPivotTable,
  calculateWorkingDaysColumn,
  configureExcelFeatures,
  findExtremeRows,
} from './advancedExcelOps';
import { interpretCommandLocally } from './aiInterpreter';
import { buildExcelJsWorkbookBuffer } from './downloadManager';
import { parseExcelWorkbookBuffer } from './fileProcessor';
import {
  applyFormulaColumn,
  auditAndRepairDatasetFormulas,
  evaluateDatasetFormulas,
  recalculateDatasetAfterEdit,
  runFormulaCompatibilitySuite,
} from './formulaEngine';
import { executeCommandPlan } from './taskPlanner';
import type { AiDataset, AiTemplateDescriptor } from './types';

function makeSampleDataset(): AiDataset {
  return {
    id: 'ds-sample',
    name: 'Stok Gudang',
    columns: ['Kode Barang', 'Kategori', 'Qty', 'Harga', 'Tgl Mulai', 'Tgl Selesai'],
    rows: [
      {
        'Kode Barang': 'SKU-01',
        Kategori: 'Minuman',
        Qty: 10,
        Harga: 50000,
        'Tgl Mulai': '2026-01-01',
        'Tgl Selesai': '2026-01-10',
      },
      {
        'Kode Barang': 'SKU-02',
        Kategori: 'Makanan',
        Qty: 25,
        Harga: 20000,
        'Tgl Mulai': '2026-01-05',
        'Tgl Selesai': '2026-01-15',
      },
      {
        'Kode Barang': 'SKU-03',
        Kategori: 'Minuman',
        Qty: 30,
        Harga: 40000,
        'Tgl Mulai': '2026-01-12',
        'Tgl Selesai': '2026-01-20',
      },
      {
        'Kode Barang': 'SKU-04',
        Kategori: 'Aksesoris',
        Qty: 5,
        Harga: 100000,
        'Tgl Mulai': '2026-02-01',
        'Tgl Selesai': '2026-02-10',
      },
    ],
    numericColumns: ['Qty', 'Harga'],
    sourceType: 'uploaded-file',
  };
}

function makeCatalog(ds: AiDataset) {
  const desc: AiTemplateDescriptor = {
    id: ds.id,
    index: 1,
    name: ds.name,
    shortName: ds.name,
    description: 'Dataset Uji',
    columns: ds.columns,
    rowCount: ds.rows.length,
    sourceType: 'app-template',
  };
  return {
    descriptors: [desc],
    datasetsById: new Map<string, AiDataset>([[ds.id, ds]]),
  };
}

test('13-category formula compatibility suite passes all 18 supported+plugin cases and honestly flags 2 unsupported', () => {
  const report = runFormulaCompatibilitySuite();
  assert.ok(report.totalNativeFunctions >= 380, 'Expected >= 380 native HyperFormula functions');
  assert.ok(report.totalPluginFunctions >= 15, 'Expected >= 15 custom Excel 365/Database plugin functions');
  assert.equal(report.testedCount, 20);
  assert.equal(report.passedCount, 18);
  assert.equal(report.unsupportedCount, 2);

  const failedSupported = report.items.filter((i) => i.status !== 'unsupported' && !i.passed);
  assert.deepEqual(failedSupported, []);

  const unsupportedNames = report.items
    .filter((i) => i.status === 'unsupported')
    .map((i) => i.functionName);
  assert.ok(unsupportedNames.some((n) => n.includes('LAMBDA')));
  assert.ok(unsupportedNames.some((n) => n.includes('WEBSERVICE')));
});

test('applyFormulaColumn evaluates row formulas and recalculateDatasetAfterEdit cascades live', () => {
  const ds = makeSampleDataset();
  const applied = applyFormulaColumn(ds, 'Subtotal', '=C{row}*D{row}');
  assert.equal(applied.dataset.rows[0]['Subtotal'], 500000);
  assert.equal(applied.dataset.rows[1]['Subtotal'], 500000);
  assert.equal(applied.dataset.rows[2]['Subtotal'], 1200000);
  assert.equal(applied.dataset.formulaAudit?.validFormulas, 4);
  assert.equal(applied.dataset.formulaAudit?.errorCount, 0);

  // Live edit Qty in row 0 from 10 to 20 -> Subtotal must cascade from 500000 to 1000000!
  const updated = recalculateDatasetAfterEdit(applied.dataset, 0, 'Qty', '20');
  assert.equal(updated.rows[0]['Qty'], 20);
  assert.equal(updated.rows[0]['Subtotal'], 1000000);

  // Live edit formula directly in Formula Bar
  const editedFormula = recalculateDatasetAfterEdit(updated, 0, 'Subtotal', '=C2*D2*1.1');
  assert.equal(editedFormula.rows[0]['Subtotal'], 1100000);
  assert.equal(editedFormula.cellFormulas?.['0:Subtotal'], '=C2*D2*1.1');
});

test('auditAndRepairDatasetFormulas repairs #DIV/0! via IFERROR without faking unsupported LAMBDA', () => {
  const ds: AiDataset = {
    id: 'ds-err',
    name: 'Uji Error',
    columns: ['Item', 'Total', 'Pembagi', 'Rasio', 'CustomFn'],
    rows: [
      { Item: 'A', Total: 100, Pembagi: 0, Rasio: '', CustomFn: '' },
      { Item: 'B', Total: 80, Pembagi: 4, Rasio: '', CustomFn: '' },
    ],
    cellFormulas: {
      '0:Rasio': '=B2/C2',
      '1:Rasio': '=B3/C3',
      '0:CustomFn': '=LAMBDA(x,x+1)(5)',
    },
    sourceType: 'computed-result',
  };

  const audited = evaluateDatasetFormulas(ds);
  assert.equal(audited.rows[0]['Rasio'], '#DIV/0!');
  assert.equal(audited.rows[1]['Rasio'], 20);
  assert.equal(audited.formulaAudit?.unsupportedFunctions.length, 1);
  assert.equal(audited.formulaAudit?.unsupportedFunctions[0].name, 'LAMBDA');

  const repaired = auditAndRepairDatasetFormulas(audited, true);
  assert.equal(repaired.repairedCount, 1);
  assert.equal(repaired.dataset.rows[0]['Rasio'], 0);
  assert.equal(repaired.dataset.cellFormulas?.['0:Rasio'], '=IFERROR(B2/C2,0)');
  // Unsupported LAMBDA must NEVER be faked/silenced!
  assert.equal(repaired.dataset.formulaAudit?.unsupportedFunctions.length, 1);
});

test('advanced Excel ops: Pivot Table, NETWORKDAYS, Find Extreme, Text-to-Columns, Flash Fill, Chart', () => {
  const ds = makeSampleDataset();

  // 1. Pivot Table with live Excel formulas + multi-sheet Data Sumber + chart
  const piv = buildPivotTable(ds, {
    rowColumn: 'Kategori',
    valueColumn: 'Qty',
    agg: 'SUM',
    includeRowCount: true,
    includePercentage: true,
    includeChart: true,
  });
  assert.equal(piv.dataset.hasTotalRow, true);
  assert.equal(piv.dataset.extraSheets?.length, 1);
  assert.equal(piv.dataset.extraSheets?.[0].name, 'Data Sumber');
  const minumanRow = piv.dataset.rows.find((r) => r['Kategori'] === 'Minuman');
  assert.equal(minumanRow?.['SUM Qty'], 40);
  const totalRow = piv.dataset.rows[piv.dataset.rows.length - 1];
  assert.equal(totalRow['Kategori'], 'GRAND TOTAL');
  assert.equal(totalRow['SUM Qty'], 70);
  assert.ok(piv.dataset.chart && piv.dataset.chart.data.length === 3);

  // Live edit on Pivot Table row must cascade both GRAND TOTAL and chart.data
  const minumanIdx = piv.dataset.rows.findIndex((r) => r['Kategori'] === 'Minuman');
  const editedPiv = recalculateDatasetAfterEdit(piv.dataset, minumanIdx, 'SUM Qty', '500');
  const editedTotal = editedPiv.rows[editedPiv.rows.length - 1];
  assert.equal(editedTotal['SUM Qty'], 530);
  const editedChartMinuman = editedPiv.chart?.data.find((d) => d.label === 'Minuman');
  assert.equal(editedChartMinuman?.value, 500);

  // 2. Working days (=NETWORKDAYS)
  const wd = calculateWorkingDaysColumn(ds);
  assert.equal(wd.dataset.rows[0]['Hari Kerja (NETWORKDAYS)'], 7); // 2026-01-01 to 2026-01-10 = 7 weekdays
  assert.ok(wd.dataset.cellFormulas?.['0:Hari Kerja (NETWORKDAYS)']?.includes('NETWORKDAYS'));

  // 3. Find Highest Qty (=RANK + Conditional Formatting)
  const ext = findExtremeRows(ds, { valueColumn: 'Qty', mode: 'max', topN: 2 });
  assert.equal(ext.dataset.rows.length, 2);
  assert.equal(ext.dataset.rows[0]['Kode Barang'], 'SKU-03');
  assert.equal(ext.dataset.rows[0]['Peringkat Tertinggi'], 1);
  assert.ok((ext.dataset.conditionalFormatting?.length ?? 0) >= 1);

  // 4. Text to Columns
  const ttc = applyTextToColumns(ds, { sourceColumn: 'Kode Barang', delimiter: '-' });
  assert.equal(ttc.dataset.rows[0]['Kode Barang Bagian 1'], 'SKU');
  assert.equal(ttc.dataset.rows[0]['Kode Barang Bagian 2'], '01');

  // 5. Flash Fill (prefix via live Excel formula)
  const ff = applyFlashFill(ds, { sourceColumn: 'Kode Barang', pattern: 'prefix' });
  assert.equal(ff.dataset.rows[0]['Prefiks Kode Barang'], 'SKU');

  // 6. Chart (Pie)
  const ch = buildChartSpec(ds, { type: 'pie', labelColumn: 'Kategori', valueColumn: 'Qty' });
  assert.equal(ch.chart.type, 'pie');
  assert.equal(ch.chart.data[0].label, 'Minuman');
  assert.equal(ch.chart.data[0].value, 40);
});

test('ExcelJS .xlsx binary export round-trip preserves formulas, multi-sheet, Named Ranges, Freeze Panes, Validation & CF', async () => {
  const ds = makeSampleDataset();
  const withSub = applyFormulaColumn(ds, 'Subtotal', '=C{row}*D{row}').dataset;
  const piv = buildPivotTable(withSub, {
    rowColumn: 'Kategori',
    valueColumn: 'Qty',
    agg: 'SUM',
    includeRowCount: true,
    includePercentage: true,
  }).dataset;
  const configured = configureExcelFeatures(piv, {
    namedRangeName: 'PivotQtyRange',
    namedRangeColumn: 'SUM Qty',
    freezePanes: { rows: 1, cols: 1 },
    dataValidationRule: {
      column: 'Kategori',
      type: 'list',
      allowedValues: ['Minuman', 'Makanan', 'Aksesoris'],
    },
    conditionalFormatRule: {
      column: 'SUM Qty',
      operator: 'gt',
      value: 20,
      style: 'positive',
      label: 'Qty > 20',
    },
    protectSheet: true,
    numberFormat: { column: 'SUM Qty', format: 'number' },
  }).dataset;

  const buffer = await buildExcelJsWorkbookBuffer(configured);
  assert.ok(buffer.byteLength > 2000, 'Generated .xlsx buffer should be non-trivial');

  // Read back with ExcelJS to verify native workbook metadata
  const wbRead = new ExcelJS.Workbook();
  await wbRead.xlsx.load(buffer);
  assert.equal(wbRead.worksheets.length, 2, 'Workbook must contain both Pivot Table and Data Sumber sheets');

  const ws0 = wbRead.worksheets[0];
  assert.equal(ws0.views?.[0]?.state, 'frozen');
  assert.equal((ws0.views?.[0] as { ySplit?: number })?.ySplit, 1);

  // Verify live Excel formula on Grand Total row (row 5, col 3 = C5)
  const totalCell = ws0.getCell(5, 3).value as { formula?: string; result?: unknown };
  assert.ok(totalCell && typeof totalCell === 'object' && typeof totalCell.formula === 'string');
  assert.ok(totalCell.formula!.toUpperCase().startsWith('SUM('));

  // Verify Data Validation dropdown preserved
  const dv = ws0.getCell(2, 1).dataValidation;
  assert.equal(dv?.type, 'list');

  // Read back with parseExcelWorkbookBuffer (upload reader) and verify multi-sheet + formulas survive!
  const reParsed = parseExcelWorkbookBuffer(buffer, 'pivot_export.xlsx');
  assert.equal(reParsed.extraSheets?.length, 1);
  assert.ok(reParsed.cellFormulas && Object.keys(reParsed.cellFormulas).length >= 3);
  assert.ok(reParsed.namedRanges?.some((n) => n.name === 'PivotQtyRange'));
});

test('Natural Indonesian commands automatically choose AVG, NETWORKDAYS, RANK, Pivot Table, and Compatibility Report', () => {
  const ds = makeSampleDataset();
  const catalog = makeCatalog(ds);

  // 1. "Hitung rata-rata stok setiap kategori"
  const planAvg = interpretCommandLocally({
    prompt: 'Hitung rata-rata Qty setiap Kategori',
    selectedTemplateIds: [ds.id],
    catalog,
    uploadedFiles: [],
  });
  const resAvg = executeCommandPlan(planAvg, { catalog, uploadedFiles: [] });
  assert.equal(resAvg.status, 'success');
  const minRow = resAvg.dataset?.rows.find((r) => r['Kategori'] === 'Minuman');
  assert.equal(minRow?.['Rata-rata Qty'], 20); // (10 + 30) / 2

  // 2. "Hitung jumlah hari kerja antara dua tanggal"
  const planWd = interpretCommandLocally({
    prompt: 'Hitung jumlah hari kerja antara dua tanggal',
    selectedTemplateIds: [ds.id],
    catalog,
    uploadedFiles: [],
  });
  const resWd = executeCommandPlan(planWd, { catalog, uploadedFiles: [] });
  assert.equal(resWd.status, 'success');
  assert.equal(resWd.dataset?.rows[0]['Hari Kerja (NETWORKDAYS)'], 7);

  // 3. "Temukan barang yang memiliki Qty paling tinggi"
  const planHigh = interpretCommandLocally({
    prompt: 'Temukan barang yang memiliki Qty paling tinggi',
    selectedTemplateIds: [ds.id],
    catalog,
    uploadedFiles: [],
  });
  const resHigh = executeCommandPlan(planHigh, { catalog, uploadedFiles: [] });
  assert.equal(resHigh.status, 'success');
  assert.equal(resHigh.dataset?.rows[0]['Kode Barang'], 'SKU-03');

  // 4. "Uji kompatibilitas 13 kategori rumus Excel"
  const planCompat = interpretCommandLocally({
    prompt: 'Uji kompatibilitas 13 kategori rumus Excel',
    selectedTemplateIds: [],
    catalog,
    uploadedFiles: [],
  });
  const resCompat = executeCommandPlan(planCompat, { catalog, uploadedFiles: [] });
  assert.equal(resCompat.status, 'success');
  assert.equal(resCompat.compatibilityReport?.passedCount, 18);
  assert.equal(resCompat.compatibilityReport?.unsupportedCount, 2);
});
