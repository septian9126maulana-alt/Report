import test from 'node:test';
import assert from 'node:assert/strict';
import * as XLSX from 'xlsx';
import type { CustomTableDef } from '../types/customization';
import {
  buildImportTargetCatalog,
  buildSampleMultiSheetWorkbookBytes,
  executeSheetImportToTarget,
  matchSheetNameToTemplate,
  parseExcelWorkbookSheets,
  parseExcelWorkbookSheetsAsync,
  type CurrentTemplateRowCounts,
  type MultiSheetImportHandlers,
} from './multiSheetImport';

const EMPTY_COUNTS: CurrentTemplateRowCounts = {
  itr: 0,
  'itr-gps': 0,
  report: 0,
  'report-gps': 0,
  so: 0,
  'so-gps': 0,
  'so-wholesale-yuna': 0,
  'so-wholesale-gps': 0,
  intercompany: 0,
  'so-itr-list': 0,
  'store-name': 0,
};

test('matchSheetNameToTemplate matches all 11 built-in templates and common Excel sheet variants', () => {
  const catalog = buildImportTargetCatalog();

  const cases: Array<[string, string]> = [
    ['ITR', 'itr'],
    ['ITR YUNA', 'itr'],
    ['ITR GPS', 'itr-gps'],
    ['ITR - TOut - TIn Report', 'report'],
    ['ITR - TOut - TIn Report YUNA', 'report'],
    ['ITR-TOut-TIn Report GPS', 'report-gps'],
    ['ITR - TOut - TIn Report GPS', 'report-gps'],
    ['SO', 'so'],
    ['SO YUNA', 'so'],
    ['SO GPS', 'so-gps'],
    ['SO WHOLESALE YUNA', 'so-wholesale-yuna'],
    ['SO WS YUNA', 'so-wholesale-yuna'],
    ['SO WHOLESALE GPS', 'so-wholesale-gps'],
    ['SO WS GPS', 'so-wholesale-gps'],
    ['Intercompany Report', 'intercompany'],
    ['Intercompany', 'intercompany'],
    ['List of SO - ITR', 'so-itr-list'],
    ['List of SO ITR', 'so-itr-list'],
    ['List_of_SO_ITR', 'so-itr-list'],
    ['Store Name', 'store-name'],
    ['Master Store', 'store-name'],
  ];

  for (const [sheetName, expectedId] of cases) {
    const match = matchSheetNameToTemplate(sheetName, catalog);
    assert.ok(match, `Expected sheet "${sheetName}" to match "${expectedId}"`);
    assert.equal(match.targetId, expectedId, `Sheet "${sheetName}" matched wrong target`);
  }
});

test('matchSheetNameToTemplate enforces GPS/YUNA/Wholesale/Report separation and skips non-importable tabs', () => {
  const catalog = buildImportTargetCatalog();

  assert.equal(matchSheetNameToTemplate('Report All', catalog), null);
  assert.equal(matchSheetNameToTemplate('Report All Open', catalog), null);
  assert.equal(matchSheetNameToTemplate('Ringkasan Gudang', catalog), null);
  assert.equal(matchSheetNameToTemplate('SJ Keluar (TOut)', catalog), null);
  assert.equal(matchSheetNameToTemplate('Catatan Internal', catalog), null);
  assert.equal(matchSheetNameToTemplate('Sheet1', catalog), null);

  // Ensure GPS variant never falls back to YUNA and vice versa
  assert.equal(matchSheetNameToTemplate('ITR GPS', catalog)?.targetId, 'itr-gps');
  assert.equal(matchSheetNameToTemplate('SO GPS', catalog)?.targetId, 'so-gps');
  assert.equal(
    matchSheetNameToTemplate('SO WHOLESALE GPS', catalog)?.targetId,
    'so-wholesale-gps'
  );
  assert.equal(
    matchSheetNameToTemplate('SO WHOLESALE YUNA', catalog)?.targetId,
    'so-wholesale-yuna'
  );
});

test('matchSheetNameToTemplate respects renamed navOverrides and user-created custom tables', () => {
  const customTables: CustomTableDef[] = [
    {
      id: 'custom:stok-harian',
      label: 'Stok Harian Toko',
      groupId: 'Laporan',
      subtitle: 'Custom',
      columns: [
        { key: 'kode', label: 'Kode Toko', type: 'text', width: '120px' },
        { key: 'qty', label: 'Qty', type: 'number', width: '90px' },
      ],
      rows: [],
      createdAt: '2026-01-01T00:00:00.000Z',
      updatedAt: '2026-01-01T00:00:00.000Z',
    },
  ];
  const navOverrides = {
    report: { label: 'Rekap Transfer YUNA' },
  };
  const catalog = buildImportTargetCatalog(customTables, navOverrides);

  const customMatch = matchSheetNameToTemplate('Stok Harian Toko', catalog);
  assert.equal(customMatch?.targetId, 'custom:stok-harian');
  assert.equal(customMatch?.confidence, 'exact');

  const renamedMatch = matchSheetNameToTemplate('Rekap Transfer YUNA', catalog);
  assert.equal(renamedMatch?.targetId, 'report');
  assert.equal(renamedMatch?.confidence, 'exact');
});

test('parseExcelWorkbookSheets parses multi-sheet .xlsx, strips 2-row app group headers, and dispatches each sheet', async () => {
  const customTables: CustomTableDef[] = [
    {
      id: 'custom:audit',
      label: 'Audit Gudang',
      groupId: 'Laporan',
      subtitle: '',
      columns: [
        { key: 'gudang', label: 'Gudang', type: 'text', width: '120px' },
        { key: 'selisih', label: 'Selisih', type: 'number', width: '90px' },
      ],
      rows: [],
      createdAt: '2026-01-01T00:00:00.000Z',
      updatedAt: '2026-01-01T00:00:00.000Z',
    },
  ];
  const catalog = buildImportTargetCatalog(customTables);

  const wb = XLSX.utils.book_new();

  // Sheet 1: Exported-style 2-row group header with leading "#" column for ITR - TOut - TIn Report YUNA
  const reportSheet = XLSX.utils.aoa_to_sheet([
    ['NO', 'INVENTORY TRANSFER REQUEST (ITR)', '', '', '', '', '', '', '', 'TRANSFER OUT (TOUT)'],
    ['#', 'Brand', 'ITR Number', 'ITR Status', 'ITR Date', 'From WH', 'To WH', 'Reason', 'ITR Qty', 'TO Number'],
    ['1', 'HYDRO FLASK', '263305099', 'Closed', '14.12.26', 'YOL10009', 'YNSIAREG', 'Put Away', '7', '263506186'],
  ]);
  XLSX.utils.book_append_sheet(wb, reportSheet, 'ITR - TOut - TIn Report YUNA');

  // Sheet 2: Store Name
  const storeSheet = XLSX.utils.aoa_to_sheet([
    ['Warehouse Code', 'Warehouse Name', 'City'],
    ['YRG10001', 'YUNA REGULAR', 'JAKARTA'],
    ['GRG10001', 'GPS REGULAR', 'JAKARTA'],
  ]);
  XLSX.utils.book_append_sheet(wb, storeSheet, 'Store Name');

  // Sheet 3: Custom table
  const customSheet = XLSX.utils.aoa_to_sheet([
    ['Gudang', 'Selisih'],
    ['YRG10001', '12'],
  ]);
  XLSX.utils.book_append_sheet(wb, customSheet, 'Audit Gudang');

  // Sheet 4: Unmatched notes sheet
  const notesSheet = XLSX.utils.aoa_to_sheet([['Note'], ['Ignore me']]);
  XLSX.utils.book_append_sheet(wb, notesSheet, 'Catatan');

  const bytes = XLSX.write(wb, { bookType: 'xlsx', type: 'array' }) as ArrayBuffer;
  const parsed = parseExcelWorkbookSheets(bytes, 'multi-upload.xlsx', catalog);

  assert.equal(parsed.sheets.length, 4);
  assert.equal(parsed.sheets[0].autoMatch?.targetId, 'report');
  assert.equal(parsed.sheets[0].strippedGroupHeader, true);
  assert.equal(parsed.sheets[0].dataRowCount, 1);
  assert.equal(parsed.sheets[0].previewHeaders[0], 'Brand');

  assert.equal(parsed.sheets[1].autoMatch?.targetId, 'store-name');
  assert.equal(parsed.sheets[1].dataRowCount, 2);

  assert.equal(parsed.sheets[2].autoMatch?.targetId, 'custom:audit');
  assert.equal(parsed.sheets[2].dataRowCount, 1);

  assert.equal(parsed.sheets[3].autoMatch, null);

  // Execute batch dispatch against mock handlers and verify parsed fields
  const calls: Record<string, unknown[]> = {};
  const mockHandlers: MultiSheetImportHandlers = {
    importItrRows: async (rows) => {
      calls.itr = rows;
      return rows.length;
    },
    importItrGpsRows: async (rows) => {
      calls['itr-gps'] = rows;
      return rows.length;
    },
    importItrReportRows: async (rows) => {
      calls.report = rows;
      return rows.length;
    },
    importItrReportGpsRows: async (rows) => {
      calls['report-gps'] = rows;
      return rows.length;
    },
    importSoReportRows: async (rows) => {
      calls.so = rows;
      return rows.length;
    },
    importSoGpsReportRows: async (rows) => {
      calls['so-gps'] = rows;
      return rows.length;
    },
    importSoWholesaleYunaRows: async (rows) => {
      calls['so-wholesale-yuna'] = rows;
      return rows.length;
    },
    importSoWholesaleGpsRows: async (rows) => {
      calls['so-wholesale-gps'] = rows;
      return rows.length;
    },
    importIntercompanyRows: async (rows) => {
      calls.intercompany = rows;
      return rows.length;
    },
    importItrListRows: async (rows) => {
      calls['so-itr-list'] = rows;
      return rows.length;
    },
    importStores: async (rows) => {
      calls['store-name'] = rows;
      return rows.length;
    },
    importCustomTableRows: async (tableId, rows) => {
      calls[tableId] = rows;
      return rows.length;
    },
  };

  const reportCount = await executeSheetImportToTarget(
    'report',
    parsed.sheets[0].rows,
    'append',
    mockHandlers,
    EMPTY_COUNTS,
    customTables
  );
  assert.equal(reportCount, 1);
  const reportRow = (calls.report as Array<{ brand: string; itrNumber: string; itrQty: number }>)[0];
  assert.equal(reportRow.brand, 'HYDRO FLASK');
  assert.equal(reportRow.itrNumber, '263305099');
  assert.equal(reportRow.itrQty, 7);

  const storeCount = await executeSheetImportToTarget(
    'store-name',
    parsed.sheets[1].rows,
    'append',
    mockHandlers,
    EMPTY_COUNTS,
    customTables
  );
  assert.equal(storeCount, 2);
  const storeRow = (calls['store-name'] as Array<{ warehouseCode: string; warehouseName: string }>)[0];
  assert.equal(storeRow.warehouseCode, 'YRG10001');
  assert.equal(storeRow.warehouseName, 'YUNA REGULAR');

  const customCount = await executeSheetImportToTarget(
    'custom:audit',
    parsed.sheets[2].rows,
    'append',
    mockHandlers,
    EMPTY_COUNTS,
    customTables
  );
  assert.equal(customCount, 1);
  const customRow = (calls['custom:audit'] as Array<{ gudang: string; selisih: number }>)[0];
  assert.equal(customRow.gudang, 'YRG10001');
  assert.equal(customRow.selisih, 12);
});

test('buildSampleMultiSheetWorkbookBytes generates sheets that round-trip match every template', () => {
  const catalog = buildImportTargetCatalog();
  const bytes = buildSampleMultiSheetWorkbookBytes(catalog);
  const parsed = parseExcelWorkbookSheets(bytes, 'sample.xlsx', catalog);

  assert.equal(parsed.sheets.length, catalog.length);
  for (let i = 0; i < catalog.length; i += 1) {
    assert.equal(
      parsed.sheets[i].autoMatch?.targetId,
      catalog[i].id,
      `Sample sheet "${parsed.sheets[i].sheetName}" failed to round-trip match "${catalog[i].id}"`
    );
    assert.equal(parsed.sheets[i].hasHeaderRow, true);
    assert.equal(parsed.sheets[i].dataRowCount, 0);
  }
});

test('parseExcelWorkbookSheetsAsync uses fast-xlsx engine, decodes XML entities & blanks accurately, and reads 25,000 rows swiftly', async () => {
  const catalog = buildImportTargetCatalog();
  const wb = XLSX.utils.book_new();

  // Sheet 1: 25,000 rows of SO WHOLESALE YUNA with XML special chars & empty middle columns
  const wsRows: string[][] = [
    [
      'Brand',
      'Customer Code',
      'Customer Name',
      'SO Number',
      'SO Status',
      'SO Status Cancel',
      'Ref Number',
      'SO Date',
      'SO Qty',
      'Remarks SO',
    ],
  ];
  for (let i = 0; i < 25000; i += 1) {
    wsRows.push([
      'HYDRO FLASK',
      'CW00001',
      i === 0 ? 'PT A & B <JAYA> "UTAMA"' : 'PT GRANDIA PRIMATAMA SENTOSA',
      String(261000000 + i),
      'Closed',
      '',
      '',
      '14.12.26',
      '15',
      'REMARKS ' + i,
    ]);
  }
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(wsRows), 'SO WHOLESALE YUNA');

  // Sheet 2: Store Name
  XLSX.utils.book_append_sheet(
    wb,
    XLSX.utils.aoa_to_sheet([
      ['Warehouse Code', 'Warehouse Name', 'City'],
      ['YRG10001', 'YUNA REGULAR & ONLINE', 'JAKARTA'],
    ]),
    'Store Name'
  );

  const bytes = new Uint8Array(XLSX.write(wb, { bookType: 'xlsx', type: 'array' }) as ArrayBuffer);

  const progressEvents: number[] = [];
  const t0 = performance.now();
  const parsed = await parseExcelWorkbookSheetsAsync(bytes, 'fast-test.xlsx', catalog, (p) => {
    if (p.phase === 'sheet') progressEvents.push(p.sheetIndex);
  });
  const elapsed = performance.now() - t0;

  assert.equal(parsed.engine, 'fast-xlsx');
  assert.equal(parsed.sheets.length, 2);
  assert.deepEqual(progressEvents, [0, 1]);

  assert.equal(parsed.sheets[0].autoMatch?.targetId, 'so-wholesale-yuna');
  assert.equal(parsed.sheets[0].dataRowCount, 25000);
  // Verify XML entities & middle empty cells preserved at exact column indices
  assert.equal(parsed.sheets[0].rows[1][2], 'PT A & B <JAYA> "UTAMA"');
  assert.equal(parsed.sheets[0].rows[1][5], '');
  assert.equal(parsed.sheets[0].rows[1][6], '');
  assert.equal(parsed.sheets[0].rows[1][7], '14.12.26');
  assert.equal(parsed.sheets[0].rows[1][8], '15');

  assert.equal(parsed.sheets[1].autoMatch?.targetId, 'store-name');
  assert.equal(parsed.sheets[1].rows[1][1], 'YUNA REGULAR & ONLINE');

  // Must finish 25,000 rows well under 2 seconds (vs ~3s with SheetJS)
  assert.ok(elapsed < 2000, `Expected fast-xlsx parse under 2000ms, got ${Math.round(elapsed)}ms`);
});

