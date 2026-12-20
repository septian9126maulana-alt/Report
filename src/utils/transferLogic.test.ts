import test from 'node:test';
import assert from 'node:assert/strict';
import {
  applyDeliveryBrandRule,
  applyPoGpsFilterRule,
  buildRowsFromPastedCells,
  computeKpiStats,
  computeNextCellPosition,
  computeWarehouseSummary,
  createEmptyITRDefaults,
  createEmptyStoreDefaults,
  exportToCsvGeneric,
  filterAndSortGeneric,
  filterAndSortRecords,
  formatDecimalQty,
  formatGridSelectionToTsv,
  getSelectedCellRange,
  INTERCOMPANY_COLUMNS,
  ITR_COLUMNS,
  ITR_GPS_COLUMNS,
  ITR_REPORT_COLUMNS,
  mapParsedRowsToITR,
  mapParsedRowsToITRReport,
  mapParsedRowsToItrList,
  mapParsedRowsToPoReport,
  mapParsedRowsToSoWholesale,
  mapParsedRowsToStores,
  paginateRecords,
  parseDelimitedText,
  PO_REPORT_COLUMNS,
  SO_WHOLESALE_COLUMNS,
  SO_WHOLESALE_GPS_COLUMNS,
  STORE_COLUMNS,
  syncDeliveryBrandAfterBrandEdit,
  syncIntercompanyToPoReport,
  syncItrListToItr,
  syncItrListToPoReport,
  syncItrReportToItr,
  syncStoresToItr,
  syncStoresToPoReport,
} from './transferLogic';
import {
  extractFilterBucket,
  getColumnBucketIndex,
  matchesColumnFilter,
  parseFlexibleDate,
  searchColumnBuckets,
} from './dateFilter';
import {
  SEED_INTERCOMPANY_REPORT_RECORDS,
  SEED_ITR_LIST_RECORDS,
  SEED_ITR_RECORDS,
  SEED_ITR_REPORT_RECORDS,
  SEED_SO_REPORT_RECORDS,
  SEED_STORES,
} from '../data/seedData';
import type { ITRRecord } from '../types/transfer';

test('dateFilter parses DD.MM.YY, DD/MM/YYYY, YYYY-MM-DD and filters by date/month/year/empty', () => {
  assert.equal(parseFlexibleDate('10.04.19')?.monthLabel, 'Apr 2019');
  assert.equal(parseFlexibleDate('19/04/2026')?.yearKey, '2026');
  assert.equal(parseFlexibleDate('2026-11-15')?.monthKey, '2026-11');
  assert.equal(extractFilterBucket('', 'date').label, '(Kosong)');

  assert.equal(
    matchesColumnFilter('12.04.19', { mode: 'month', selected: ['2019-04'] }),
    true
  );
  assert.equal(
    matchesColumnFilter('12.04.19', { mode: 'month', selected: ['2019-05'] }),
    false
  );
  assert.equal(
    matchesColumnFilter('12.04.19', { mode: 'year', selected: ['2019'] }),
    true
  );
  assert.equal(
    matchesColumnFilter('', { mode: 'date', selected: ['__EMPTY__'] }),
    true
  );
});

test('computeKpiStats counts seed 24 rows accurately', () => {
  const stats = computeKpiStats(SEED_ITR_REPORT_RECORDS);
  assert.deepEqual(stats, {
    total: 24,
    open: 4,
    inTransit: 2,
    closed: 17,
    cancelled: 1,
  });
});

test('filterAndSortRecords supports multi-select column filters and KPI status', () => {
  const filtered = filterAndSortRecords(SEED_ITR_RECORDS, {
    search: '',
    brand: 'ALL',
    warehouse: 'ALL',
    reason: 'ALL',
    kpiFilter: 'Open',
    columnFilters: {
      itrDate: { mode: 'month', selected: ['2019-04'] },
    },
    sortBy: 'itrNumber',
    sortDir: 'asc',
  });
  assert.equal(filtered.length, 4);
  assert.equal(filtered[0].itrNumber, '193300019');
});

test('ITR - TOut - TIn Report -> ITR 1-way sync copies 11 fields by TO Number without mutating Report', () => {
  const itrCopy: ITRRecord[] = [
    {
      ...SEED_ITR_RECORDS[1],
      toNumber: '193500003',
      iReapToDocNumber: '',
      toStatusCancel: '',
      tOutDate: '',
      tOutQty: 0,
      tInNumber: '',
      iReapTInDocNumber: '',
      tInStatusCancel: '',
      tInDate: '',
      tInQty: 0,
      remarks: '',
      toRemarks: '',
    },
  ];
  const { updatedRecords, syncedCount } = syncItrReportToItr(itrCopy, SEED_ITR_REPORT_RECORDS);
  assert.equal(syncedCount, 1);
  assert.equal(updatedRecords[0].toStatusCancel, 'N');
  assert.equal(updatedRecords[0].tInNumber, '193600001');
  assert.equal(updatedRecords[0].toRemarks, 'Delivered');
});

test('Store Name links From WH -> Filter and To WH -> Store Name on ITR, and Store Code -> Store Name on SO', () => {
  const itrBlank: ITRRecord[] = [
    {
      ...SEED_ITR_RECORDS[1],
      fromWarehouse: 'YRG10001',
      toWarehouse: 'BPKDSSPI',
      filter: '',
      storeName: '',
    },
  ];
  const itrRes = syncStoresToItr(itrBlank, SEED_STORES);
  assert.equal(itrRes.syncedCount, 1);
  assert.equal(itrRes.updatedRecords[0].filter, 'YUNA REGULAR');
  assert.equal(itrRes.updatedRecords[0].storeName, 'BRATPACK PONDOK INDAH MALL');

  const soBlank = [{ ...SEED_SO_REPORT_RECORDS[0], storeCode: 'BPKDSCGI', storeName: '' }];
  const soRes = syncStoresToPoReport(soBlank, SEED_STORES);
  assert.equal(soRes.syncedCount, 1);
  assert.equal(soRes.updatedRecords[0].storeName, 'BRATPACK GRAND INDONESIA');
});

test('List of SO / ITR syncs dates into ITR and SO, and PO GPS sets Filter = YUNA REGULAR', () => {
  const itrBlank: ITRRecord[] = [
    {
      ...SEED_ITR_RECORDS[1],
      itrNumber: '193300001',
      postingDate: '',
      dateOfUpdate: '',
      dueDate: '',
      generationTime: '',
    },
  ];
  const itrListRes = syncItrListToItr(itrBlank, SEED_ITR_LIST_RECORDS, SEED_STORES);
  assert.equal(itrListRes.syncedCount, 1);
  assert.equal(itrListRes.updatedRecords[0].generationTime, '08:45');
  // From WH matched Store Name YRG10001 so Filter stays 'YUNA REGULAR'
  assert.equal(itrListRes.updatedRecords[0].filter, 'YUNA REGULAR');

  const soWithPo = applyPoGpsFilterRule([
    { ...SEED_SO_REPORT_RECORDS[0], poGps: 'PO-123', filter: '' },
    { ...SEED_SO_REPORT_RECORDS[0], poGps: '', filter: 'YUNA REGULAR' },
  ]);
  assert.equal(soWithPo[0].filter, 'YUNA REGULAR');
  assert.equal(soWithPo[1].filter, '');

  const soFromList = syncItrListToPoReport(
    [{ ...SEED_SO_REPORT_RECORDS[0], soYuna: '202100045', dueDate: '' }],
    SEED_ITR_LIST_RECORDS
  );
  assert.equal(soFromList.syncedCount, 1);
  assert.equal(soFromList.updatedRecords[0].dueDate, '17.04.19');
});

test('Intercompany Report -> SO 1-way sync copies DO YUNA..TI Retur Qty by TO Number', () => {
  const soBlank = [
    {
      ...SEED_SO_REPORT_RECORDS[0],
      toNumber: '193500000',
      doYuna: '',
      grpoGps: '',
      tiNumber: '',
      tiQty: 0,
    },
  ];
  const res = syncIntercompanyToPoReport(soBlank, SEED_INTERCOMPANY_REPORT_RECORDS);
  assert.equal(res.syncedCount, 1);
  assert.equal(res.updatedRecords[0].doYuna, 'DO-YUN-7001');
  assert.equal(res.updatedRecords[0].grpoGps, 'GRPO-8001');
  assert.equal(res.updatedRecords[0].tiNumber, '193600002');
  assert.equal(res.updatedRecords[0].tiQty, 40);
});

test('Parsers map ITR, ITR Report, 41/50-col SO, List of SO/ITR (with Date Copy), and Stores accurately', () => {
  const itrRows = parseDelimitedText(
    'Prepare\tFilter\tStore Name\tBrand\tITR Number\tITR Qty\tITR Status\nDONE\tYUNA REGULAR\tSIS SOGO CP\tTIMBUK2\t193399999\t24\tOpen'
  );
  const mappedItr = mapParsedRowsToITR(itrRows, 1);
  assert.equal(mappedItr[0].storeName, 'SIS SOGO CP');
  assert.equal(mappedItr[0].itrQty, 24);

  const repRows = parseDelimitedText(
    'Brand\tITR Number\tITR Status\tITR Qty\tTO Number\nTIMBUK2\t193388888\tClosed\t50\t193588888'
  );
  const mappedRep = mapParsedRowsToITRReport(repRows, 1);
  assert.equal(mappedRep[0].itrStatus, 'Closed');
  assert.equal(mappedRep[0].toNumber, '193588888');

  // 41-col positional SO fallback (starting from Brand)
  const po41 = new Array(41).fill('');
  po41[0] = 'FITFLOP';
  po41[1] = 'FFLDSSEI';
  po41[2] = 'PO-777';
  const mappedPo = mapParsedRowsToPoReport([po41], 1);
  assert.equal(mappedPo[0].brand, 'FITFLOP');
  assert.equal(mappedPo[0].poGps, 'PO-777');

  const listRows = parseDelimitedText(
    'Date Copy\tDocument Number\tPosting Date\tFilter\tTo Warehouse Code\tTotal Quantity\n15.04.19\t193300099\t15.04.19\tYUNA REGULAR\tBPKDSCGI\t33'
  );
  const mappedList = mapParsedRowsToItrList(listRows, 1);
  assert.equal(mappedList[0].dateCopy, '15.04.19');
  assert.equal(mappedList[0].documentNumber, '193300099');
  assert.equal(mappedList[0].totalQuantity, 33);

  const storeRows = parseDelimitedText(
    'Warehouse Code\tWarehouse Name\tCity\tCHANNEL\nWH01\tSTORE TEST\tJakarta\tSIS'
  );
  const mappedStore = mapParsedRowsToStores(storeRows);
  assert.equal(mappedStore[0].warehouseCode, 'WH01');
  assert.equal(mappedStore[0].warehouseName, 'STORE TEST');
});

test('Selection range, pagination, CSV export, and warehouse summary work properly', () => {
  const rows = SEED_ITR_RECORDS.slice(0, 3);
  const range = getSelectedCellRange(
    rows,
    ITR_COLUMNS,
    { rowId: rows[0].id, colKey: 'itrNumber' },
    { rowId: rows[1].id, colKey: 'dateOfUpdate' }
  );
  assert.equal(range.size, 6);

  const csv = exportToCsvGeneric(rows as unknown as Array<Record<string, unknown>>, ITR_COLUMNS as never);
  assert.ok(csv.startsWith('NO,Document Number,Posting Date,Date of Update,Due Date'));

  const page1 = paginateRecords(SEED_ITR_RECORDS, 1, 10);
  assert.equal(page1.slice.length, 10);
  assert.equal(page1.totalPages, 3);
  assert.equal(formatDecimalQty(50), '50.00');

  const summary = computeWarehouseSummary(rows);
  assert.ok(summary.length > 0);

  const genericFiltered = filterAndSortGeneric(
    SEED_ITR_LIST_RECORDS as unknown as Array<Record<string, unknown>>,
    { search: '193300013' }
  );
  assert.equal(genericFiltered.length, 1);
});

test('parseDelimitedText preserves leading/trailing empty columns and completely empty rows', () => {
  // Leading empty row, middle empty row, trailing empty row, and leading/trailing empty tabs
  const excelClipboard = '\r\n\tYUNA REGULAR\t\r\n\r\n\t\tBRATPACK\r\n\r\n';
  const matrix = parseDelimitedText(excelClipboard);
  assert.equal(matrix.length, 5);
  assert.deepEqual(matrix[0], ['']);
  assert.deepEqual(matrix[1], ['', 'YUNA REGULAR', '']);
  assert.deepEqual(matrix[2], ['']);
  assert.deepEqual(matrix[3], ['', '', 'BRATPACK']);
  assert.deepEqual(matrix[4], ['']);

  // 3 completely empty rows copied from Excel (3 lines + 1 Excel trailing CRLF)
  const threeEmpty = parseDelimitedText('\r\n\r\n\r\n');
  assert.equal(threeEmpty.length, 3);
});

test('All 6 template mappers preserve empty rows & empty columns without fabricated defaults', () => {
  const withBlanks = parseDelimitedText('\tYUNA REGULAR\tSIS A\n\n\tYUNA REGULAR\tSIS B\n');

  const itr = mapParsedRowsToITR(withBlanks, 1);
  assert.equal(itr.length, 3);
  assert.equal(itr[0].rowNo, 1);
  assert.equal(itr[0].itrNumber, '');
  assert.equal(itr[0].postingDate, 'YUNA REGULAR');
  assert.equal(itr[1].rowNo, 2);
  assert.equal(itr[1].itrNumber, '');
  assert.equal(itr[1].status, '');
  assert.equal(itr[2].rowNo, 3);
  assert.equal(itr[2].dateOfUpdate, 'SIS B');

  const rep = mapParsedRowsToITRReport(withBlanks, 1);
  assert.equal(rep.length, 3);
  assert.equal(rep[1].itrNumber, '');
  assert.equal(rep[1].itrStatus, '');

  const so = mapParsedRowsToPoReport(withBlanks, 1, false);
  assert.equal(so.length, 3);
  assert.equal(so[1].rowNo, 2);

  const ic = mapParsedRowsToPoReport(withBlanks, 1, true);
  assert.equal(ic.length, 3);
  assert.equal(ic[1].rowNo, 2);

  const list = mapParsedRowsToItrList(withBlanks, 1);
  assert.equal(list.length, 3);
  assert.equal(list[1].documentStatus, '');

  const stores = mapParsedRowsToStores(withBlanks);
  assert.equal(stores.length, 3);
  assert.equal(stores[0].warehouseCode, '');
  assert.equal(stores[0].warehouseName, 'YUNA REGULAR');
  assert.equal(stores[1].warehouseCode, '');
  assert.equal(stores[1].warehouseName, '');

  // Single column with header + empty row in middle
  const singleCol = parseDelimitedText('TO Number\n193500001\n\n193500003\n');
  const singleMapped = mapParsedRowsToITR(singleCol, 1);
  assert.equal(singleMapped.length, 3);
  assert.equal(singleMapped[0].toNumber, '193500001');
  assert.equal(singleMapped[1].toNumber, '');
  assert.equal(singleMapped[2].toNumber, '193500003');
});

test('formatGridSelectionToTsv and buildRowsFromPastedCells round-trip empty cells and rows', () => {
  const rows: ITRRecord[] = [
    { ...SEED_ITR_RECORDS[0], itrNumber: '', postingDate: '16.10.23', dateOfUpdate: '16.10.23' },
    { ...SEED_ITR_RECORDS[1], itrNumber: '', postingDate: '', dateOfUpdate: '' },
    { ...SEED_ITR_RECORDS[2], itrNumber: '', postingDate: '18.10.23', dateOfUpdate: '18.10.23' },
  ];
  const tsv = formatGridSelectionToTsv(
    rows as unknown as Array<ITRRecord & Record<string, unknown>>,
    ITR_COLUMNS as never,
    { rowId: rows[0].id, colKey: 'itrNumber' },
    { rowId: rows[2].id, colKey: 'dateOfUpdate' }
  );
  const parsedBack = parseDelimitedText(tsv);
  assert.equal(parsedBack.length, 3);
  assert.equal(parsedBack[0][0], ''); // Document Number is empty and NOT shifted!
  assert.equal(parsedBack[0][1], '16.10.23');
  assert.deepEqual(parsedBack[1], ['', '', '']); // Completely empty middle row preserved!

  const builtItr = buildRowsFromPastedCells(
    ITR_COLUMNS,
    [{ storeName: 'TOKO A' }, {}, { storeName: 'TOKO C', itrQty: '12' }],
    (rowNo) => createEmptyITRDefaults(rowNo),
    10
  );
  assert.equal(builtItr.length, 3);
  assert.equal(builtItr[0].rowNo, 10);
  assert.equal(builtItr[1].rowNo, 11);
  assert.equal(builtItr[1].storeName, '');
  assert.equal(builtItr[1].status, '');
  assert.equal(builtItr[2].rowNo, 12);
  assert.equal(builtItr[2].itrQty, 12);

  const builtStores = buildRowsFromPastedCells(
    STORE_COLUMNS,
    [{}, { warehouseCode: 'WH-X', warehouseName: '' }],
    () => createEmptyStoreDefaults(),
    1
  );
  assert.equal(builtStores.length, 2);
  assert.equal(builtStores[0].warehouseCode, '');
  assert.equal(builtStores[1].warehouseCode, 'WH-X');
  assert.equal(builtStores[1].warehouseName, '');
});

test('parseDelimitedText fast-path and quoted path handle 10,000 rows accurately and swiftly', () => {
  // Quoted CSV path (embedded comma, newline, escaped quotes)
  const quotedCsv = 'Brand,Remarks\n"TIMBUK2","Line 1\n""Quoted"", ok"\n,\n';
  const parsedQuoted = parseDelimitedText(quotedCsv);
  assert.equal(parsedQuoted.length, 3);
  assert.deepEqual(parsedQuoted[1], ['TIMBUK2', 'Line 1\n"Quoted", ok']);
  assert.deepEqual(parsedQuoted[2], ['', '']);

  // Unquoted TSV fast-path with 10,000 rows + empty cells
  const lines: string[] = ['Prepare\tFilter\tStore Name\tBrand\tITR Number'];
  for (let i = 0; i < 10000; i++) {
    lines.push(`\tYUNA REGULAR\tSTORE ${i % 50}\tBRAND_${i % 10}\t1933${String(i).padStart(5, '0')}`);
  }
  const bigTsv = lines.join('\r\n') + '\r\n';
  const t0 = performance.now();
  const parsedBig = parseDelimitedText(bigTsv);
  const elapsed = performance.now() - t0;

  assert.equal(parsedBig.length, 10001);
  assert.equal(parsedBig[1][0], '');
  assert.equal(parsedBig[10000][4], '193309999');
  assert.ok(elapsed < 1500, `Expected 10k-row parse < 1500ms, got ${elapsed.toFixed(1)}ms`);
});

test('filterAndSortGeneric handles 10,000 rows with O(1) compiled column filters, search, and fast no-op path', () => {
  const bigRows: Array<Record<string, unknown>> = [];
  for (let i = 0; i < 10000; i++) {
    bigRows.push({
      id: `row-${i}`,
      rowNo: i + 1,
      brand: `BRAND_${i % 20}`,
      itrNumber: `1933${String(i).padStart(5, '0')}`,
      itrDate: i % 2 === 0 ? '10.04.19' : '15.05.20',
      storeName: `STORE ${i % 100}`,
    });
  }

  // No-op fast path returns exact same array reference
  const noop = filterAndSortGeneric(bigRows, {});
  assert.equal(noop, bigRows);

  // Compiled multi-select filter + search + numeric sort
  const t0 = performance.now();
  const res = filterAndSortGeneric(bigRows, {
    search: 'store 42',
    searchKeys: ['storeName', 'itrNumber', 'brand'],
    columnFilters: {
      itrDate: { mode: 'month', selected: ['2019-04'] },
      brand: { mode: 'date', selected: ['BRAND_2'] },
    },
    sortBy: 'itrNumber',
    sortDir: 'desc',
  });
  const elapsed = performance.now() - t0;

  // i % 100 === 42 => i % 20 === 2 and i % 2 === 0 => all 100 matching rows pass
  assert.equal(res.length, 100);
  assert.equal(res[0].itrNumber, '193309942');
  assert.equal(res[res.length - 1].itrNumber, '193300042');
  assert.ok(elapsed < 1500, `Expected 10k-row filter+sort < 1500ms, got ${elapsed.toFixed(1)}ms`);
});

test('Sync helpers preserve original array reference (copy-on-write) when 0 rows change', () => {
  const syncedStoresItr = syncStoresToItr(SEED_ITR_RECORDS, SEED_STORES);
  const secondStoresItr = syncStoresToItr(syncedStoresItr.updatedRecords, SEED_STORES);
  assert.equal(secondStoresItr.syncedCount, 0);
  assert.equal(secondStoresItr.updatedRecords, syncedStoresItr.updatedRecords);

  const syncedReportItr = syncItrReportToItr(SEED_ITR_RECORDS, SEED_ITR_REPORT_RECORDS);
  const secondReportItr = syncItrReportToItr(syncedReportItr.updatedRecords, SEED_ITR_REPORT_RECORDS);
  assert.equal(secondReportItr.syncedCount, 0);
  assert.equal(secondReportItr.updatedRecords, syncedReportItr.updatedRecords);

  const syncedSoIc = syncIntercompanyToPoReport(
    SEED_SO_REPORT_RECORDS,
    SEED_INTERCOMPANY_REPORT_RECORDS
  );
  const secondSoIc = syncIntercompanyToPoReport(
    syncedSoIc.updatedRecords,
    SEED_INTERCOMPANY_REPORT_RECORDS
  );
  assert.equal(secondSoIc.syncedCount, 0);
  assert.equal(secondSoIc.updatedRecords, syncedSoIc.updatedRecords);
});

test('computeNextCellPosition moves accurately with Arrow keys, Ctrl+Arrow, Shift+Arrow, Tab wrap, Home/End, and PageUp/Down', () => {
  // Basic 4-way movement
  assert.deepEqual(
    computeNextCellPosition({ rowCount: 5, colCount: 10, currentRow: 1, currentCol: 2, key: 'ArrowRight' }),
    { nextRow: 1, nextCol: 3, handled: true, expandSelection: false }
  );
  assert.deepEqual(
    computeNextCellPosition({ rowCount: 5, colCount: 10, currentRow: 1, currentCol: 2, key: 'ArrowLeft' }),
    { nextRow: 1, nextCol: 1, handled: true, expandSelection: false }
  );
  assert.deepEqual(
    computeNextCellPosition({ rowCount: 5, colCount: 10, currentRow: 1, currentCol: 2, key: 'ArrowDown' }),
    { nextRow: 2, nextCol: 2, handled: true, expandSelection: false }
  );
  assert.deepEqual(
    computeNextCellPosition({ rowCount: 5, colCount: 10, currentRow: 1, currentCol: 2, key: 'ArrowUp' }),
    { nextRow: 0, nextCol: 2, handled: true, expandSelection: false }
  );

  // Clamping at boundaries
  assert.deepEqual(
    computeNextCellPosition({ rowCount: 5, colCount: 10, currentRow: 0, currentCol: 0, key: 'ArrowLeft' }),
    { nextRow: 0, nextCol: 0, handled: true, expandSelection: false }
  );
  assert.deepEqual(
    computeNextCellPosition({ rowCount: 5, colCount: 10, currentRow: 4, currentCol: 9, key: 'ArrowRight' }),
    { nextRow: 4, nextCol: 9, handled: true, expandSelection: false }
  );

  // Shift+Arrow expands selection block
  assert.deepEqual(
    computeNextCellPosition({
      rowCount: 5,
      colCount: 10,
      currentRow: 2,
      currentCol: 3,
      key: 'ArrowRight',
      shiftKey: true,
    }),
    { nextRow: 2, nextCol: 4, handled: true, expandSelection: true }
  );

  // Ctrl+Arrow jumps to edge
  assert.deepEqual(
    computeNextCellPosition({
      rowCount: 20,
      colCount: 50,
      currentRow: 5,
      currentCol: 10,
      key: 'ArrowRight',
      ctrlOrMetaKey: true,
    }),
    { nextRow: 5, nextCol: 49, handled: true, expandSelection: false }
  );
  assert.deepEqual(
    computeNextCellPosition({
      rowCount: 20,
      colCount: 50,
      currentRow: 5,
      currentCol: 10,
      key: 'ArrowDown',
      ctrlOrMetaKey: true,
    }),
    { nextRow: 19, nextCol: 10, handled: true, expandSelection: false }
  );

  // Tab wraps to next row, Shift+Tab wraps to previous row
  assert.deepEqual(
    computeNextCellPosition({ rowCount: 5, colCount: 3, currentRow: 0, currentCol: 2, key: 'Tab' }),
    { nextRow: 1, nextCol: 0, handled: true, expandSelection: false }
  );
  assert.deepEqual(
    computeNextCellPosition({
      rowCount: 5,
      colCount: 3,
      currentRow: 1,
      currentCol: 0,
      key: 'Tab',
      shiftKey: true,
    }),
    { nextRow: 0, nextCol: 2, handled: true, expandSelection: false }
  );

  // Home / End / Ctrl+Home / Ctrl+End / PageDown / PageUp
  assert.deepEqual(
    computeNextCellPosition({ rowCount: 25, colCount: 12, currentRow: 8, currentCol: 5, key: 'Home' }),
    { nextRow: 8, nextCol: 0, handled: true, expandSelection: false }
  );
  assert.deepEqual(
    computeNextCellPosition({
      rowCount: 25,
      colCount: 12,
      currentRow: 8,
      currentCol: 5,
      key: 'End',
      ctrlOrMetaKey: true,
    }),
    { nextRow: 24, nextCol: 11, handled: true, expandSelection: false }
  );
  assert.deepEqual(
    computeNextCellPosition({ rowCount: 25, colCount: 12, currentRow: 8, currentCol: 5, key: 'PageDown' }),
    { nextRow: 18, nextCol: 5, handled: true, expandSelection: false }
  );
  assert.deepEqual(
    computeNextCellPosition({ rowCount: 25, colCount: 12, currentRow: 4, currentCol: 5, key: 'PageUp' }),
    { nextRow: 0, nextCol: 5, handled: true, expandSelection: false }
  );

  // Empty table or unhandled key
  assert.equal(
    computeNextCellPosition({ rowCount: 0, colCount: 10, currentRow: 0, currentCol: 0, key: 'ArrowRight' }).handled,
    false
  );
  assert.equal(
    computeNextCellPosition({ rowCount: 5, colCount: 10, currentRow: 0, currentCol: 0, key: 'KeyA' }).handled,
    false
  );
});

test('All 10 templates match exact column counts and ordered SAP headers from reference screenshots', () => {
  // 1 & 2. SO GPS & SO YUNA (13 columns)
  assert.deepEqual(
    PO_REPORT_COLUMNS.map((c) => c.label),
    [
      'Document Number',
      'Posting Date',
      'Date of Update',
      'Due Date',
      'Generation Time',
      'Filter',
      'To Warehouse Code',
      'Store Name',
      'Customer/Vendor Code',
      'Total Quantity',
      'Remarks',
      'Document Status',
      'BRAND',
    ]
  );

  // 3. ITR YUNA (12 columns)
  assert.deepEqual(
    ITR_COLUMNS.map((c) => c.label),
    [
      'Document Number',
      'Posting Date',
      'Date of Update',
      'Due Date',
      'Generation Time',
      'Filter',
      'To Warehouse Code',
      'Store Name',
      'Customer/Vendor Code',
      'Total Quantity',
      'Remarks',
      'Document Status',
    ]
  );

  // 4. ITR GPS (19 columns)
  assert.deepEqual(
    ITR_GPS_COLUMNS.map((c) => c.label),
    [
      'Document Number',
      'Posting Date',
      'Date of Update',
      'Due Date',
      'Generation Time',
      'Filter',
      'To Warehouse Code',
      'Store Name',
      'Customer/Vendor Code',
      'Total Quantity',
      'Total Qty',
      'Remarks',
      'Document Status',
      'Creatn Time - Incl. Secs',
      'Update Full Time',
      'Cancelation Date',
      'Creation Date',
      'Date of Reporting',
      'Document Date',
    ]
  );

  // 5 & 6. ITR - TOut - TIn Report YUNA & GPS (20 columns)
  assert.equal(ITR_REPORT_COLUMNS.length, 20);
  assert.equal(ITR_REPORT_COLUMNS[0].label, 'Brand');
  assert.equal(ITR_REPORT_COLUMNS[19].label, 'TO Remarks');

  // 7. Intercompany Report (41 columns)
  assert.equal(INTERCOMPANY_COLUMNS.length, 41);
  assert.equal(INTERCOMPANY_COLUMNS[0].label, 'Brand');
  assert.equal(INTERCOMPANY_COLUMNS[40].label, 'TI Retur Qty');

  // 8. SO WHOLESALE GPS (16 columns: Qty SO & Qty Delivery)
  assert.equal(SO_WHOLESALE_GPS_COLUMNS.length, 16);
  assert.equal(SO_WHOLESALE_GPS_COLUMNS[8].label, 'Qty SO');
  assert.equal(SO_WHOLESALE_GPS_COLUMNS[14].label, 'Qty Delivery');

  // 9. SO WHOLESALE YUNA (16 columns: SO Qty & DO Qty)
  assert.equal(SO_WHOLESALE_COLUMNS.length, 16);
  assert.equal(SO_WHOLESALE_COLUMNS[8].label, 'SO Qty');
  assert.equal(SO_WHOLESALE_COLUMNS[14].label, 'DO Qty');

  // 10. Store Name (27 columns)
  assert.deepEqual(
    STORE_COLUMNS.map((c) => c.label),
    [
      'Warehouse Code',
      'Warehouse Name',
      'Street',
      'Block',
      'Zip Code',
      'City',
      'County',
      'Country',
      'State',
      'Location',
      'Building/Floor/Room',
      'Default Bin Internal Number',
      'Inactive',
      'Warehouse Type',
      'Tax Office',
      'Address Name 2',
      'Address Name 3',
      'Business Partner Code',
      'Store Phone Number',
      'Close Date 1',
      'Close Date 2',
      'SQM',
      'STAFF',
      'OPEN STORE',
      'CONCEPT STORE',
      'CHANNEL',
      'Creation Date - History',
    ]
  );

  // Verify 13-col positional SO, 19-col positional ITR GPS, SO WHOLESALE GPS headers, and 27-col Store parsing
  const so13 = parseDelimitedText(
    '261058337\t10.11.26\t10.11.26\t10.11.26\t17:25\t\t\tJAKARTA PREMIUM OUTLETS\tBUKIT MAS ABADI\t2\tIT HYD 2 PCS\tOpen\tHYDROFLASK'
  );
  const mappedSo13 = mapParsedRowsToPoReport(so13, 1, false);
  assert.equal(mappedSo13[0].soYuna, '261058337');
  assert.equal(mappedSo13[0].customerVendorCode, 'BUKIT MAS ABADI');
  assert.equal(mappedSo13[0].soQty, 2);
  assert.equal(mappedSo13[0].soStatus, 'Open');
  assert.equal(mappedSo13[0].brand, 'HYDROFLASK');

  const itrGps19 = parseDelimitedText(
    '253300329\t24.01.25\t24.01.25\t24.01.25\t13:43\tGPS WHOLESALE\tGPS REGULAR\t\t\t1\t0\t253300329-GWH\tOpen\t134357\t13:43:57\t\t24.01.25\t\t'
  );
  const mappedItrGps19 = mapParsedRowsToITR(itrGps19, 1, undefined, ITR_GPS_COLUMNS);
  assert.equal(mappedItrGps19[0].itrNumber, '253300329');
  assert.equal(mappedItrGps19[0].itrQty, 1);
  assert.equal(mappedItrGps19[0].totalQty, 0);
  assert.equal(mappedItrGps19[0].creationTimeInclSecs, '134357');
  assert.equal(mappedItrGps19[0].updateFullTime, '13:43:57');
  assert.equal(mappedItrGps19[0].creationDate, '24.01.25');

  const wsGps = parseDelimitedText(
    'Brand\tCustomer Code\tSO Number\tQty SO\tDO Number\tQty Delivery\nFITFLOP\tC01\t19100001\t15\t19110001\t15'
  );
  const mappedWsGps = mapParsedRowsToSoWholesale(wsGps, 1);
  assert.equal(mappedWsGps[0].soQty, 15);
  assert.equal(mappedWsGps[0].doQty, 15);

  const store27 = parseDelimitedText(
    'Warehouse Code\tWarehouse Name\tBlock\tZip Code\tCountry\tTax Office\tCreation Date - History\n01\tGeneral Warehouse\tB1\t10350\tID\tKPP01\t01.01.18'
  );
  const mappedStore27 = mapParsedRowsToStores(store27);
  assert.equal(mappedStore27[0].block, 'B1');
  assert.equal(mappedStore27[0].zipCode, '10350');
  assert.equal(mappedStore27[0].country, 'ID');
  assert.equal(mappedStore27[0].taxOffice, 'KPP01');
  assert.equal(mappedStore27[0].creationDateHistory, '01.01.18');
});

test('ITR and SO header matching maps duplicate KM READING and Brand/BRAND in order and preserves 41/50/72-col positional SO imports', () => {
  const headerTsv = [
    'Brand\tDEPARTURE TIME\tKM READING\tARIVEL TIME\tKM READING\tBRAND\t\tAWB\tDRIVER\tITR Number',
    'HERSCHEL\t08:15\t12000\t10:45\t12045\tHERSCHEL-DEL\tSKIP\tAWB-889\tBudi\t193377777',
  ].join('\n');
  const parsed = parseDelimitedText(headerTsv);
  const mappedItr = mapParsedRowsToITR(parsed, 1);
  assert.equal(mappedItr[0].brand, 'HERSCHEL');
  assert.equal(mappedItr[0].departureTime, '08:15');
  assert.equal(mappedItr[0].kmReadingDeparture, '12000');
  assert.equal(mappedItr[0].arivelTime, '10:45');
  assert.equal(mappedItr[0].kmReadingArrival, '12045');
  assert.equal(mappedItr[0].deliveryBrand, 'HERSCHEL-DEL');
  assert.equal(mappedItr[0].awb, 'AWB-889');
  assert.equal(mappedItr[0].driver, 'Budi');
  assert.equal(mappedItr[0].itrNumber, '193377777');

  // Legacy 50-col positional SO import (without the 22 delivery columns)
  const po50 = new Array(50).fill('');
  po50[0] = 'DONE';
  po50[9] = 'TIMBUK2';
  po50[10] = 'BPKDSCGI';
  po50[11] = 'PO-LEGACY-50';
  const mapped50 = mapParsedRowsToPoReport([po50], 1, false);
  assert.equal(mapped50[0].prepare, 'DONE');
  assert.equal(mapped50[0].brand, 'TIMBUK2');
  assert.equal(mapped50[0].storeCode, 'BPKDSCGI');
  assert.equal(mapped50[0].poGps, 'PO-LEGACY-50');

  // New 72-col positional SO import (Brand -> SO YUNA -> 22 delivery columns -> Store Code -> PO GPS)
  const po72 = new Array(72).fill('');
  po72[0] = 'DONE';
  po72[9] = 'FITFLOP';
  po72[10] = 'SO-YUNA-72';
  po72[11] = '09:00';
  po72[29] = 'Pak Joko';
  po72[33] = 'FFLDSSEI';
  po72[34] = 'PO-NEW-72';
  const mapped72 = mapParsedRowsToPoReport([po72], 1, false);
  assert.equal(mapped72[0].brand, 'FITFLOP');
  assert.equal(mapped72[0].soYuna, 'SO-YUNA-72');
  assert.equal(mapped72[0].departureTime, '09:00');
  assert.equal(mapped72[0].driver, 'Pak Joko');
  assert.equal(mapped72[0].storeCode, 'FFLDSSEI');
  assert.equal(mapped72[0].poGps, 'PO-NEW-72');
});

test('parseDelimitedText + mapParsedRowsToITRReport handles 31,500 SAP rows with quotes in under 1.5s', () => {
  const rowCount = 31_500;
  const lines: string[] = new Array(rowCount);
  for (let i = 0; i < rowCount; i += 1) {
    // Include quoted SAP remark containing quotes on every 500th row to exercise the quoted parser path
    const remark =
      i % 500 === 0
        ? `"Based On Inventory Transfer Request ${263300000 + i} ""URGENT""."`
        : `Based On Inventory Transfer Request ${263300000 + i}.`;
    lines[i] =
      `HYDRO FLASK\t${263300000 + i}\tClosed\t13.11.26\tYRG10001\tYNSIAREG\tPut Away\t11.00\t${263500000 + i}\t\tN\t13.11.26\t11.00\t\t\t\t\t0.00\tOOS\t${remark}`;
  }
  const tsv = lines.join('\n');

  const t0 = performance.now();
  const parsed = parseDelimitedText(tsv);
  const mapped = mapParsedRowsToITRReport(parsed, 1);
  const elapsed = performance.now() - t0;

  assert.equal(parsed.length, rowCount);
  assert.equal(mapped.length, rowCount);
  assert.equal(mapped[0].brand, 'HYDRO FLASK');
  assert.equal(mapped[0].toRemarks, 'Based On Inventory Transfer Request 263300000 "URGENT".');
  assert.equal(mapped[rowCount - 1].itrNumber, String(263300000 + rowCount - 1));
  assert.ok(elapsed < 1500, `Expected 31.5k-row quoted parse+map < 1500ms, got ${elapsed.toFixed(1)}ms`);
});

test('Template ITR and Template SO auto-fill BRAND (deliveryBrand) whenever Brand is filled and keep it synced on edit/import', () => {
  // 1. applyDeliveryBrandRule fills empty deliveryBrand from brand (copy-on-write when already filled)
  const itrRows: ITRRecord[] = [
    { ...SEED_ITR_RECORDS[0], brand: 'TIMBUK2', deliveryBrand: '' },
    { ...SEED_ITR_RECORDS[1], brand: 'HERSCHEL', deliveryBrand: 'HERSCHEL-CUSTOM' },
    { ...SEED_ITR_RECORDS[2], brand: '', deliveryBrand: '' },
  ];
  const filledItr = applyDeliveryBrandRule(itrRows);
  assert.equal(filledItr[0].deliveryBrand, 'TIMBUK2');
  assert.equal(filledItr[1].deliveryBrand, 'HERSCHEL-CUSTOM');
  assert.equal(filledItr[2].deliveryBrand, '');
  // Second pass is a no-op (exact same reference)
  assert.equal(applyDeliveryBrandRule(filledItr), filledItr);

  const soRows = [
    { ...SEED_SO_REPORT_RECORDS[0], brand: 'FITFLOP', deliveryBrand: '' },
    { ...SEED_SO_REPORT_RECORDS[1], brand: '', deliveryBrand: '' },
  ];
  const filledSo = applyDeliveryBrandRule(soRows);
  assert.equal(filledSo[0].deliveryBrand, 'FITFLOP');
  assert.equal(filledSo[1].deliveryBrand, '');

  // 2. syncDeliveryBrandAfterBrandEdit mirrors edits/clears on Brand and preserves manual BRAND overrides
  const prevRow = { ...SEED_ITR_RECORDS[0], brand: 'TIMBUK2', deliveryBrand: 'TIMBUK2' };
  const brandChanged = syncDeliveryBrandAfterBrandEdit(
    prevRow,
    { ...prevRow, brand: 'SALOMON' },
    true,
    false
  );
  assert.equal(brandChanged.deliveryBrand, 'SALOMON');

  const brandCleared = syncDeliveryBrandAfterBrandEdit(
    prevRow,
    { ...prevRow, brand: '' },
    true,
    false
  );
  assert.equal(brandCleared.deliveryBrand, '');

  const manualDeliveryOverride = syncDeliveryBrandAfterBrandEdit(
    prevRow,
    { ...prevRow, deliveryBrand: 'TIMBUK2-CUSTOM' },
    false,
    true
  );
  assert.equal(manualDeliveryOverride.deliveryBrand, 'TIMBUK2-CUSTOM');

  const pasteRowWithBlankDeliveryBrand = syncDeliveryBrandAfterBrandEdit(
    { ...prevRow, brand: '', deliveryBrand: '' },
    { ...prevRow, brand: 'COLUMBIA', deliveryBrand: '' },
    true,
    true
  );
  assert.equal(pasteRowWithBlankDeliveryBrand.deliveryBrand, 'COLUMBIA');

  // 3. Import parsers auto-fill deliveryBrand on ITR and SO (but not Intercompany prefer41Cols)
  const parsedItr = mapParsedRowsToITR(
    parseDelimitedText('Brand\tITR Number\nHYDRO FLASK\t193390001\n\t193390002'),
    1
  );
  assert.equal(parsedItr[0].deliveryBrand, 'HYDRO FLASK');
  assert.equal(parsedItr[1].deliveryBrand, '');

  const parsedSo = mapParsedRowsToPoReport(
    parseDelimitedText('Brand\tSO YUNA\nCOLUMBIA\t202190001\n\t202190002'),
    1,
    false
  );
  assert.equal(parsedSo[0].deliveryBrand, 'COLUMBIA');
  assert.equal(parsedSo[1].deliveryBrand, '');

  // Seed data already has deliveryBrand populated matching brand
  assert.equal(SEED_ITR_RECORDS[0].deliveryBrand, SEED_ITR_RECORDS[0].brand);
  assert.equal(SEED_SO_REPORT_RECORDS[0].deliveryBrand, SEED_SO_REPORT_RECORDS[0].brand);
});

test('Column filter search index, live searchQuery, multi-term paste, and O(1) excluded mode run at maximum speed on 77,110 rows', () => {
  const TOTAL = 77_110;
  const rows: Array<Record<string, unknown>> = new Array(TOTAL);
  for (let i = 0; i < TOTAL; i += 1) {
    // 50,000+ unique document numbers + intentional duplicates for 263305044 (2 rows)
    const docNum =
      i === 100 || i === 55_000
        ? '263305044'
        : i === 200
          ? '2633050449'
          : i === 300
            ? '99263305044'
            : String(260000000 + (i % 52_000));
    rows[i] = {
      id: `r-${i}`,
      docNumber: docNum,
      storeName: i % 2 === 0 ? 'FSS PONDOK INDAH MALL' : 'FSS GRAND INDONESIA',
    };
  }

  // 1. First index build over 77,110 rows with 52k unique values must be fast; second call is 0ms WeakMap cache hit
  const tBuild0 = performance.now();
  const idx = getColumnBucketIndex(rows, 'docNumber', 'date');
  const buildMs = performance.now() - tBuild0;
  assert.ok(idx.buckets.length > 50_000);
  assert.ok(buildMs < 500, `Expected 77k bucket index build < 500ms, got ${buildMs.toFixed(1)}ms`);

  const tCache0 = performance.now();
  const idxCached = getColumnBucketIndex(rows, 'docNumber', 'date');
  const cacheMs = performance.now() - tCache0;
  assert.equal(idxCached, idx);
  assert.ok(cacheMs < 5, `Expected cached index hit < 5ms, got ${cacheMs.toFixed(2)}ms`);

  // 2. Ranked search puts exact match (263305044, count 2) #1, prefix (2633050449) #2, substring (99263305044) #3
  const tSearch0 = performance.now();
  const res = searchColumnBuckets(idx, '263305044');
  const searchMs = performance.now() - tSearch0;
  assert.equal(res.exactMatch?.key, '263305044');
  assert.equal(res.exactMatch?.count, 2);
  assert.equal(res.matches[0].key, '263305044');
  assert.equal(res.matches[1].key, '2633050449');
  assert.equal(res.matches[2].key, '99263305044');
  assert.ok(searchMs < 80, `Expected 52k bucket search < 80ms, got ${searchMs.toFixed(1)}ms`);

  // 3. Multi-term paste (newline / comma separated) resolves multiple exact codes in O(1)
  const multiRes = searchColumnBuckets(idx, '263305044\n260000001, 260000002');
  assert.equal(multiRes.matches.length, 3);
  assert.equal(multiRes.matches[0].key, '263305044');

  // 4. Live searchQuery on filterAndSortGeneric across 77,110 rows uses numeric fast-path
  const tLive0 = performance.now();
  const liveFiltered = filterAndSortGeneric(rows, {
    columnFilters: {
      docNumber: { mode: 'date', selected: [], searchQuery: '263305044' },
    },
  });
  const liveMs = performance.now() - tLive0;
  assert.equal(liveFiltered.length, 4); // 2x 263305044 + 1x 2633050449 + 1x 99263305044
  assert.ok(liveMs < 120, `Expected 77k live searchQuery filter < 120ms, got ${liveMs.toFixed(1)}ms`);

  // 5. O(1) excluded mode unchecks 1 item out of 77,110 without serializing 52k keys
  const tExcl0 = performance.now();
  const excludedFiltered = filterAndSortGeneric(rows, {
    columnFilters: {
      docNumber: { mode: 'date', selected: [], excluded: ['263305044'] },
    },
  });
  const exclMs = performance.now() - tExcl0;
  assert.equal(excludedFiltered.length, TOTAL - 2);
  assert.ok(exclMs < 120, `Expected 77k excluded filter < 120ms, got ${exclMs.toFixed(1)}ms`);

  // 6. Multi-word store search preserves internal spaces
  const storeFiltered = filterAndSortGeneric(rows, {
    columnFilters: {
      storeName: { mode: 'date', selected: [], searchQuery: 'pondok indah' },
    },
  });
  assert.equal(storeFiltered.length, TOTAL / 2);
});

test('filterAndSortGeneric cached search stays exact across repeated queries and neighboring columns', () => {
  const rows: Array<Record<string, unknown>> = [
    { id: '1', brand: 'YUNA', soNumber: 'ABC', remarksSo: '100' },
    { id: '2', brand: 'GPS', soNumber: 'YUNA-22', remarksSo: 'ok' },
    { id: '3', brand: 'ABC', soNumber: '100', remarksSo: 'YUNA' },
    { id: '4', brand: 'OTHER', soNumber: 'ZZ', remarksSo: '' },
  ];
  const keys = ['brand', 'soNumber', 'remarksSo'];
  const first = filterAndSortGeneric(rows, { search: 'yuna', searchKeys: keys });
  const second = filterAndSortGeneric(rows, { search: 'yuna', searchKeys: keys });
  assert.deepEqual(
    first.map((r) => r.id),
    ['1', '2', '3']
  );
  assert.deepEqual(
    second.map((r) => r.id),
    ['1', '2', '3']
  );
  const cross = filterAndSortGeneric(rows, { search: 'abc100', searchKeys: keys });
  assert.equal(cross.length, 0);
});
