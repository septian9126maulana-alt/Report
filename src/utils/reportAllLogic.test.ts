import assert from 'node:assert/strict';
import test from 'node:test';
import { AppStatePayload, PoReportRecord, SoWholesaleRecord } from '../types/transfer';
import {
  applyManualSummaryDocResolution,
  buildReportAllRows,
  countDisplayedReportAllOpenRows,
  countDisplayedReportAllRows,
  countReportAllOpenRows,
  countReportAllRows,
  filterReportAllOpenRows,
  buildManualLookupReportAllRows,
  getDisplayedReportAllRows,
} from './reportAllLogic';
import { createEmptyPoReportDefaults, createEmptySoWholesaleDefaults } from './transferLogic';

function makeBaseState(overrides: Partial<AppStatePayload> = {}): AppStatePayload {
  return {
    stores: [],
    itrRecords: [],
    itrGpsRecords: [],
    itrReportRecords: [],
    itrReportGpsRecords: [],
    intercompanyReportRecords: [],
    soReportRecords: [],
    soGpsReportRecords: [],
    soWholesaleYunaRecords: [],
    soWholesaleGpsRecords: [],
    itrListRecords: [],
    ...overrides,
  };
}

function makePoRecord(overrides: Partial<PoReportRecord>): PoReportRecord {
  return {
    id: overrides.id ?? 'po-1',
    ...createEmptyPoReportDefaults(overrides.rowNo ?? 1, '2026-12-15T00:00:00Z'),
    brand: 'HYD',
    storeCode: 'ST01',
    ...overrides,
  };
}

function makeWholesaleRecord(overrides: Partial<SoWholesaleRecord>): SoWholesaleRecord {
  return {
    id: overrides.id ?? 'ws-1',
    ...createEmptySoWholesaleDefaults(overrides.rowNo ?? 1, '2026-12-15T00:00:00Z'),
    brand: 'HYD',
    customerCode: 'C01',
    customerName: 'PT TEST',
    ...overrides,
  };
}

test('Report All From WH sets YUNA SIA REGULLAR for standalone SO rows with ONL in Remarks', () => {
  const state = makeBaseState({
    soReportRecords: [
      makePoRecord({
        id: 'so-onl',
        soYuna: '263300001',
        soQty: 10,
        soRemarks: 'ONL-Please process delivery on max 2 days...',
      }),
      makePoRecord({
        id: 'so-lower',
        soYuna: '263300002',
        soQty: 5,
        soRemarks: 'order onl marketplace',
      }),
      makePoRecord({
        id: 'so-regular',
        soYuna: '263300003',
        soQty: 8,
        soRemarks: 'IT HYD 1 PCS TO PT WIDJAJA ANEKA CENTER',
      }),
    ],
  });

  const rows = buildReportAllRows(state);
  assert.equal(rows.length, 3);
  assert.equal(rows[0].fromWh, 'YUNA SIA REGULLAR');
  assert.equal(rows[1].fromWh, 'YUNA SIA REGULLAR');
  assert.equal(rows[2].fromWh, '');
});

test('Report All From WH sets YUNA SIA REGULLAR when Intercompany Report is linked with SO having ONL in Remarks', () => {
  const state = makeBaseState({
    intercompanyReportRecords: [
      makePoRecord({
        id: 'ic-1',
        soYuna: '191000001',
        soQty: 12,
      }),
      makePoRecord({
        id: 'ic-2',
        soYuna: '191000002',
        soQty: 6,
      }),
    ],
    soReportRecords: [
      makePoRecord({
        id: 'so-1',
        soYuna: '191000001',
        soQty: 12,
        soRemarks: 'ONL-Please process delivery on max 2 days...',
      }),
      makePoRecord({
        id: 'so-2',
        soYuna: '191000002',
        soQty: 6,
        soRemarks: 'LIL - HSC TO BRANDED SALES - 75',
      }),
    ],
  });

  const rows = buildReportAllRows(state);
  assert.equal(rows.length, 2);
  assert.equal(rows[0].sourceTemplate, 'Intercompany Report + SO YUNA');
  assert.equal(rows[0].fromWh, 'YUNA SIA REGULLAR');
  assert.equal(rows[1].sourceTemplate, 'Intercompany Report + SO YUNA');
  assert.equal(rows[1].fromWh, 'YUNA REGULAR');
});

test('Report All From WH sets YUNA SIA REGULLAR when SO WHOLESALE YUNA is linked with SO having ONL in Remarks', () => {
  const state = makeBaseState({
    soWholesaleYunaRecords: [
      makeWholesaleRecord({
        id: 'ws-1',
        soNumber: '191000010',
        soQty: 20,
      }),
      makeWholesaleRecord({
        id: 'ws-2',
        soNumber: '191000011',
        soQty: 15,
      }),
    ],
    soReportRecords: [
      makePoRecord({
        id: 'so-ws-1',
        soYuna: '191000010',
        soQty: 20,
        soRemarks: 'ONL-Please process delivery on max 2 days...',
      }),
      makePoRecord({
        id: 'so-ws-2',
        soYuna: '191000011',
        soQty: 15,
        soRemarks: 'EP-HED REPLANISH WK3 DEC-KGM',
      }),
    ],
  });

  const rows = buildReportAllRows(state);
  assert.equal(rows.length, 2);
  assert.equal(rows[0].sourceTemplate, 'SO WHOLESALE YUNA + SO YUNA');
  assert.equal(rows[0].fromWh, 'YUNA SIA REGULLAR');
  assert.equal(rows[1].sourceTemplate, 'SO WHOLESALE YUNA + SO YUNA');
  assert.equal(rows[1].fromWh, 'YUNA WHOLESALE');
});

test('Report All From WH does not apply SO YUNA ONL rule to SO GPS rows', () => {
  const state = makeBaseState({
    soGpsReportRecords: [
      makePoRecord({
        id: 'so-gps-1',
        soYuna: '263300099',
        soQty: 4,
        soRemarks: 'ONL-Please process delivery on max 2 days...',
      }),
    ],
    soWholesaleGpsRecords: [
      makeWholesaleRecord({
        id: 'ws-gps-1',
        soNumber: '191000099',
        soQty: 4,
      }),
    ],
  });

  const rows = buildReportAllRows(state);
  assert.equal(rows.length, 2);
  const wsGpsRow = rows.find((r) => r.sourceKey === 'so-wholesale-gps');
  const soGpsRow = rows.find((r) => r.sourceKey === 'so-gps');
  assert.equal(wsGpsRow?.fromWh, 'GPS WHOLESALE');
  assert.equal(soGpsRow?.fromWh, '');
});

test('buildReportAllRows returns the same cached rows until a source table changes', () => {
  const state = makeBaseState({
    soWholesaleYunaRecords: [
      makeWholesaleRecord({
        id: 'ws-cache-1',
        soNumber: '191000201',
        soQty: 3,
      }),
    ],
  });
  const first = buildReportAllRows(state);
  const second = buildReportAllRows(state);
  assert.equal(second, first);
  const changed = buildReportAllRows({
    ...state,
    soWholesaleYunaRecords: [
      ...state.soWholesaleYunaRecords,
      makeWholesaleRecord({
        id: 'ws-cache-2',
        soNumber: '191000202',
        soQty: 1,
      }),
    ],
  });
  assert.notEqual(changed, first);
  assert.equal(changed.length, first.length + 1);
});

test('Report All Open keeps only rows whose SO Status / ITR Status is Open', () => {
  const state = makeBaseState({
    soReportRecords: [
      makePoRecord({
        id: 'so-open',
        soYuna: '263300101',
        soQty: 4,
        soStatus: 'Open',
      }),
      makePoRecord({
        id: 'so-closed',
        soYuna: '263300102',
        soQty: 2,
        soStatus: 'Closed',
      }),
      makePoRecord({
        id: 'so-open-lower',
        soYuna: '263300103',
        soQty: 1,
        soStatus: 'open',
      }),
    ],
  });

  const allRows = buildReportAllRows(state);
  const openRows = filterReportAllOpenRows(allRows);
  assert.equal(allRows.length, 3);
  assert.equal(openRows.length, 2);
  assert.deepEqual(
    openRows.map((row) => row.docNumber).sort(),
    ['SO-263300101-Y', 'SO-263300103-Y']
  );
  assert.equal(countReportAllRows(state), 3);
  assert.equal(countReportAllOpenRows(state), 2);
  assert.equal(getDisplayedReportAllRows(state).length, 0);
  assert.equal(countDisplayedReportAllRows(state), 0);
  assert.equal(countDisplayedReportAllOpenRows(state), 0);
});

test('Report All keeps summary SO/ITR number manual and shows linked template columns only after it is filled', () => {
  const state = makeBaseState({
    itrRecords: [
      {
        id: 'itr-linked',
        rowNo: 1,
        itrNumber: '263305113',
        postingDate: '14.12.26',
        dateOfUpdate: '14.12.26',
        dueDate: '14.01.27',
        generationTime: '17:44',
        filter: '',
        fromWarehouse: 'YRG10001',
        toWarehouse: 'YNSIAREG',
        storeName: '',
        customerVendorCode: '',
        itrQty: 106,
        remarks: '',
        status: 'Open',
        brand: 'COLUMBIA SPORTSWEAR',
        reason: 'New Allocation',
        prepare: 'Siap',
        dateCopy: '20.12.26',
        datePicking: '20.12.26',
        toNumber: '',
        tOutQty: 0,
        updatedAt: '2026-12-20T00:00:00Z',
      } as never,
    ],
    itrReportRecords: [
      {
        id: 'rep-linked',
        rowNo: 1,
        brand: 'COLUMBIA SPORTSWEAR',
        itrNumber: '263305113',
        itrStatus: 'Open',
        itrDate: '14.12.26',
        fromWh: 'YRG10001',
        toWh: 'YNSIAREG',
        reason: 'New Allocation',
        itrQty: 106,
        toNumber: '',
        iReapToDocNumber: '',
        toStatusCancel: '',
        toDate: '',
        toQty: 0,
        tInNumber: '',
        iReapTInDocNumber: '',
        tInStatusCancel: '',
        tInDate: '',
        tInQty: 0,
        itrRemarks: '',
        toRemarks: '',
        updatedAt: '2026-12-20T00:00:00Z',
      },
    ],
  });

  const baseRows = buildReportAllRows(state);
  const reportRow = baseRows.find((row) => row.sourceKey === 'report');
  assert.ok(reportRow);
  assert.equal(reportRow.summaryDocNumber, 'ITR-263305113-Y');
  assert.equal(reportRow.postingDate, '14.12.26');
  assert.equal(reportRow.prepare, 'Siap');

  const hiddenRows = applyManualSummaryDocResolution(baseRows, {});
  const hidden = hiddenRows.find((row) => row.id === reportRow.id);
  assert.ok(hidden);
  assert.equal(hidden.summaryDocNumber, 'ITR-263305113-Y');
  assert.equal(hidden.postingDate, '');
  assert.equal(hidden.prepare, '');
  assert.equal(hidden.brand, '');
  assert.equal(hidden.docNumber, 'ITR-263305113-Y');
  assert.equal(hidden.fromWh, '');
  assert.equal(hidden.sourceTemplate, '');
  assert.equal(hidden.summaryDocQty, 0);
  assert.equal(hidden.docStatus, '');

  const filledRows = applyManualSummaryDocResolution(baseRows, {
    [reportRow.id]: '263305113',
  });
  const filled = filledRows.find((row) => row.id === reportRow.id);
  assert.ok(filled);
  assert.equal(filled.summaryDocNumber, 'ITR-263305113-Y');
  assert.equal(filled.postingDate, '14.12.26');
  assert.equal(filled.prepare, 'Siap');
  assert.equal(filled.dateCopy, '20.12.26');
  assert.equal(filled.brand, 'COLUMBIA SPORTSWEAR');
  assert.equal(filled.docNumber, 'ITR-263305113-Y');
  assert.equal(filled.fromWh, 'YRG10001');
});

test('Report All reveals matching rows and linked columns only after the summary number is filled manually', () => {
  const state = makeBaseState({
    itrRecords: [
      {
        id: 'itr-linked',
        rowNo: 1,
        itrNumber: '263305113',
        postingDate: '14.12.26',
        dateOfUpdate: '14.12.26',
        dueDate: '14.01.27',
        generationTime: '17:44',
        filter: '',
        fromWarehouse: 'YRG10001',
        toWarehouse: 'YNSIAREG',
        storeName: '',
        customerVendorCode: '',
        itrQty: 106,
        remarks: '',
        status: 'Open',
        brand: 'COLUMBIA SPORTSWEAR',
        reason: 'New Allocation',
        prepare: 'Siap',
        dateCopy: '20.12.26',
        datePicking: '20.12.26',
        toNumber: '',
        tOutQty: 0,
        updatedAt: '2026-12-20T00:00:00Z',
      } as never,
    ],
    itrReportRecords: [
      {
        id: 'rep-linked',
        rowNo: 1,
        brand: 'COLUMBIA SPORTSWEAR',
        itrNumber: '263305113',
        itrStatus: 'Open',
        itrDate: '14.12.26',
        fromWh: 'YRG10001',
        toWh: 'YNSIAREG',
        reason: 'New Allocation',
        itrQty: 106,
        toNumber: '263509999',
        iReapToDocNumber: '',
        toStatusCancel: '',
        toDate: '',
        toQty: 0,
        tInNumber: '',
        iReapTInDocNumber: '',
        tInStatusCancel: '',
        tInDate: '',
        tInQty: 0,
        itrRemarks: '',
        toRemarks: '',
        updatedAt: '2026-12-20T00:00:00Z',
      },
    ],
  });

  const blankRows = buildManualLookupReportAllRows(state, [{ id: 'manual::1', number: '' }]);
  assert.equal(blankRows.length, 1);
  assert.equal(blankRows[0].summaryDocNumber, '');
  assert.equal(blankRows[0].brand, '');
  assert.equal(blankRows[0].fromWh, '');

  const filledRows = buildManualLookupReportAllRows(state, [
    { id: 'manual::1', number: 'ITR-263305113-Y' },
  ]);
  const matched = filledRows.filter((row) => !row.id.startsWith('manual::'));
  assert.ok(matched.length >= 1);
  assert.ok(matched.some((row) => row.brand === 'COLUMBIA SPORTSWEAR'));
  assert.ok(matched.some((row) => row.fromWh === 'YRG10001' || row.prepare === 'Siap'));
  assert.ok(matched.some((row) => row.toNumber === 'TO-263509999-Y' || row.toOrDoNumber === 'TO-263509999-Y'));
  assert.equal(filledRows[filledRows.length - 1].id.startsWith('manual::'), true);
  assert.equal(filledRows[filledRows.length - 1].summaryDocNumber, '');

  const openRows = buildManualLookupReportAllRows(
    state,
    [{ id: 'manual::1', number: '263305113' }],
    { openOnly: true }
  );
  const openMatched = openRows.filter((row) => !row.id.startsWith('manual::'));
  assert.ok(openMatched.length >= 1);
  assert.ok(openMatched.every((row) => String(row.docStatus).trim().toLowerCase() === 'open'));
  assert.equal(openRows[openRows.length - 1].id.startsWith('manual::'), true);
  assert.equal(openRows[openRows.length - 1].summaryDocNumber, '');
});
