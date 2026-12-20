import assert from 'node:assert/strict';
import test from 'node:test';
import { AppStatePayload, PoReportRecord, SoWholesaleRecord } from '../types/transfer';
import {
  buildReportAllRows,
  countReportAllOpenRows,
  countReportAllRows,
  filterReportAllOpenRows,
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
    ['263300101', '263300103']
  );
  assert.equal(countReportAllRows(state), 3);
  assert.equal(countReportAllOpenRows(state), 2);
});
