import test from 'node:test';
import assert from 'node:assert/strict';
import zlib from 'node:zlib';
import {
  chunkDocId,
  decodeTableChunk,
  encodeTableRowsCompactPayload,
  encodeTableToChunks,
  encodeTableToChunksFromIndex,
  MAX_CHUNK_UTF8_BYTES,
  MAX_ROWS_PER_CHUNK,
  utf8ByteLength,
} from './tableChunkCodec';
import {
  SEED_INTERCOMPANY_REPORT_RECORDS,
  SEED_ITR_GPS_RECORDS,
  SEED_ITR_LIST_RECORDS,
  SEED_ITR_RECORDS,
  SEED_ITR_REPORT_GPS_RECORDS,
  SEED_ITR_REPORT_RECORDS,
  SEED_SO_GPS_REPORT_RECORDS,
  SEED_SO_REPORT_RECORDS,
  SEED_SO_WHOLESALE_GPS_RECORDS,
  SEED_SO_WHOLESALE_YUNA_RECORDS,
  SEED_STORES,
} from '../data/seedData';
import type { ITRReportRecord } from '../types/transfer';

test('tableChunkCodec round-trips all 11 tables accurately including 22 delivery fields and empty tables', () => {
  const itrSample = [
    {
      ...SEED_ITR_RECORDS[0],
      departureTime: '08:15',
      kmReadingDeparture: '12345',
      placeOfDeparture: 'Warehouse Cikarang',
      arivelTime: '11:45',
      kmReadingArrival: '12399',
      placeOfArrival: 'Grand Indonesia',
      storeEmpOrPax: 'Budi Santoso',
      signature: 'Signed',
      drDate: '26.11.26',
      dnNumber: 'DN-8899',
      deliveryBrand: 'TIMBUK2',
      hsf: 'HSF-1',
      numOfItems: '12',
      numOfPcs: '50',
      amount: '15000000',
      deliverySpacer: 'SP',
      awb: 'AWB-99001',
      dateDelivery: '26.11.26',
      driver: 'Pak Joko',
      policeNum: 'B 1234 ABC',
      dateReceived: '26.11.26',
      received: 'Siti',
    },
  ];
  const itrChunks = encodeTableToChunks('itrRecords', itrSample);
  assert.equal(itrChunks.length, 1);
  assert.equal(itrChunks[0].docId, 'itrRecords__c0000');
  const decodedItr = decodeTableChunk('itrRecords', itrChunks[0].payload);
  assert.deepEqual(decodedItr, itrSample);

  const itrGpsChunks = encodeTableToChunks('itrGpsRecords', SEED_ITR_GPS_RECORDS);
  assert.equal(itrGpsChunks.length, 1);
  assert.equal(itrGpsChunks[0].docId, 'itrGpsRecords__c0000');
  assert.deepEqual(decodeTableChunk('itrGpsRecords', itrGpsChunks[0].payload), SEED_ITR_GPS_RECORDS);

  const repChunks = encodeTableToChunks('itrReportRecords', SEED_ITR_REPORT_RECORDS);
  assert.deepEqual(decodeTableChunk('itrReportRecords', repChunks[0].payload), SEED_ITR_REPORT_RECORDS);

  const repGpsChunks = encodeTableToChunks('itrReportGpsRecords', SEED_ITR_REPORT_GPS_RECORDS);
  assert.equal(repGpsChunks[0].docId, 'itrReportGpsRecords__c0000');
  assert.deepEqual(
    decodeTableChunk('itrReportGpsRecords', repGpsChunks[0].payload),
    SEED_ITR_REPORT_GPS_RECORDS
  );

  const soSample = [{ ...SEED_SO_REPORT_RECORDS[0], awb: 'AWB-SO-77', driver: 'Andi', received: 'OK' }];
  const soChunks = encodeTableToChunks('soReportRecords', soSample);
  assert.deepEqual(decodeTableChunk('soReportRecords', soChunks[0].payload), soSample);

  const soGpsSample = [
    { ...SEED_SO_GPS_REPORT_RECORDS[0], awb: 'AWB-SOGPS-88', driver: 'Rudi', received: 'OK' },
  ];
  const soGpsChunks = encodeTableToChunks('soGpsReportRecords', soGpsSample);
  assert.equal(soGpsChunks[0].docId, 'soGpsReportRecords__c0000');
  assert.deepEqual(decodeTableChunk('soGpsReportRecords', soGpsChunks[0].payload), soGpsSample);

  const soWsYunaChunks = encodeTableToChunks('soWholesaleYunaRecords', SEED_SO_WHOLESALE_YUNA_RECORDS);
  assert.equal(soWsYunaChunks[0].docId, 'soWholesaleYunaRecords__c0000');
  assert.deepEqual(
    decodeTableChunk('soWholesaleYunaRecords', soWsYunaChunks[0].payload),
    SEED_SO_WHOLESALE_YUNA_RECORDS
  );

  const soWsGpsChunks = encodeTableToChunks('soWholesaleGpsRecords', SEED_SO_WHOLESALE_GPS_RECORDS);
  assert.equal(soWsGpsChunks[0].docId, 'soWholesaleGpsRecords__c0000');
  assert.deepEqual(
    decodeTableChunk('soWholesaleGpsRecords', soWsGpsChunks[0].payload),
    SEED_SO_WHOLESALE_GPS_RECORDS
  );

  const icChunks = encodeTableToChunks('intercompanyReportRecords', SEED_INTERCOMPANY_REPORT_RECORDS);
  assert.deepEqual(
    decodeTableChunk('intercompanyReportRecords', icChunks[0].payload),
    SEED_INTERCOMPANY_REPORT_RECORDS
  );

  const listChunks = encodeTableToChunks('itrListRecords', SEED_ITR_LIST_RECORDS);
  assert.deepEqual(decodeTableChunk('itrListRecords', listChunks[0].payload), SEED_ITR_LIST_RECORDS);

  const storeChunks = encodeTableToChunks('stores', SEED_STORES);
  assert.deepEqual(decodeTableChunk('stores', storeChunks[0].payload), SEED_STORES);

  // Empty table emits 1 explicit empty chunk doc so it supersedes legacy collections cleanly
  const emptyChunks = encodeTableToChunks('itrReportRecords', []);
  assert.equal(emptyChunks.length, 1);
  assert.equal(emptyChunks[0].rowCount, 0);
  assert.equal(emptyChunks[0].payload, '[]');
  assert.deepEqual(decodeTableChunk('itrReportRecords', emptyChunks[0].payload), []);

  // Backwards-compatible decoding of legacy shorter tuple-v1 payloads (pre-expansion)
  const legacyItrTuple = JSON.stringify([
    JSON.parse(itrChunks[0].payload)[0].slice(0, 54),
  ]);
  const decodedLegacyItr = decodeTableChunk('itrRecords', legacyItrTuple);
  assert.equal(decodedLegacyItr[0].itrNumber, itrSample[0].itrNumber);
  assert.equal(decodedLegacyItr[0].customerVendorCode, '');
  assert.equal(decodedLegacyItr[0].totalQty, 0);
  assert.equal(decodedLegacyItr[0].creationTimeInclSecs, '');

  const legacyStoreTuple = JSON.stringify([
    JSON.parse(storeChunks[0].payload)[0].slice(0, 17),
  ]);
  const decodedLegacyStore = decodeTableChunk('stores', legacyStoreTuple);
  assert.equal(decodedLegacyStore[0].warehouseCode, SEED_STORES[0].warehouseCode);
  assert.equal(decodedLegacyStore[0].block, '');
  assert.equal(decodedLegacyStore[0].creationDateHistory, '');
});

test('tableChunkCodec encodes and decodes 31,500 ITR Report rows swiftly into <= 25 safe-sized chunks', () => {
  const bigRows: ITRReportRecord[] = new Array(31500);
  const nowIso = '2026-11-26T10:00:00.000Z';
  for (let i = 0; i < 31500; i += 1) {
    bigRows[i] = {
      id: `rep_${i}`,
      rowNo: i + 1,
      brand: i % 2 === 0 ? 'HERSCHEL' : 'HYDRO FLASK',
      itrNumber: `2633${String(i).padStart(5, '0')}`,
      itrStatus: i % 5 === 0 ? 'Open' : 'Closed',
      itrDate: '13.11.26',
      fromWh: 'YRG10001',
      toWh: 'BPKDSSPI',
      reason: 'Put Away',
      itrQty: 11,
      toNumber: `2635${String(i).padStart(5, '0')}`,
      iReapToDocNumber: '',
      toStatusCancel: 'N',
      toDate: '13.11.26',
      toQty: 11,
      tInNumber: '',
      iReapTInDocNumber: '',
      tInStatusCancel: '',
      tInDate: '',
      tInQty: 0,
      itrRemarks: 'Based On Inventory Transfer Request 263304566.',
      toRemarks: '',
      updatedAt: nowIso,
    };
  }

  const t0 = performance.now();
  const chunks = encodeTableToChunks('itrReportRecords', bigRows);
  const encodeMs = performance.now() - t0;

  assert.ok(chunks.length <= 25, `Expected <= 25 chunks for 31.5k rows, got ${chunks.length}`);
  assert.ok(encodeMs < 2000, `Expected encode < 2000ms, got ${encodeMs.toFixed(1)}ms`);

  let totalDecoded = 0;
  const t1 = performance.now();
  for (let c = 0; c < chunks.length; c += 1) {
    const ch = chunks[c];
    assert.equal(ch.docId, chunkDocId('itrReportRecords', c));
    assert.ok(
      utf8ByteLength(ch.payload) <= MAX_CHUNK_UTF8_BYTES,
      `Chunk ${c} exceeded ${MAX_CHUNK_UTF8_BYTES} bytes`
    );
    assert.ok(ch.rowCount <= MAX_ROWS_PER_CHUNK, `Chunk ${c} exceeded ${MAX_ROWS_PER_CHUNK} rows`);
    const rows = decodeTableChunk('itrReportRecords', ch.payload);
    assert.equal(rows.length, ch.rowCount);
    totalDecoded += rows.length;
  }
  const decodeMs = performance.now() - t1;
  assert.equal(totalDecoded, 31500);
  assert.ok(decodeMs < 2000, `Expected decode < 2000ms, got ${decodeMs.toFixed(1)}ms`);
});

test('compact wire payload + gzip shrinks 31,820-row upload >15x and offset chunking appends cleanly', () => {
  const count = 31820;
  const rows: ITRReportRecord[] = new Array(count);
  const nowIso = '2026-12-14T00:00:00.000Z';
  for (let i = 0; i < count; i += 1) {
    rows[i] = {
      id: `rep-b-${i.toString(36)}`,
      rowNo: i + 1,
      brand: i % 3 === 0 ? 'COLUMBIA SPORTSWEAR' : i % 3 === 1 ? 'HERSCHEL' : 'TIMBUK2',
      itrNumber: `1933${String(i).padStart(5, '0')}`,
      itrStatus: i % 10 === 0 ? 'Open' : 'Closed',
      itrDate: '12.04.19',
      fromWh: 'YRG10001',
      toWh: 'CSWDSSPS',
      reason: 'Stock Consolidation',
      itrQty: 13,
      toNumber: `1935${String(i).padStart(5, '0')}`,
      iReapToDocNumber: `OROXDSSEI1904${String(i).padStart(5, '0')}`,
      toStatusCancel: 'N',
      toDate: '12.04.19',
      toQty: 13,
      tInNumber: `1938${String(i).padStart(5, '0')}`,
      iReapTInDocNumber: '',
      tInStatusCancel: 'N',
      tInDate: '12.04.19',
      tInQty: 13,
      itrRemarks: 'Based On Inventory Transfer Request 193300007.',
      toRemarks: 'LITA-ROXDSSEI TO YRG10001',
      updatedAt: nowIso,
    };
  }

  const rawObjectJsonLen = JSON.stringify({ rows, mode: 'append' }).length;
  const t0 = performance.now();
  const compactPayload = encodeTableRowsCompactPayload('itrReportRecords', rows);
  const encodeMs = performance.now() - t0;
  const gzipped = zlib.gzipSync(
    JSON.stringify({ encoding: 'tuple-v1', compactPayload, mode: 'append', noEcho: true })
  );

  assert.ok(encodeMs < 1000, `Compact encode took ${encodeMs.toFixed(1)}ms`);
  assert.ok(
    compactPayload.length < rawObjectJsonLen * 0.6,
    `Expected compact payload < 60% of verbose JSON (${compactPayload.length} vs ${rawObjectJsonLen})`
  );
  assert.ok(
    gzipped.byteLength < rawObjectJsonLen / 15,
    `Expected gzipped compact payload >15x smaller (${gzipped.byteLength} vs ${rawObjectJsonLen})`
  );

  const decoded = decodeTableChunk('itrReportRecords', compactPayload);
  assert.equal(decoded.length, count);
  assert.deepEqual(decoded[0], rows[0]);
  assert.deepEqual(decoded[count - 1], rows[count - 1]);

  // Verify delta offset chunking starting from chunkIndex = 12
  const tailChunks = encodeTableToChunksFromIndex('itrReportRecords', rows.slice(0, 3000), 12);
  assert.ok(tailChunks.length >= 2);
  assert.equal(tailChunks[0].chunkIndex, 12);
  assert.equal(tailChunks[0].docId, chunkDocId('itrReportRecords', 12));
  assert.equal(tailChunks[1].chunkIndex, 13);
  assert.equal(tailChunks[1].docId, chunkDocId('itrReportRecords', 13));
});
