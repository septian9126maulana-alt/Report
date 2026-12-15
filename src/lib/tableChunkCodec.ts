import type {
  AppStatePayload,
  ITRRecord,
  ITRReportRecord,
  ItrListRecord,
  PoReportRecord,
  SoWholesaleRecord,
  StoreItem,
} from '../types/transfer';
import { clampStr, safeNum, safeStatus, sanitizeDocId } from './firestoreSanitize';

export type TableKey = keyof AppStatePayload;

export const TABLE_KEYS: readonly TableKey[] = [
  'itrRecords',
  'itrGpsRecords',
  'itrReportRecords',
  'itrReportGpsRecords',
  'soReportRecords',
  'soGpsReportRecords',
  'soWholesaleYunaRecords',
  'soWholesaleGpsRecords',
  'intercompanyReportRecords',
  'itrListRecords',
  'stores',
] as const;

export const TABLE_CHUNK_ENCODING = 'tuple-v1' as const;
// Strictly below firestore.rules 450,000 byte limit & Firestore 1 MiB document ceiling
export const MAX_CHUNK_UTF8_BYTES = 380_000;
export const MAX_ROWS_PER_CHUNK = 2_500;

export interface EncodedTableChunk {
  docId: string;
  tableKey: TableKey;
  chunkIndex: number;
  rowCount: number;
  encoding: typeof TABLE_CHUNK_ENCODING;
  payload: string;
  byteLength: number;
}

export function chunkDocId(tableKey: TableKey, chunkIndex: number): string {
  return `${tableKey}__c${String(chunkIndex).padStart(4, '0')}`;
}

export function utf8ByteLength(str: string): number {
  let bytes = 0;
  for (let i = 0; i < str.length; i += 1) {
    const code = str.charCodeAt(i);
    if (code < 0x80) {
      bytes += 1;
    } else if (code < 0x800) {
      bytes += 2;
    } else if (code >= 0xd800 && code <= 0xdbff) {
      bytes += 4;
      i += 1; // surrogate pair
    } else {
      bytes += 3;
    }
  }
  return bytes;
}

function trimTuple(arr: Array<string | number>): Array<string | number> {
  let end = arr.length;
  while (end > 2) {
    const v = arr[end - 1];
    if (v === '' || v === 0) {
      end -= 1;
    } else {
      break;
    }
  }
  if (end < arr.length) {
    arr.length = end;
  }
  return arr;
}

function s(v: unknown, maxLen: number): string {
  return clampStr(v, maxLen);
}

function n(v: unknown): number {
  return safeNum(v);
}

function encodeItrRow(r: ITRRecord, idx: number): Array<string | number> {
  return trimTuple([
    sanitizeDocId(r.id, `itr${idx}`),
    n(r.rowNo),
    s(r.updatedAt, 40),
    s(r.prepare, 120),
    s(r.filter, 160),
    s(r.storeName, 200),
    s(r.dateCopy, 64),
    s(r.datePicking, 64),
    s(r.postingDate, 64),
    s(r.dateOfUpdate, 64),
    s(r.dueDate, 64),
    s(r.generationTime, 64),
    s(r.brand, 120),
    s(r.departureTime, 64),
    s(r.kmReadingDeparture, 64),
    s(r.placeOfDeparture, 160),
    s(r.arivelTime, 64),
    s(r.kmReadingArrival, 64),
    s(r.placeOfArrival, 160),
    s(r.storeEmpOrPax, 160),
    s(r.signature, 120),
    s(r.drDate, 64),
    s(r.dnNumber, 80),
    s(r.deliveryBrand, 120),
    s(r.hsf, 80),
    s(r.numOfItems, 64),
    s(r.numOfPcs, 64),
    s(r.amount, 80),
    s(r.deliverySpacer, 80),
    s(r.awb, 120),
    s(r.dateDelivery, 64),
    s(r.driver, 120),
    s(r.policeNum, 64),
    s(r.dateReceived, 64),
    s(r.received, 120),
    s(r.itrNumber, 80),
    s(r.itrDate, 64),
    s(r.reason, 160),
    s(r.fromWarehouse, 80),
    s(r.toWarehouse, 80),
    n(r.itrQty),
    s(r.toNumber, 80),
    s(r.iReapToDocNumber, 120),
    s(r.toStatusCancel, 32),
    s(r.tOutDate, 64),
    n(r.tOutQty),
    s(r.tInNumber, 80),
    s(r.iReapTInDocNumber, 120),
    s(r.tInStatusCancel, 32),
    s(r.tInDate, 64),
    n(r.tInQty),
    safeStatus(r.status),
    s(r.remarks, 500),
    s(r.toRemarks, 500),
    s(r.customerVendorCode, 160),
    n(r.totalQty),
    s(r.creationTimeInclSecs, 64),
    s(r.updateFullTime, 64),
    s(r.cancelationDate, 64),
    s(r.creationDate, 64),
    s(r.dateOfReporting, 64),
    s(r.documentDate, 64),
  ]);
}

function decodeItrRow(t: unknown[]): ITRRecord {
  return {
    id: String(t[0] ?? ''),
    rowNo: n(t[1]),
    updatedAt: s(t[2], 40) || new Date(0).toISOString(),
    prepare: s(t[3], 120),
    filter: s(t[4], 160),
    storeName: s(t[5], 200),
    dateCopy: s(t[6], 64),
    datePicking: s(t[7], 64),
    postingDate: s(t[8], 64),
    dateOfUpdate: s(t[9], 64),
    dueDate: s(t[10], 64),
    generationTime: s(t[11], 64),
    brand: s(t[12], 120),
    departureTime: s(t[13], 64),
    kmReadingDeparture: s(t[14], 64),
    placeOfDeparture: s(t[15], 160),
    arivelTime: s(t[16], 64),
    kmReadingArrival: s(t[17], 64),
    placeOfArrival: s(t[18], 160),
    storeEmpOrPax: s(t[19], 160),
    signature: s(t[20], 120),
    drDate: s(t[21], 64),
    dnNumber: s(t[22], 80),
    deliveryBrand: s(t[23], 120),
    hsf: s(t[24], 80),
    numOfItems: s(t[25], 64),
    numOfPcs: s(t[26], 64),
    amount: s(t[27], 80),
    deliverySpacer: s(t[28], 80),
    awb: s(t[29], 120),
    dateDelivery: s(t[30], 64),
    driver: s(t[31], 120),
    policeNum: s(t[32], 64),
    dateReceived: s(t[33], 64),
    received: s(t[34], 120),
    itrNumber: s(t[35], 80),
    itrDate: s(t[36], 64),
    reason: s(t[37], 160),
    fromWarehouse: s(t[38], 80),
    toWarehouse: s(t[39], 80),
    itrQty: n(t[40]),
    toNumber: s(t[41], 80),
    iReapToDocNumber: s(t[42], 120),
    toStatusCancel: s(t[43], 32),
    tOutDate: s(t[44], 64),
    tOutQty: n(t[45]),
    tInNumber: s(t[46], 80),
    iReapTInDocNumber: s(t[47], 120),
    tInStatusCancel: s(t[48], 32),
    tInDate: s(t[49], 64),
    tInQty: n(t[50]),
    status: safeStatus(t[51]),
    remarks: s(t[52], 500),
    toRemarks: s(t[53], 500),
    customerVendorCode: s(t[54], 160),
    totalQty: n(t[55]),
    creationTimeInclSecs: s(t[56], 64),
    updateFullTime: s(t[57], 64),
    cancelationDate: s(t[58], 64),
    creationDate: s(t[59], 64),
    dateOfReporting: s(t[60], 64),
    documentDate: s(t[61], 64),
  };
}

function encodeItrReportRow(r: ITRReportRecord, idx: number): Array<string | number> {
  return trimTuple([
    sanitizeDocId(r.id, `rep${idx}`),
    n(r.rowNo),
    s(r.updatedAt, 40),
    s(r.brand, 120),
    s(r.itrNumber, 80),
    safeStatus(r.itrStatus),
    s(r.itrDate, 64),
    s(r.fromWh, 80),
    s(r.toWh, 80),
    s(r.reason, 160),
    n(r.itrQty),
    s(r.toNumber, 80),
    s(r.iReapToDocNumber, 120),
    s(r.toStatusCancel, 32),
    s(r.toDate, 64),
    n(r.toQty),
    s(r.tInNumber, 80),
    s(r.iReapTInDocNumber, 120),
    s(r.tInStatusCancel, 32),
    s(r.tInDate, 64),
    n(r.tInQty),
    s(r.itrRemarks, 500),
    s(r.toRemarks, 500),
  ]);
}

function decodeItrReportRow(t: unknown[]): ITRReportRecord {
  return {
    id: String(t[0] ?? ''),
    rowNo: n(t[1]),
    updatedAt: s(t[2], 40) || new Date(0).toISOString(),
    brand: s(t[3], 120),
    itrNumber: s(t[4], 80),
    itrStatus: safeStatus(t[5]),
    itrDate: s(t[6], 64),
    fromWh: s(t[7], 80),
    toWh: s(t[8], 80),
    reason: s(t[9], 160),
    itrQty: n(t[10]),
    toNumber: s(t[11], 80),
    iReapToDocNumber: s(t[12], 120),
    toStatusCancel: s(t[13], 32),
    toDate: s(t[14], 64),
    toQty: n(t[15]),
    tInNumber: s(t[16], 80),
    iReapTInDocNumber: s(t[17], 120),
    tInStatusCancel: s(t[18], 32),
    tInDate: s(t[19], 64),
    tInQty: n(t[20]),
    itrRemarks: s(t[21], 500),
    toRemarks: s(t[22], 500),
  };
}

function encodePoReportRow(r: PoReportRecord, idx: number, prefix: string): Array<string | number> {
  return trimTuple([
    sanitizeDocId(r.id, `${prefix}${idx}`),
    n(r.rowNo),
    s(r.updatedAt, 40),
    s(r.prepare, 120),
    s(r.filter, 160),
    s(r.storeName, 200),
    s(r.dateCopy, 64),
    s(r.datePicking, 64),
    s(r.postingDate, 64),
    s(r.dateOfUpdate, 64),
    s(r.dueDate, 64),
    s(r.generationTime, 64),
    s(r.brand, 120),
    s(r.departureTime, 64),
    s(r.kmReadingDeparture, 64),
    s(r.placeOfDeparture, 160),
    s(r.arivelTime, 64),
    s(r.kmReadingArrival, 64),
    s(r.placeOfArrival, 160),
    s(r.storeEmpOrPax, 160),
    s(r.signature, 120),
    s(r.drDate, 64),
    s(r.dnNumber, 80),
    s(r.deliveryBrand, 120),
    s(r.hsf, 80),
    s(r.numOfItems, 64),
    s(r.numOfPcs, 64),
    s(r.amount, 80),
    s(r.deliverySpacer, 80),
    s(r.awb, 120),
    s(r.dateDelivery, 64),
    s(r.driver, 120),
    s(r.policeNum, 64),
    s(r.dateReceived, 64),
    s(r.received, 120),
    s(r.storeCode, 80),
    s(r.poGps, 80),
    s(r.poStatus, 40),
    s(r.poStatusCancel, 32),
    s(r.poDate, 64),
    n(r.poQty),
    s(r.poRemarks, 500),
    s(r.soYuna, 80),
    s(r.soStatus, 40),
    s(r.soStatusCancel, 32),
    s(r.soDate, 64),
    n(r.soQty),
    s(r.soRemarks, 500),
    s(r.doYuna, 80),
    s(r.doStatus, 40),
    s(r.doStatusCancel, 32),
    s(r.doDate, 64),
    n(r.doQty),
    s(r.doRemarks, 500),
    s(r.grpoGps, 80),
    s(r.grpoStatus, 40),
    s(r.grpoStatusCancel, 32),
    s(r.grpoDate, 64),
    n(r.grpoQty),
    s(r.grpoRemarks, 500),
    s(r.toNumber, 80),
    s(r.toDate, 64),
    n(r.toQty),
    s(r.tiNumber, 80),
    s(r.iReapTiDocNumber, 120),
    s(r.tiDate, 64),
    n(r.tiQty),
    s(r.toReturNumber, 80),
    s(r.iReapToReturDocNumber, 120),
    s(r.toReturDate, 64),
    n(r.toReturQty),
    s(r.reason, 160),
    s(r.tiReturNumber, 80),
    s(r.tiReturDate, 64),
    n(r.tiReturQty),
    s(r.customerVendorCode, 160),
  ]);
}

function decodePoReportRow(t: unknown[]): PoReportRecord {
  return {
    id: String(t[0] ?? ''),
    rowNo: n(t[1]),
    updatedAt: s(t[2], 40) || new Date(0).toISOString(),
    prepare: s(t[3], 120),
    filter: s(t[4], 160),
    storeName: s(t[5], 200),
    dateCopy: s(t[6], 64),
    datePicking: s(t[7], 64),
    postingDate: s(t[8], 64),
    dateOfUpdate: s(t[9], 64),
    dueDate: s(t[10], 64),
    generationTime: s(t[11], 64),
    brand: s(t[12], 120),
    departureTime: s(t[13], 64),
    kmReadingDeparture: s(t[14], 64),
    placeOfDeparture: s(t[15], 160),
    arivelTime: s(t[16], 64),
    kmReadingArrival: s(t[17], 64),
    placeOfArrival: s(t[18], 160),
    storeEmpOrPax: s(t[19], 160),
    signature: s(t[20], 120),
    drDate: s(t[21], 64),
    dnNumber: s(t[22], 80),
    deliveryBrand: s(t[23], 120),
    hsf: s(t[24], 80),
    numOfItems: s(t[25], 64),
    numOfPcs: s(t[26], 64),
    amount: s(t[27], 80),
    deliverySpacer: s(t[28], 80),
    awb: s(t[29], 120),
    dateDelivery: s(t[30], 64),
    driver: s(t[31], 120),
    policeNum: s(t[32], 64),
    dateReceived: s(t[33], 64),
    received: s(t[34], 120),
    storeCode: s(t[35], 80),
    poGps: s(t[36], 80),
    poStatus: s(t[37], 40),
    poStatusCancel: s(t[38], 32),
    poDate: s(t[39], 64),
    poQty: n(t[40]),
    poRemarks: s(t[41], 500),
    soYuna: s(t[42], 80),
    soStatus: s(t[43], 40),
    soStatusCancel: s(t[44], 32),
    soDate: s(t[45], 64),
    soQty: n(t[46]),
    soRemarks: s(t[47], 500),
    doYuna: s(t[48], 80),
    doStatus: s(t[49], 40),
    doStatusCancel: s(t[50], 32),
    doDate: s(t[51], 64),
    doQty: n(t[52]),
    doRemarks: s(t[53], 500),
    grpoGps: s(t[54], 80),
    grpoStatus: s(t[55], 40),
    grpoStatusCancel: s(t[56], 32),
    grpoDate: s(t[57], 64),
    grpoQty: n(t[58]),
    grpoRemarks: s(t[59], 500),
    toNumber: s(t[60], 80),
    toDate: s(t[61], 64),
    toQty: n(t[62]),
    tiNumber: s(t[63], 80),
    iReapTiDocNumber: s(t[64], 120),
    tiDate: s(t[65], 64),
    tiQty: n(t[66]),
    toReturNumber: s(t[67], 80),
    iReapToReturDocNumber: s(t[68], 120),
    toReturDate: s(t[69], 64),
    toReturQty: n(t[70]),
    reason: s(t[71], 160),
    tiReturNumber: s(t[72], 80),
    tiReturDate: s(t[73], 64),
    tiReturQty: n(t[74]),
    customerVendorCode: s(t[75], 160),
  };
}

function encodeItrListRow(r: ItrListRecord, idx: number): Array<string | number> {
  return trimTuple([
    sanitizeDocId(r.id, `lst${idx}`),
    n(r.rowNo),
    s(r.updatedAt, 40),
    s(r.dateCopy, 64),
    s(r.documentNumber, 80),
    s(r.postingDate, 64),
    s(r.dateOfUpdate, 64),
    s(r.dueDate, 64),
    s(r.generationTime, 64),
    s(r.filter, 160),
    s(r.toWarehouseCode, 80),
    s(r.storeName, 200),
    s(r.customerVendorCode, 80),
    n(r.totalQuantity),
    s(r.remarks, 500),
    s(r.documentStatus, 40),
  ]);
}

function decodeItrListRow(t: unknown[]): ItrListRecord {
  return {
    id: String(t[0] ?? ''),
    rowNo: n(t[1]),
    updatedAt: s(t[2], 40) || new Date(0).toISOString(),
    dateCopy: s(t[3], 64),
    documentNumber: s(t[4], 80),
    postingDate: s(t[5], 64),
    dateOfUpdate: s(t[6], 64),
    dueDate: s(t[7], 64),
    generationTime: s(t[8], 64),
    filter: s(t[9], 160),
    toWarehouseCode: s(t[10], 80),
    storeName: s(t[11], 200),
    customerVendorCode: s(t[12], 80),
    totalQuantity: n(t[13]),
    remarks: s(t[14], 500),
    documentStatus: s(t[15], 40),
  };
}

function encodeStoreRow(r: StoreItem, idx: number): Array<string | number> {
  return trimTuple([
    sanitizeDocId(r.id, `str${idx}`),
    s(r.warehouseCode, 80),
    s(r.warehouseName, 200),
    s(r.street, 300),
    s(r.city, 120),
    s(r.state, 120),
    s(r.location, 160),
    s(r.buildingFloorRoom, 160),
    s(r.inactive, 32),
    s(r.warehouseType, 80),
    s(r.businessPartnerCode, 80),
    s(r.storePhoneNumber, 64),
    s(r.sqm, 40),
    s(r.staff, 40),
    s(r.openStore, 64),
    s(r.conceptStore, 120),
    s(r.channel, 80),
    s(r.block, 120),
    s(r.zipCode, 40),
    s(r.county, 120),
    s(r.country, 80),
    s(r.defaultBinInternalNumber, 80),
    s(r.taxOffice, 120),
    s(r.addressName2, 200),
    s(r.addressName3, 200),
    s(r.closeDate1, 64),
    s(r.closeDate2, 64),
    s(r.creationDateHistory, 64),
  ]);
}

function decodeStoreRow(t: unknown[]): StoreItem {
  return {
    id: String(t[0] ?? ''),
    warehouseCode: s(t[1], 80),
    warehouseName: s(t[2], 200),
    street: s(t[3], 300),
    block: s(t[17], 120),
    zipCode: s(t[18], 40),
    city: s(t[4], 120),
    county: s(t[19], 120),
    country: s(t[20], 80),
    state: s(t[5], 120),
    location: s(t[6], 160),
    buildingFloorRoom: s(t[7], 160),
    defaultBinInternalNumber: s(t[21], 80),
    inactive: s(t[8], 32),
    warehouseType: s(t[9], 80),
    taxOffice: s(t[22], 120),
    addressName2: s(t[23], 200),
    addressName3: s(t[24], 200),
    businessPartnerCode: s(t[10], 80),
    storePhoneNumber: s(t[11], 64),
    closeDate1: s(t[25], 64),
    closeDate2: s(t[26], 64),
    sqm: s(t[12], 40),
    staff: s(t[13], 40),
    openStore: s(t[14], 64),
    conceptStore: s(t[15], 120),
    channel: s(t[16], 80),
    creationDateHistory: s(t[27], 64),
  };
}

function encodeSoWholesaleRow(
  r: SoWholesaleRecord,
  idx: number,
  prefix: string
): Array<string | number> {
  return trimTuple([
    sanitizeDocId(r.id, `${prefix}${idx}`),
    n(r.rowNo),
    s(r.updatedAt, 40),
    s(r.brand, 120),
    s(r.customerCode, 80),
    s(r.customerName, 200),
    s(r.soNumber, 80),
    safeStatus(r.soStatus),
    s(r.soStatusCancel, 32),
    s(r.refNumber, 120),
    s(r.soDate, 64),
    n(r.soQty),
    s(r.remarksSo, 500),
    s(r.doNumber, 80),
    safeStatus(r.doStatus),
    s(r.doStatusCancel, 32),
    s(r.doDate, 64),
    n(r.doQty),
    s(r.remarksDelivery, 500),
  ]);
}

function decodeSoWholesaleRow(t: unknown[]): SoWholesaleRecord {
  return {
    id: String(t[0] ?? ''),
    rowNo: n(t[1]),
    updatedAt: s(t[2], 40) || new Date(0).toISOString(),
    brand: s(t[3], 120),
    customerCode: s(t[4], 80),
    customerName: s(t[5], 200),
    soNumber: s(t[6], 80),
    soStatus: safeStatus(t[7]),
    soStatusCancel: s(t[8], 32),
    refNumber: s(t[9], 120),
    soDate: s(t[10], 64),
    soQty: n(t[11]),
    remarksSo: s(t[12], 500),
    doNumber: s(t[13], 80),
    doStatus: safeStatus(t[14]),
    doStatusCancel: s(t[15], 32),
    doDate: s(t[16], 64),
    doQty: n(t[17]),
    remarksDelivery: s(t[18], 500),
  };
}

function encodeRowForTable(tableKey: TableKey, row: unknown, idx: number): Array<string | number> {
  switch (tableKey) {
    case 'itrRecords':
    case 'itrGpsRecords':
      return encodeItrRow(row as ITRRecord, idx);
    case 'itrReportRecords':
    case 'itrReportGpsRecords':
      return encodeItrReportRow(row as ITRReportRecord, idx);
    case 'soReportRecords':
      return encodePoReportRow(row as PoReportRecord, idx, 'so');
    case 'soGpsReportRecords':
      return encodePoReportRow(row as PoReportRecord, idx, 'sogps');
    case 'soWholesaleYunaRecords':
      return encodeSoWholesaleRow(row as SoWholesaleRecord, idx, 'sowy');
    case 'soWholesaleGpsRecords':
      return encodeSoWholesaleRow(row as SoWholesaleRecord, idx, 'sowg');
    case 'intercompanyReportRecords':
      return encodePoReportRow(row as PoReportRecord, idx, 'ic');
    case 'itrListRecords':
      return encodeItrListRow(row as ItrListRecord, idx);
    case 'stores':
      return encodeStoreRow(row as StoreItem, idx);
  }
}

export function encodeTableRowsCompactPayload(
  tableKey: TableKey,
  rows: readonly unknown[]
): string {
  if (rows.length === 0) return '[]';
  const parts: string[] = new Array(rows.length);
  for (let i = 0; i < rows.length; i += 1) {
    parts[i] = JSON.stringify(encodeRowForTable(tableKey, rows[i], i));
  }
  return `[${parts.join(',')}]`;
}

export function encodeTableRowsToSingleChunkPayload(
  tableKey: TableKey,
  rows: readonly unknown[]
): { payload: string; byteLength: number } {
  const payload = encodeTableRowsCompactPayload(tableKey, rows);
  return { payload, byteLength: utf8ByteLength(payload) };
}

export function encodeTableToChunksFromIndex(
  tableKey: TableKey,
  rows: readonly unknown[],
  startChunkIndex: number,
  maxChunkBytes: number = MAX_CHUNK_UTF8_BYTES,
  maxRowsPerChunk: number = MAX_ROWS_PER_CHUNK
): EncodedTableChunk[] {
  if (rows.length === 0) {
    return [
      {
        docId: chunkDocId(tableKey, startChunkIndex),
        tableKey,
        chunkIndex: startChunkIndex,
        rowCount: 0,
        encoding: TABLE_CHUNK_ENCODING,
        payload: '[]',
        byteLength: 2,
      },
    ];
  }

  const chunks: EncodedTableChunk[] = [];
  let parts: string[] = [];
  let currentBytes = 2; // '[' + ']'

  const flush = () => {
    const payload = `[${parts.join(',')}]`;
    const chunkIndex = startChunkIndex + chunks.length;
    chunks.push({
      docId: chunkDocId(tableKey, chunkIndex),
      tableKey,
      chunkIndex,
      rowCount: parts.length,
      encoding: TABLE_CHUNK_ENCODING,
      payload,
      byteLength: currentBytes,
    });
    parts = [];
    currentBytes = 2;
  };

  for (let i = 0; i < rows.length; i += 1) {
    const serialized = JSON.stringify(encodeRowForTable(tableKey, rows[i], i));
    const itemBytes = utf8ByteLength(serialized);
    const addedBytes = parts.length === 0 ? itemBytes : itemBytes + 1; // comma separator

    if (
      parts.length > 0 &&
      (currentBytes + addedBytes > maxChunkBytes || parts.length >= maxRowsPerChunk)
    ) {
      flush();
    }

    parts.push(serialized);
    currentBytes += parts.length === 1 ? itemBytes : itemBytes + 1;
  }

  if (parts.length > 0) {
    flush();
  }

  return chunks;
}

export function encodeTableToChunks(
  tableKey: TableKey,
  rows: readonly unknown[],
  maxChunkBytes: number = MAX_CHUNK_UTF8_BYTES,
  maxRowsPerChunk: number = MAX_ROWS_PER_CHUNK
): EncodedTableChunk[] {
  return encodeTableToChunksFromIndex(tableKey, rows, 0, maxChunkBytes, maxRowsPerChunk);
}

export function decodeTableChunk<K extends TableKey>(
  tableKey: K,
  payload: string
): AppStatePayload[K] {
  if (!payload || payload === '[]') return [] as AppStatePayload[K];
  let parsed: unknown;
  try {
    parsed = JSON.parse(payload);
  } catch {
    return [] as AppStatePayload[K];
  }
  if (!Array.isArray(parsed)) return [] as AppStatePayload[K];

  const out: unknown[] = new Array(parsed.length);
  switch (tableKey) {
    case 'itrRecords':
    case 'itrGpsRecords':
      for (let i = 0; i < parsed.length; i += 1) {
        out[i] = decodeItrRow(Array.isArray(parsed[i]) ? parsed[i] : []);
      }
      break;
    case 'itrReportRecords':
    case 'itrReportGpsRecords':
      for (let i = 0; i < parsed.length; i += 1) {
        out[i] = decodeItrReportRow(Array.isArray(parsed[i]) ? parsed[i] : []);
      }
      break;
    case 'soReportRecords':
    case 'soGpsReportRecords':
    case 'intercompanyReportRecords':
      for (let i = 0; i < parsed.length; i += 1) {
        out[i] = decodePoReportRow(Array.isArray(parsed[i]) ? parsed[i] : []);
      }
      break;
    case 'soWholesaleYunaRecords':
    case 'soWholesaleGpsRecords':
      for (let i = 0; i < parsed.length; i += 1) {
        out[i] = decodeSoWholesaleRow(Array.isArray(parsed[i]) ? parsed[i] : []);
      }
      break;
    case 'itrListRecords':
      for (let i = 0; i < parsed.length; i += 1) {
        out[i] = decodeItrListRow(Array.isArray(parsed[i]) ? parsed[i] : []);
      }
      break;
    case 'stores':
      for (let i = 0; i < parsed.length; i += 1) {
        out[i] = decodeStoreRow(Array.isArray(parsed[i]) ? parsed[i] : []);
      }
      break;
  }
  return out as AppStatePayload[K];
}
