import { normalizeStatus } from '../utils/transferLogic';
import type {
  DeliveryTrackingFields,
  ITRRecord,
  ITRReportRecord,
  ItrListRecord,
  PoReportRecord,
  StoreItem,
  TransferStatus,
} from '../types/transfer';

const VALID_ID_REGEX = /^[a-zA-Z0-9_-]+$/;

export function sanitizeDocId(rawId: string | undefined, prefix: string): string {
  const cleaned = String(rawId ?? '')
    .trim()
    .replace(/[^a-zA-Z0-9_-]/g, '_')
    .slice(0, 128);
  if (cleaned.length > 0 && VALID_ID_REGEX.test(cleaned)) {
    return cleaned;
  }
  const suffix =
    typeof crypto !== 'undefined' && typeof crypto.randomUUID === 'function'
      ? crypto.randomUUID().replace(/[^a-zA-Z0-9_-]/g, '')
      : `${Date.now()}_${Math.random().toString(36).slice(2, 10)}`;
  return `${prefix}_${suffix}`.slice(0, 128);
}

export function clampStr(value: unknown, maxLength: number): string {
  if (value === null || value === undefined) return '';
  const str = String(value);
  return str.length > maxLength ? str.slice(0, maxLength) : str;
}

export function safeNum(value: unknown): number {
  const num = typeof value === 'number' ? value : Number.parseFloat(String(value ?? '0').replace(/,/g, ''));
  return Number.isFinite(num) ? num : 0;
}

export function safeStatus(value: unknown): TransferStatus {
  const normalized = normalizeStatus(String(value ?? ''));
  if (
    normalized === 'Open' ||
    normalized === 'TIn' ||
    normalized === 'Closed' ||
    normalized === 'Cancel Y' ||
    normalized === ''
  ) {
    return normalized;
  }
  return '';
}

export function buildDeliveryPayload(
  rec: Partial<DeliveryTrackingFields>
): Record<string, string> {
  return {
    departureTime: clampStr(rec.departureTime, 64),
    kmReadingDeparture: clampStr(rec.kmReadingDeparture, 64),
    placeOfDeparture: clampStr(rec.placeOfDeparture, 160),
    arivelTime: clampStr(rec.arivelTime, 64),
    kmReadingArrival: clampStr(rec.kmReadingArrival, 64),
    placeOfArrival: clampStr(rec.placeOfArrival, 160),
    storeEmpOrPax: clampStr(rec.storeEmpOrPax, 160),
    signature: clampStr(rec.signature, 120),
    drDate: clampStr(rec.drDate, 64),
    dnNumber: clampStr(rec.dnNumber, 80),
    deliveryBrand: clampStr(rec.deliveryBrand, 120),
    hsf: clampStr(rec.hsf, 80),
    numOfItems: clampStr(rec.numOfItems, 64),
    numOfPcs: clampStr(rec.numOfPcs, 64),
    amount: clampStr(rec.amount, 80),
    deliverySpacer: clampStr(rec.deliverySpacer, 80),
    awb: clampStr(rec.awb, 120),
    dateDelivery: clampStr(rec.dateDelivery, 64),
    driver: clampStr(rec.driver, 120),
    policeNum: clampStr(rec.policeNum, 64),
    dateReceived: clampStr(rec.dateReceived, 64),
    received: clampStr(rec.received, 120),
  };
}

export function buildItrPayload(
  rec: Omit<ITRRecord, 'id' | 'updatedAt'> | ITRRecord,
  ownerId: string,
  workspaceId: string
): Record<string, unknown> {
  return {
    ownerId: clampStr(ownerId, 128),
    workspaceId: clampStr(workspaceId, 128),
    rowNo: safeNum(rec.rowNo),
    prepare: clampStr(rec.prepare, 120),
    filter: clampStr(rec.filter, 160),
    storeName: clampStr(rec.storeName, 200),
    dateCopy: clampStr(rec.dateCopy, 64),
    datePicking: clampStr(rec.datePicking, 64),
    postingDate: clampStr(rec.postingDate, 64),
    dateOfUpdate: clampStr(rec.dateOfUpdate, 64),
    dueDate: clampStr(rec.dueDate, 64),
    generationTime: clampStr(rec.generationTime, 64),
    brand: clampStr(rec.brand, 120),
    ...buildDeliveryPayload(rec),
    itrNumber: clampStr(rec.itrNumber, 80),
    itrDate: clampStr(rec.itrDate, 64),
    reason: clampStr(rec.reason, 160),
    fromWarehouse: clampStr(rec.fromWarehouse, 80),
    toWarehouse: clampStr(rec.toWarehouse, 80),
    itrQty: safeNum(rec.itrQty),
    toNumber: clampStr(rec.toNumber, 80),
    iReapToDocNumber: clampStr(rec.iReapToDocNumber, 120),
    toStatusCancel: clampStr(rec.toStatusCancel, 32),
    tOutDate: clampStr(rec.tOutDate, 64),
    tOutQty: safeNum(rec.tOutQty),
    tInNumber: clampStr(rec.tInNumber, 80),
    iReapTInDocNumber: clampStr(rec.iReapTInDocNumber, 120),
    tInStatusCancel: clampStr(rec.tInStatusCancel, 32),
    tInDate: clampStr(rec.tInDate, 64),
    tInQty: safeNum(rec.tInQty),
    status: safeStatus(rec.status),
    remarks: clampStr(rec.remarks, 500),
    toRemarks: clampStr(rec.toRemarks, 500),
  };
}

export function buildItrReportPayload(
  rec: Omit<ITRReportRecord, 'id' | 'updatedAt'> | ITRReportRecord,
  ownerId: string,
  workspaceId: string
): Record<string, unknown> {
  return {
    ownerId: clampStr(ownerId, 128),
    workspaceId: clampStr(workspaceId, 128),
    rowNo: safeNum(rec.rowNo),
    brand: clampStr(rec.brand, 120),
    itrNumber: clampStr(rec.itrNumber, 80),
    itrStatus: safeStatus(rec.itrStatus),
    itrDate: clampStr(rec.itrDate, 64),
    fromWh: clampStr(rec.fromWh, 80),
    toWh: clampStr(rec.toWh, 80),
    reason: clampStr(rec.reason, 160),
    itrQty: safeNum(rec.itrQty),
    toNumber: clampStr(rec.toNumber, 80),
    iReapToDocNumber: clampStr(rec.iReapToDocNumber, 120),
    toStatusCancel: clampStr(rec.toStatusCancel, 32),
    toDate: clampStr(rec.toDate, 64),
    toQty: safeNum(rec.toQty),
    tInNumber: clampStr(rec.tInNumber, 80),
    iReapTInDocNumber: clampStr(rec.iReapTInDocNumber, 120),
    tInStatusCancel: clampStr(rec.tInStatusCancel, 32),
    tInDate: clampStr(rec.tInDate, 64),
    tInQty: safeNum(rec.tInQty),
    itrRemarks: clampStr(rec.itrRemarks, 500),
    toRemarks: clampStr(rec.toRemarks, 500),
  };
}

export function buildPoReportPayload(
  rec: Omit<PoReportRecord, 'id' | 'updatedAt'> | PoReportRecord,
  ownerId: string,
  workspaceId: string
): Record<string, unknown> {
  return {
    ownerId: clampStr(ownerId, 128),
    workspaceId: clampStr(workspaceId, 128),
    rowNo: safeNum(rec.rowNo),
    prepare: clampStr(rec.prepare, 120),
    filter: clampStr(rec.filter, 160),
    storeName: clampStr(rec.storeName, 200),
    dateCopy: clampStr(rec.dateCopy, 64),
    datePicking: clampStr(rec.datePicking, 64),
    postingDate: clampStr(rec.postingDate, 64),
    dateOfUpdate: clampStr(rec.dateOfUpdate, 64),
    dueDate: clampStr(rec.dueDate, 64),
    generationTime: clampStr(rec.generationTime, 64),
    brand: clampStr(rec.brand, 120),
    ...buildDeliveryPayload(rec),
    storeCode: clampStr(rec.storeCode, 80),
    poGps: clampStr(rec.poGps, 80),
    poStatus: clampStr(rec.poStatus, 40),
    poStatusCancel: clampStr(rec.poStatusCancel, 32),
    poDate: clampStr(rec.poDate, 64),
    poQty: safeNum(rec.poQty),
    poRemarks: clampStr(rec.poRemarks, 500),
    soYuna: clampStr(rec.soYuna, 80),
    soStatus: clampStr(rec.soStatus, 40),
    soStatusCancel: clampStr(rec.soStatusCancel, 32),
    soDate: clampStr(rec.soDate, 64),
    soQty: safeNum(rec.soQty),
    soRemarks: clampStr(rec.soRemarks, 500),
    doYuna: clampStr(rec.doYuna, 80),
    doStatus: clampStr(rec.doStatus, 40),
    doStatusCancel: clampStr(rec.doStatusCancel, 32),
    doDate: clampStr(rec.doDate, 64),
    doQty: safeNum(rec.doQty),
    doRemarks: clampStr(rec.doRemarks, 500),
    grpoGps: clampStr(rec.grpoGps, 80),
    grpoStatus: clampStr(rec.grpoStatus, 40),
    grpoStatusCancel: clampStr(rec.grpoStatusCancel, 32),
    grpoDate: clampStr(rec.grpoDate, 64),
    grpoQty: safeNum(rec.grpoQty),
    grpoRemarks: clampStr(rec.grpoRemarks, 500),
    toNumber: clampStr(rec.toNumber, 80),
    toDate: clampStr(rec.toDate, 64),
    toQty: safeNum(rec.toQty),
    tiNumber: clampStr(rec.tiNumber, 80),
    iReapTiDocNumber: clampStr(rec.iReapTiDocNumber, 120),
    tiDate: clampStr(rec.tiDate, 64),
    tiQty: safeNum(rec.tiQty),
    toReturNumber: clampStr(rec.toReturNumber, 80),
    iReapToReturDocNumber: clampStr(rec.iReapToReturDocNumber, 120),
    toReturDate: clampStr(rec.toReturDate, 64),
    toReturQty: safeNum(rec.toReturQty),
    reason: clampStr(rec.reason, 160),
    tiReturNumber: clampStr(rec.tiReturNumber, 80),
    tiReturDate: clampStr(rec.tiReturDate, 64),
    tiReturQty: safeNum(rec.tiReturQty),
  };
}

export function buildItrListPayload(
  rec: Omit<ItrListRecord, 'id' | 'updatedAt'> | ItrListRecord,
  ownerId: string,
  workspaceId: string
): Record<string, unknown> {
  return {
    ownerId: clampStr(ownerId, 128),
    workspaceId: clampStr(workspaceId, 128),
    rowNo: safeNum(rec.rowNo),
    dateCopy: clampStr(rec.dateCopy, 64),
    documentNumber: clampStr(rec.documentNumber, 80),
    postingDate: clampStr(rec.postingDate, 64),
    dateOfUpdate: clampStr(rec.dateOfUpdate, 64),
    dueDate: clampStr(rec.dueDate, 64),
    generationTime: clampStr(rec.generationTime, 64),
    filter: clampStr(rec.filter, 160),
    toWarehouseCode: clampStr(rec.toWarehouseCode, 80),
    storeName: clampStr(rec.storeName, 200),
    customerVendorCode: clampStr(rec.customerVendorCode, 80),
    totalQuantity: safeNum(rec.totalQuantity),
    remarks: clampStr(rec.remarks, 500),
    documentStatus: clampStr(rec.documentStatus, 40),
  };
}

export function buildStorePayload(
  rec: Omit<StoreItem, 'id'> | StoreItem,
  ownerId: string,
  workspaceId: string
): Record<string, unknown> {
  return {
    ownerId: clampStr(ownerId, 128),
    workspaceId: clampStr(workspaceId, 128),
    warehouseCode: clampStr(rec.warehouseCode, 80),
    warehouseName: clampStr(rec.warehouseName, 200),
    street: clampStr(rec.street, 300),
    city: clampStr(rec.city, 120),
    state: clampStr(rec.state, 120),
    location: clampStr(rec.location, 160),
    buildingFloorRoom: clampStr(rec.buildingFloorRoom, 160),
    inactive: clampStr(rec.inactive, 32),
    warehouseType: clampStr(rec.warehouseType, 80),
    businessPartnerCode: clampStr(rec.businessPartnerCode, 80),
    storePhoneNumber: clampStr(rec.storePhoneNumber, 64),
    sqm: clampStr(rec.sqm, 40),
    staff: clampStr(rec.staff, 40),
    openStore: clampStr(rec.openStore, 64),
    conceptStore: clampStr(rec.conceptStore, 120),
    channel: clampStr(rec.channel, 80),
  };
}

export function timestampToIso(val: unknown): string {
  if (!val) return new Date().toISOString();
  if (typeof val === 'string') return val;
  if (typeof val === 'object' && val !== null && 'toDate' in val && typeof (val as { toDate: () => Date }).toDate === 'function') {
    return (val as { toDate: () => Date }).toDate().toISOString();
  }
  return new Date().toISOString();
}
