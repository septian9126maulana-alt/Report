import type {
  AppStatePayload,
  DeliveryTrackingFields,
  GenericColumnDef,
  ITRRecord,
  ITRReportRecord,
  PoReportRecord,
  ReportAllRecord,
  ReportAllSourceKey,
  SoWholesaleRecord,
} from '../types/transfer';
import { parseDateToSortKey } from './dateFilter';
import { stripKnownNumberAffixes } from './templateNumberFormat';

export interface ReportAllSourceMeta {
  key: ReportAllSourceKey;
  label: string;
  shortLabel: string;
}

export const REPORT_ALL_SOURCES: ReportAllSourceMeta[] = [
  {
    key: 'intercompany',
    label: 'Intercompany Report',
    shortLabel: 'Intercompany',
  },
  {
    key: 'report',
    label: 'ITR - TOut - TIn Report YUNA',
    shortLabel: 'ITR Report YUNA',
  },
  {
    key: 'report-gps',
    label: 'ITR - TOut - TIn Report GPS',
    shortLabel: 'ITR Report GPS',
  },
  {
    key: 'so-wholesale-yuna',
    label: 'SO WHOLESALE YUNA',
    shortLabel: 'SO WS YUNA',
  },
  {
    key: 'so-wholesale-gps',
    label: 'SO WHOLESALE GPS',
    shortLabel: 'SO WS GPS',
  },
  { key: 'itr', label: 'ITR YUNA', shortLabel: 'ITR YUNA' },
  { key: 'itr-gps', label: 'ITR GPS', shortLabel: 'ITR GPS' },
  { key: 'so', label: 'SO YUNA', shortLabel: 'SO YUNA' },
  { key: 'so-gps', label: 'SO GPS', shortLabel: 'SO GPS' },
];

export const REPORT_ALL_COLUMNS: GenericColumnDef<ReportAllRecord>[] = [
  // Source badge column
  {
    key: 'sourceTemplate',
    label: 'Sumber Template',
    group: 'SUMBER TEMPLATE',
    width: 224,
    editable: false,
  },
  // Prep & Tracking + Core (exact user-specified order)
  { key: 'dateCopy', label: 'Date copy', group: 'PREPARATION & TRACKING', width: 108, type: 'date' },
  { key: 'datePicking', label: 'Date picking', group: 'PREPARATION & TRACKING', width: 112, type: 'date' },
  { key: 'prepare', label: 'Prepare', group: 'PREPARATION & TRACKING', width: 96 },
  { key: 'fromWh', label: 'From WH', group: 'PREPARATION & TRACKING', width: 220 },
  { key: 'storeName', label: 'Store Name', group: 'PREPARATION & TRACKING', width: 220 },
  {
    key: 'summaryDocNumber',
    label: 'SO YUNA / ITR Number / SO Number / SO GPS',
    group: 'PREPARATION & TRACKING',
    width: 240,
    headerHighlight: 'blue',
  },
  {
    key: 'summaryDocQty',
    label: 'SO Qty / ITR Qty',
    group: 'PREPARATION & TRACKING',
    width: 126,
    type: 'decimal',
    headerHighlight: 'blue',
  },
  {
    key: 'toOrDoNumber',
    label: 'TO Number / DO Number',
    group: 'PREPARATION & TRACKING',
    width: 168,
    headerHighlight: 'blue',
  },
  {
    key: 'toOrDoQty',
    label: 'TO Qty / DO Qty',
    group: 'PREPARATION & TRACKING',
    width: 124,
    type: 'decimal',
    headerHighlight: 'blue',
  },
  {
    key: 'postingDate',
    label: 'Posting Date',
    group: 'PREPARATION & TRACKING',
    width: 112,
    type: 'date',
    headerHighlight: 'yellow',
  },
  {
    key: 'dateOfUpdate',
    label: 'Date of Update',
    group: 'PREPARATION & TRACKING',
    width: 120,
    type: 'date',
    headerHighlight: 'yellow',
  },
  {
    key: 'dueDate',
    label: 'Due Date',
    group: 'PREPARATION & TRACKING',
    width: 108,
    type: 'date',
    headerHighlight: 'yellow',
  },
  {
    key: 'generationTime',
    label: 'Generation Time',
    group: 'PREPARATION & TRACKING',
    width: 126,
    headerHighlight: 'yellow',
  },
  {
    key: 'brand',
    label: 'Brand',
    group: 'PREPARATION & TRACKING',
    width: 158,
    headerHighlight: 'yellow',
  },
  {
    key: 'reason',
    label: 'Reason',
    group: 'PREPARATION & TRACKING',
    width: 154,
    headerHighlight: 'yellow',
  },
  {
    key: 'storeCodeOrToWh',
    label: 'Store Code / To WH / Customer Code',
    group: 'PREPARATION & TRACKING',
    width: 215,
    headerHighlight: 'blue',
  },

  // PO GPS
  { key: 'poGps', label: 'PO GPS', group: 'PO GPS', width: 120, headerHighlight: 'yellow' },
  { key: 'poStatus', label: 'PO Status', group: 'PO GPS', width: 102, headerHighlight: 'yellow' },
  {
    key: 'poStatusCancel',
    label: 'PO Status Cancel',
    group: 'PO GPS',
    width: 128,
    headerHighlight: 'yellow',
  },
  { key: 'poDate', label: 'PO Date', group: 'PO GPS', width: 108, type: 'date', headerHighlight: 'yellow' },
  { key: 'poQty', label: 'PO Qty', group: 'PO GPS', width: 96, type: 'decimal', headerHighlight: 'yellow' },
  { key: 'poRemarks', label: 'PO Remarks', group: 'PO GPS', width: 175, headerHighlight: 'yellow' },

  // Unified SO / ITR
  {
    key: 'docNumber',
    label: 'SO YUNA / ITR Number / SO Number / SO GPS',
    group: 'SO YUNA',
    width: 240,
    headerHighlight: 'blue',
  },
  {
    key: 'docStatus',
    label: 'SO Status / ITR Status',
    group: 'SO YUNA',
    width: 148,
    type: 'status',
    headerHighlight: 'blue',
  },
  {
    key: 'soStatusCancel',
    label: 'SO Status Cancel',
    group: 'SO YUNA',
    width: 128,
    headerHighlight: 'yellow',
  },
  {
    key: 'refNumber',
    label: 'Ref Number',
    group: 'SO YUNA',
    width: 132,
    headerHighlight: 'yellow',
  },
  {
    key: 'docDate',
    label: 'SO Date / ITR Date',
    group: 'SO YUNA',
    width: 138,
    type: 'date',
    headerHighlight: 'blue',
  },
  {
    key: 'docQty',
    label: 'SO Qty / ITR Qty',
    group: 'SO YUNA',
    width: 126,
    type: 'decimal',
    headerHighlight: 'blue',
  },
  {
    key: 'docRemarks',
    label: 'SO Remarks / ITR Remarks / Remarks SO',
    group: 'SO YUNA',
    width: 230,
    headerHighlight: 'blue',
  },

  // DO
  {
    key: 'doNumber',
    label: 'DO YUNA',
    group: 'DO YUNA',
    width: 138,
    headerHighlight: 'blue',
  },
  {
    key: 'doSectionToOrDoNumber',
    label: 'TO Number / DO Number',
    group: 'DO YUNA',
    width: 168,
    headerHighlight: 'blue',
  },
  { key: 'doStatus', label: 'DO Status', group: 'DO YUNA', width: 102, headerHighlight: 'yellow' },
  {
    key: 'doStatusCancel',
    label: 'DO Status Cancel',
    group: 'DO YUNA',
    width: 128,
    headerHighlight: 'yellow',
  },
  { key: 'doDate', label: 'DO Date', group: 'DO YUNA', width: 108, type: 'date', headerHighlight: 'yellow' },
  { key: 'doQty', label: 'DO Qty', group: 'DO YUNA', width: 96, type: 'decimal', headerHighlight: 'yellow' },
  {
    key: 'doRemarks',
    label: 'DO Remarks / Remarks Delivery',
    group: 'DO YUNA',
    width: 210,
    headerHighlight: 'blue',
  },

  // GRPO GPS
  { key: 'grpoGps', label: 'GRPO GPS', group: 'GRPO GPS', width: 120, headerHighlight: 'yellow' },
  { key: 'grpoStatus', label: 'GRPO Status', group: 'GRPO GPS', width: 110, headerHighlight: 'yellow' },
  {
    key: 'grpoStatusCancel',
    label: 'GRPO Status Cancel',
    group: 'GRPO GPS',
    width: 138,
    headerHighlight: 'yellow',
  },
  {
    key: 'grpoDate',
    label: 'GRPO Date',
    group: 'GRPO GPS',
    width: 108,
    type: 'date',
    headerHighlight: 'yellow',
  },
  {
    key: 'grpoQty',
    label: 'GRPO Qty',
    group: 'GRPO GPS',
    width: 98,
    type: 'decimal',
    headerHighlight: 'yellow',
  },
  { key: 'grpoRemarks', label: 'GRPO Remarks', group: 'GRPO GPS', width: 175, headerHighlight: 'yellow' },

  // Transfer Out (TO)
  {
    key: 'toNumber',
    label: 'TO Number',
    group: 'TRANSFER OUT (TOUT)',
    width: 124,
    headerHighlight: 'yellow',
  },
  {
    key: 'iReapToDocNumber',
    label: 'iReap TO Doc Number',
    group: 'TRANSFER OUT (TOUT)',
    width: 162,
    headerHighlight: 'yellow',
  },
  {
    key: 'toStatusCancel',
    label: 'TO Status Cancel',
    group: 'TRANSFER OUT (TOUT)',
    width: 128,
    headerHighlight: 'yellow',
  },
  {
    key: 'toDate',
    label: 'TO Date',
    group: 'TRANSFER OUT (TOUT)',
    width: 108,
    type: 'date',
    headerHighlight: 'yellow',
  },
  {
    key: 'toQty',
    label: 'TO Qty',
    group: 'TRANSFER OUT (TOUT)',
    width: 96,
    type: 'decimal',
    headerHighlight: 'yellow',
  },
  {
    key: 'toRemarks',
    label: 'TO Remarks',
    group: 'TRANSFER OUT (TOUT)',
    width: 175,
    headerHighlight: 'yellow',
  },

  // Delivery & Logistics (22 cols matching user template)
  { key: 'departureTime', label: 'DEPARTURE TIME', group: 'DELIVERY & LOGISTICS', width: 128 },
  { key: 'kmReadingDeparture', label: 'KM READING', group: 'DELIVERY & LOGISTICS', width: 108 },
  { key: 'placeOfDeparture', label: 'PLACE OF DEPARTURE', group: 'DELIVERY & LOGISTICS', width: 158 },
  { key: 'arivelTime', label: 'ARIVEL TIME', group: 'DELIVERY & LOGISTICS', width: 112 },
  { key: 'kmReadingArrival', label: 'KM READING', group: 'DELIVERY & LOGISTICS', width: 108 },
  { key: 'placeOfArrival', label: 'PLACE OF ARRIVAL', group: 'DELIVERY & LOGISTICS', width: 152 },
  { key: 'storeEmpOrPax', label: 'NAME OF STORE', group: 'DELIVERY & LOGISTICS', width: 146 },
  { key: 'signature', label: 'SIGNATURE', group: 'DELIVERY & LOGISTICS', width: 112 },
  { key: 'drDate', label: 'DR DATE', group: 'DELIVERY & LOGISTICS', width: 104, type: 'date' },
  { key: 'dnNumber', label: 'DN#', group: 'DELIVERY & LOGISTICS', width: 112 },
  {
    key: 'deliveryBrand',
    label: 'BRAND',
    group: 'DELIVERY & LOGISTICS',
    width: 158,
    headerHighlight: 'yellow',
  },
  { key: 'hsf', label: '# OF BOXES', group: 'DELIVERY & LOGISTICS', width: 102 },
  { key: 'numOfItems', label: '# OF ITEMS', group: 'DELIVERY & LOGISTICS', width: 102 },
  { key: 'numOfPcs', label: '# OF PCS', group: 'DELIVERY & LOGISTICS', width: 96 },
  { key: 'amount', label: 'AMOUNT', group: 'DELIVERY & LOGISTICS', width: 104 },
  { key: 'deliverySpacer', label: 'REMARKS', group: 'DELIVERY & LOGISTICS', width: 140 },
  { key: 'awb', label: 'AWB', group: 'DELIVERY & LOGISTICS', width: 122 },
  { key: 'dateDelivery', label: 'DATE DELIVERY', group: 'DELIVERY & LOGISTICS', width: 120, type: 'date' },
  { key: 'driver', label: 'DRIVER', group: 'DELIVERY & LOGISTICS', width: 124 },
  { key: 'policeNum', label: 'POLICE NUM', group: 'DELIVERY & LOGISTICS', width: 116 },
  { key: 'dateReceived', label: 'DATE RECEIVED', group: 'DELIVERY & LOGISTICS', width: 120, type: 'date' },
  { key: 'received', label: 'RECEIVED', group: 'DELIVERY & LOGISTICS', width: 110 },

  // Transfer In (TI)
  {
    key: 'tiNumber',
    label: 'TI Number',
    group: 'TRANSFER IN (TIN)',
    width: 124,
    headerHighlight: 'yellow',
  },
  {
    key: 'iReapTiDocNumber',
    label: 'iReap TI Doc Number',
    group: 'TRANSFER IN (TIN)',
    width: 162,
    headerHighlight: 'yellow',
  },
  {
    key: 'tInStatusCancel',
    label: 'TIn Status Cancel',
    group: 'TRANSFER IN (TIN)',
    width: 132,
    headerHighlight: 'yellow',
  },
  {
    key: 'tiDate',
    label: 'TI Date',
    group: 'TRANSFER IN (TIN)',
    width: 108,
    type: 'date',
    headerHighlight: 'yellow',
  },
  {
    key: 'tiQty',
    label: 'TI Qty',
    group: 'TRANSFER IN (TIN)',
    width: 96,
    type: 'decimal',
    headerHighlight: 'yellow',
  },

  // TO & TI Retur
  {
    key: 'toReturNumber',
    label: 'TO Retur Number',
    group: 'TO & TI RETUR',
    width: 138,
    headerHighlight: 'yellow',
  },
  {
    key: 'iReapToReturDocNumber',
    label: 'iReap TO Retur Doc Number',
    group: 'TO & TI RETUR',
    width: 186,
    headerHighlight: 'yellow',
  },
  {
    key: 'toReturDate',
    label: 'TO Retur Date',
    group: 'TO & TI RETUR',
    width: 118,
    type: 'date',
    headerHighlight: 'yellow',
  },
  {
    key: 'toReturQty',
    label: 'TO Retur Qty',
    group: 'TO & TI RETUR',
    width: 110,
    type: 'decimal',
    headerHighlight: 'yellow',
  },
  {
    key: 'returReason',
    label: 'Reason',
    group: 'TO & TI RETUR',
    width: 154,
    headerHighlight: 'yellow',
  },
  {
    key: 'tiReturNumber',
    label: 'TI Retur Number',
    group: 'TO & TI RETUR',
    width: 136,
    headerHighlight: 'yellow',
  },
  {
    key: 'tiReturDate',
    label: 'TI Retur Date',
    group: 'TO & TI RETUR',
    width: 116,
    type: 'date',
    headerHighlight: 'yellow',
  },
  {
    key: 'tiReturQty',
    label: 'TI Retur Qty',
    group: 'TO & TI RETUR',
    width: 108,
    type: 'decimal',
    headerHighlight: 'yellow',
  },
];

const EMPTY_DELIVERY: DeliveryTrackingFields = {
  departureTime: '',
  kmReadingDeparture: '',
  placeOfDeparture: '',
  arivelTime: '',
  kmReadingArrival: '',
  placeOfArrival: '',
  storeEmpOrPax: '',
  signature: '',
  drDate: '',
  dnNumber: '',
  deliveryBrand: '',
  hsf: '',
  numOfItems: '',
  numOfPcs: '',
  amount: '',
  deliverySpacer: '',
  awb: '',
  dateDelivery: '',
  driver: '',
  policeNum: '',
  dateReceived: '',
  received: '',
};

const DELIVERY_FIELD_SET = new Set<string>(Object.keys(EMPTY_DELIVERY));

function normKey(value: string | undefined | null): string {
  return (value ?? '').trim().toUpperCase();
}

function makeEmptyReportAllRow(
  rowNo: number,
  sourceKey: ReportAllSourceKey,
  sourceTemplate: string,
  sourceRecordId: string,
  updatedAt: string,
  matchedSourceKeys: ReportAllSourceKey[]
): ReportAllRecord {
  return {
    id: `${sourceKey}::${sourceRecordId}`,
    rowNo,
    sourceKey,
    sourceRecordId,
    sourceTemplate,
    matchedSourceKeys,
    prepare: '',
    fromWh: '',
    storeName: '',
    summaryDocNumber: '',
    summaryDocQty: 0,
    toOrDoNumber: '',
    toOrDoQty: 0,
    dateCopy: '',
    datePicking: '',
    postingDate: '',
    dateOfUpdate: '',
    dueDate: '',
    generationTime: '',
    brand: '',
    reason: '',
    storeCodeOrToWh: '',
    poGps: '',
    poStatus: '',
    poStatusCancel: '',
    poDate: '',
    poQty: 0,
    poRemarks: '',
    docNumber: '',
    docStatus: '',
    soStatusCancel: '',
    refNumber: '',
    docDate: '',
    docQty: 0,
    docRemarks: '',
    doNumber: '',
    doSectionToOrDoNumber: '',
    doStatus: '',
    doStatusCancel: '',
    doDate: '',
    doQty: 0,
    doRemarks: '',
    grpoGps: '',
    grpoStatus: '',
    grpoStatusCancel: '',
    grpoDate: '',
    grpoQty: 0,
    grpoRemarks: '',
    toNumber: '',
    iReapToDocNumber: '',
    toStatusCancel: '',
    toDate: '',
    toQty: 0,
    toRemarks: '',
    ...EMPTY_DELIVERY,
    tiNumber: '',
    iReapTiDocNumber: '',
    tInStatusCancel: '',
    tiDate: '',
    tiQty: 0,
    toReturNumber: '',
    iReapToReturDocNumber: '',
    toReturDate: '',
    toReturQty: 0,
    returReason: '',
    tiReturNumber: '',
    tiReturDate: '',
    tiReturQty: 0,
    updatedAt,
  };
}

function copyDeliveryFields(
  src: DeliveryTrackingFields | undefined,
  fallbackBrand: string
): DeliveryTrackingFields {
  if (!src) {
    return {
      ...EMPTY_DELIVERY,
      deliveryBrand: fallbackBrand,
    };
  }
  return {
    departureTime: src.departureTime ?? '',
    kmReadingDeparture: src.kmReadingDeparture ?? '',
    placeOfDeparture: src.placeOfDeparture ?? '',
    arivelTime: src.arivelTime ?? '',
    kmReadingArrival: src.kmReadingArrival ?? '',
    placeOfArrival: src.placeOfArrival ?? '',
    storeEmpOrPax: src.storeEmpOrPax ?? '',
    signature: src.signature ?? '',
    drDate: src.drDate ?? '',
    dnNumber: src.dnNumber ?? '',
    deliveryBrand: src.deliveryBrand || fallbackBrand,
    hsf: src.hsf ?? '',
    numOfItems: src.numOfItems ?? '',
    numOfPcs: src.numOfPcs ?? '',
    amount: src.amount ?? '',
    deliverySpacer: src.deliverySpacer ?? '',
    awb: src.awb ?? '',
    dateDelivery: src.dateDelivery ?? '',
    driver: src.driver ?? '',
    policeNum: src.policeNum ?? '',
    dateReceived: src.dateReceived ?? '',
    received: src.received ?? '',
  };
}

function isNonEmptyItr(rec: ITRRecord): boolean {
  return Boolean(
    rec.itrNumber?.trim() ||
      rec.toNumber?.trim() ||
      rec.tInNumber?.trim() ||
      rec.brand?.trim() ||
      rec.storeName?.trim() ||
      rec.customerVendorCode?.trim() ||
      rec.fromWarehouse?.trim() ||
      rec.toWarehouse?.trim() ||
      rec.prepare?.trim() ||
      rec.remarks?.trim()
  );
}

function isNonEmptyItrReport(rec: ITRReportRecord): boolean {
  return Boolean(
    rec.itrNumber?.trim() ||
      rec.toNumber?.trim() ||
      rec.tInNumber?.trim() ||
      rec.brand?.trim() ||
      rec.fromWh?.trim() ||
      rec.toWh?.trim() ||
      rec.itrRemarks?.trim()
  );
}

function isNonEmptyPo(rec: PoReportRecord): boolean {
  return Boolean(
    rec.soYuna?.trim() ||
      rec.poGps?.trim() ||
      rec.doYuna?.trim() ||
      rec.grpoGps?.trim() ||
      rec.toNumber?.trim() ||
      rec.tiNumber?.trim() ||
      rec.brand?.trim() ||
      rec.storeCode?.trim() ||
      rec.storeName?.trim() ||
      rec.customerVendorCode?.trim() ||
      rec.prepare?.trim()
  );
}

function isNonEmptySoWholesale(rec: SoWholesaleRecord): boolean {
  return Boolean(
    rec.soNumber?.trim() ||
      rec.doNumber?.trim() ||
      rec.refNumber?.trim() ||
      rec.brand?.trim() ||
      rec.customerCode?.trim() ||
      rec.customerName?.trim()
  );
}

interface ItrLookupIndex {
  byItrNo: Map<string, ITRRecord>;
  byToNo: Map<string, ITRRecord>;
}

const itrIndexCache = new WeakMap<readonly ITRRecord[], ItrLookupIndex>();
const poIndexCache = new WeakMap<readonly PoReportRecord[], PoLookupIndex>();
const storeLookupCache = new WeakMap<readonly AppStatePayload['stores'][number][], Map<string, string>>();
const warehouseCodeLookupCache = new WeakMap<
  readonly AppStatePayload['stores'][number][],
  Map<string, string>
>();

function getStoreLookup(stores: AppStatePayload['stores'] | undefined): Map<string, string> {
  const arr = stores ?? [];
  const cached = storeLookupCache.get(arr);
  if (cached) return cached;
  const storeLookup = new Map<string, string>();
  for (let i = 0; i < arr.length; i += 1) {
    const s = arr[i];
    if (s.warehouseCode && s.warehouseName) {
      storeLookup.set(normKey(s.warehouseCode), s.warehouseName.trim());
    }
    if (s.businessPartnerCode && s.warehouseName) {
      storeLookup.set(normKey(s.businessPartnerCode), s.warehouseName.trim());
    }
  }
  storeLookupCache.set(arr, storeLookup);
  return storeLookup;
}

/**
 * Exact lookup from Store Name template's `Warehouse Code` -> `Warehouse Name`
 * (used whenever `From WH` is populated on a Report All row).
 */
function getWarehouseCodeLookup(stores: AppStatePayload['stores'] | undefined): Map<string, string> {
  const arr = stores ?? [];
  const cached = warehouseCodeLookupCache.get(arr);
  if (cached) return cached;
  const whLookup = new Map<string, string>();
  for (let i = 0; i < arr.length; i += 1) {
    const s = arr[i];
    if (s.warehouseCode && s.warehouseName) {
      whLookup.set(normKey(s.warehouseCode), s.warehouseName.trim());
    }
  }
  warehouseCodeLookupCache.set(arr, whLookup);
  return whLookup;
}

function indexItrOperational(records: ITRRecord[]): ItrLookupIndex {
  const cached = itrIndexCache.get(records);
  if (cached) return cached;
  const byItrNo = new Map<string, ITRRecord>();
  const byToNo = new Map<string, ITRRecord>();
  for (let i = 0; i < records.length; i += 1) {
    const r = records[i];
    const itrKey = normKey(r.itrNumber);
    if (itrKey && !byItrNo.has(itrKey)) byItrNo.set(itrKey, r);
    const toKey = normKey(r.toNumber);
    if (toKey && !byToNo.has(toKey)) byToNo.set(toKey, r);
  }
  const idx = { byItrNo, byToNo };
  itrIndexCache.set(records, idx);
  return idx;
}

interface PoLookupIndex {
  bySoNo: Map<string, PoReportRecord>;
  byToNo: Map<string, PoReportRecord>;
  byDoNo: Map<string, PoReportRecord>;
  byPoGps: Map<string, PoReportRecord>;
}

function indexPoOperational(records: PoReportRecord[]): PoLookupIndex {
  const cached = poIndexCache.get(records);
  if (cached) return cached;
  const bySoNo = new Map<string, PoReportRecord>();
  const byToNo = new Map<string, PoReportRecord>();
  const byDoNo = new Map<string, PoReportRecord>();
  const byPoGps = new Map<string, PoReportRecord>();
  for (let i = 0; i < records.length; i += 1) {
    const r = records[i];
    const soKey = normKey(r.soYuna);
    if (soKey && !bySoNo.has(soKey)) bySoNo.set(soKey, r);
    const toKey = normKey(r.toNumber);
    if (toKey && !byToNo.has(toKey)) byToNo.set(toKey, r);
    const doKey = normKey(r.doYuna);
    if (doKey && !byDoNo.has(doKey)) byDoNo.set(doKey, r);
    const poKey = normKey(r.poGps);
    if (poKey && !byPoGps.has(poKey)) byPoGps.set(poKey, r);
  }
  const idx = { bySoNo, byToNo, byDoNo, byPoGps };
  poIndexCache.set(records, idx);
  return idx;
}

const REPORT_ALL_NUMBER_AFFIXES: Record<
  ReportAllSourceKey,
  {
    docPrefix: string;
    docSuffix: string;
    toDoPrefix: string;
    toDoSuffix: string;
  }
> = {
  itr: { docPrefix: 'ITR-', docSuffix: '-Y', toDoPrefix: 'TO-', toDoSuffix: '-Y' },
  'itr-gps': { docPrefix: 'ITR-', docSuffix: '-G', toDoPrefix: 'TO-', toDoSuffix: '-G' },
  report: { docPrefix: 'ITR-', docSuffix: '-Y', toDoPrefix: 'TO-', toDoSuffix: '-Y' },
  'report-gps': { docPrefix: 'ITR-', docSuffix: '-G', toDoPrefix: 'TO-', toDoSuffix: '-G' },
  so: { docPrefix: 'SO-', docSuffix: '-Y', toDoPrefix: 'DO-', toDoSuffix: '-Y' },
  'so-gps': { docPrefix: 'SO-', docSuffix: '-G', toDoPrefix: 'DO-', toDoSuffix: '-G' },
  intercompany: { docPrefix: 'SO-', docSuffix: '-Y', toDoPrefix: 'TO-', toDoSuffix: '-G' },
  'so-wholesale-yuna': { docPrefix: 'SO-', docSuffix: '-Y', toDoPrefix: 'DO-', toDoSuffix: '-Y' },
  'so-wholesale-gps': { docPrefix: 'SO-', docSuffix: '-G', toDoPrefix: 'DO-', toDoSuffix: '-G' },
};

export function formatReportAllNumber(
  raw: string,
  sourceKey: ReportAllSourceKey,
  kind: 'doc' | 'toDo'
): string {
  const trimmed = raw.trim();
  if (!trimmed) return '';
  const aff = REPORT_ALL_NUMBER_AFFIXES[sourceKey];
  if (!aff) return trimmed;
  const prefix = kind === 'doc' ? aff.docPrefix : aff.toDoPrefix;
  const suffix = kind === 'doc' ? aff.docSuffix : aff.toDoSuffix;
  const core = stripKnownNumberAffixes(trimmed) || trimmed;
  return `${prefix}${core}${suffix}`;
}

export function stripReportAllNumberAffix(
  raw: string,
  sourceKey: ReportAllSourceKey,
  kind: 'doc' | 'toDo'
): string {
  const trimmed = raw.trim();
  if (!trimmed) return '';
  const aff = REPORT_ALL_NUMBER_AFFIXES[sourceKey];
  if (!aff) return trimmed;
  return stripKnownNumberAffixes(trimmed) || trimmed;
}

function reportAllFieldSuffix(sourceKey: ReportAllSourceKey, prefix: string): string {
  if (sourceKey === 'intercompany') {
    if (prefix === 'SO-' || prefix === 'DO-') return '-Y';
    if (prefix === 'TO-' || prefix === 'TI-' || prefix === 'PO-' || prefix === 'GR-') return '-G';
  }
  return REPORT_ALL_NUMBER_AFFIXES[sourceKey]?.docSuffix ?? '';
}

function formatReportAllFieldNumber(
  raw: string,
  sourceKey: ReportAllSourceKey,
  prefix: string
): string {
  const trimmed = (raw || '').trim();
  if (!trimmed) return '';
  const suffix = reportAllFieldSuffix(sourceKey, prefix);
  let core = stripKnownNumberAffixes(trimmed) || trimmed;
  if (prefix === 'GR-') {
    core = core.replace(/^GRPO-/i, '').replace(/^GR-/i, '').trim() || core;
  }
  return `${prefix}${core}${suffix}`;
}

export function formatReportAllRowNumbers(row: ReportAllRecord): ReportAllRecord {
  const docPrefix = REPORT_ALL_NUMBER_AFFIXES[row.sourceKey]?.docPrefix ?? '';
  const docNumber = docPrefix
    ? formatReportAllFieldNumber(row.docNumber || row.summaryDocNumber, row.sourceKey, docPrefix)
    : row.docNumber;
  const toNumber = formatReportAllFieldNumber(row.toNumber, row.sourceKey, 'TO-');
  const doNumber = formatReportAllFieldNumber(row.doNumber, row.sourceKey, 'DO-');
  const tiNumber = formatReportAllFieldNumber(row.tiNumber, row.sourceKey, 'TI-');
  const toReturNumber = formatReportAllFieldNumber(row.toReturNumber, row.sourceKey, 'TO-');
  const tiReturNumber = formatReportAllFieldNumber(row.tiReturNumber, row.sourceKey, 'TI-');
  const poGps =
    row.sourceKey === 'intercompany'
      ? formatReportAllFieldNumber(row.poGps, row.sourceKey, 'PO-')
      : row.poGps;
  const grpoGps =
    row.sourceKey === 'intercompany'
      ? formatReportAllFieldNumber(row.grpoGps, row.sourceKey, 'GR-')
      : row.grpoGps;
  const toOrDoNumber = toNumber || doNumber;
  return {
    ...row,
    summaryDocNumber: docNumber,
    docNumber,
    toNumber,
    doNumber,
    tiNumber,
    toReturNumber,
    tiReturNumber,
    poGps,
    grpoGps,
    toOrDoNumber,
    doSectionToOrDoNumber: toOrDoNumber,
  };
}

const REPORT_ALL_AUTO_NUMBER_KEYS: Array<keyof ReportAllRecord> = [
  'summaryDocNumber',
  'docNumber',
  'toOrDoNumber',
  'doSectionToOrDoNumber',
  'doNumber',
  'toNumber',
  'tiNumber',
  'toReturNumber',
  'tiReturNumber',
  'poGps',
  'grpoGps',
];

function copyReportAllAutoNumbers(target: ReportAllRecord, source: ReportAllRecord): ReportAllRecord {
  const next = { ...target };
  for (const key of REPORT_ALL_AUTO_NUMBER_KEYS) {
    (next as unknown as Record<string, unknown>)[key] = source[key];
  }
  return next;
}

const YUNA_SIA_REGULLAR_WH = 'YUNA SIA REGULLAR';

function hasOnlRemark(remarks: string | undefined): boolean {
  return typeof remarks === 'string' && remarks.toUpperCase().includes('ONL');
}

function mapIntercompanyWithOptionalSo(
  ic: PoReportRecord,
  linkedSo: PoReportRecord | undefined,
  rowNo: number,
  warehouseCodeLookup: Map<string, string>
): ReportAllRecord {
  const matchedSources: ReportAllSourceKey[] = linkedSo ? ['intercompany', 'so'] : ['intercompany'];
  const label = linkedSo ? 'Intercompany Report + SO YUNA' : 'Intercompany Report';
  const deliv = linkedSo ?? ic;
  const brand = ic.brand || linkedSo?.brand || '';
  const storeCode = ic.storeCode || linkedSo?.storeCode || '';
  const resolvedStoreName = storeCode
    ? warehouseCodeLookup.get(normKey(storeCode)) ?? ''
    : '';
  const rawDocNumber = ic.soYuna || linkedSo?.soYuna || '';
  const docNumber = formatReportAllNumber(rawDocNumber, 'intercompany', 'doc');
  const docQty = Number(ic.soQty) || Number(linkedSo?.soQty) || 0;
  const doNumber = ic.doYuna || linkedSo?.doYuna || '';
  const doQty = Number(ic.doQty) || Number(linkedSo?.doQty) || 0;
  const toNumber = ic.toNumber || linkedSo?.toNumber || '';
  const toQty = Number(ic.toQty) || Number(linkedSo?.toQty) || 0;
  const toOrDoNumber = '';
  const toOrDoQty = toQty || doQty;

  return {
    id: `intercompany::${ic.id}`,
    rowNo,
    sourceKey: 'intercompany',
    sourceRecordId: ic.id,
    sourceTemplate: label,
    matchedSourceKeys: matchedSources,
    linkedOperationalKey: linkedSo ? 'so' : undefined,
    linkedOperationalRecordId: linkedSo?.id,
    prepare: linkedSo?.prepare || ic.prepare || '',
    fromWh:
      linkedSo && hasOnlRemark(linkedSo.soRemarks)
        ? YUNA_SIA_REGULLAR_WH
        : 'YUNA REGULAR',
    storeName: resolvedStoreName,
    summaryDocNumber: docNumber,
    summaryDocQty: docQty,
    toOrDoNumber,
    toOrDoQty,
    dateCopy: linkedSo?.dateCopy || ic.dateCopy || '',
    datePicking: linkedSo?.datePicking || ic.datePicking || '',
    postingDate: linkedSo?.postingDate || ic.postingDate || '',
    dateOfUpdate: linkedSo?.dateOfUpdate || ic.dateOfUpdate || '',
    dueDate: linkedSo?.dueDate || ic.dueDate || '',
    generationTime: linkedSo?.generationTime || ic.generationTime || '',
    brand,
    reason: '',
    storeCodeOrToWh: storeCode,
    poGps: ic.poGps || linkedSo?.poGps || '',
    poStatus: ic.poStatus || linkedSo?.poStatus || '',
    poStatusCancel: ic.poStatusCancel || linkedSo?.poStatusCancel || '',
    poDate: ic.poDate || linkedSo?.poDate || '',
    poQty: Number(ic.poQty) || Number(linkedSo?.poQty) || 0,
    poRemarks: ic.poRemarks || linkedSo?.poRemarks || '',
    docNumber,
    docStatus: ic.soStatus || linkedSo?.soStatus || '',
    soStatusCancel: ic.soStatusCancel || linkedSo?.soStatusCancel || '',
    refNumber: '',
    docDate: ic.soDate || linkedSo?.soDate || '',
    docQty,
    docRemarks: ic.soRemarks || linkedSo?.soRemarks || '',
    doNumber,
    doSectionToOrDoNumber: toOrDoNumber,
    doStatus: ic.doStatus || linkedSo?.doStatus || '',
    doStatusCancel: ic.doStatusCancel || linkedSo?.doStatusCancel || '',
    doDate: ic.doDate || linkedSo?.doDate || '',
    doQty,
    doRemarks: ic.doRemarks || linkedSo?.doRemarks || '',
    grpoGps: ic.grpoGps || linkedSo?.grpoGps || '',
    grpoStatus: ic.grpoStatus || linkedSo?.grpoStatus || '',
    grpoStatusCancel: ic.grpoStatusCancel || linkedSo?.grpoStatusCancel || '',
    grpoDate: ic.grpoDate || linkedSo?.grpoDate || '',
    grpoQty: Number(ic.grpoQty) || Number(linkedSo?.grpoQty) || 0,
    grpoRemarks: ic.grpoRemarks || linkedSo?.grpoRemarks || '',
    toNumber,
    iReapToDocNumber: '',
    toStatusCancel: '',
    toDate: ic.toDate || linkedSo?.toDate || '',
    toQty,
    toRemarks: '',
    departureTime: deliv.departureTime ?? '',
    kmReadingDeparture: deliv.kmReadingDeparture ?? '',
    placeOfDeparture: deliv.placeOfDeparture ?? '',
    arivelTime: deliv.arivelTime ?? '',
    kmReadingArrival: deliv.kmReadingArrival ?? '',
    placeOfArrival: deliv.placeOfArrival ?? '',
    storeEmpOrPax: deliv.storeEmpOrPax ?? '',
    signature: deliv.signature ?? '',
    drDate: deliv.drDate ?? '',
    dnNumber: deliv.dnNumber ?? '',
    deliveryBrand: deliv.deliveryBrand || brand,
    hsf: deliv.hsf ?? '',
    numOfItems: deliv.numOfItems ?? '',
    numOfPcs: deliv.numOfPcs ?? '',
    amount: deliv.amount ?? '',
    deliverySpacer: deliv.deliverySpacer ?? '',
    awb: deliv.awb ?? '',
    dateDelivery: deliv.dateDelivery ?? '',
    driver: deliv.driver ?? '',
    policeNum: deliv.policeNum ?? '',
    dateReceived: deliv.dateReceived ?? '',
    received: deliv.received ?? '',
    tiNumber: ic.tiNumber || linkedSo?.tiNumber || '',
    iReapTiDocNumber: ic.iReapTiDocNumber || linkedSo?.iReapTiDocNumber || '',
    tInStatusCancel: '',
    tiDate: ic.tiDate || linkedSo?.tiDate || '',
    tiQty: Number(ic.tiQty) || Number(linkedSo?.tiQty) || 0,
    toReturNumber: ic.toReturNumber || linkedSo?.toReturNumber || '',
    iReapToReturDocNumber: ic.iReapToReturDocNumber || linkedSo?.iReapToReturDocNumber || '',
    toReturDate: ic.toReturDate || linkedSo?.toReturDate || '',
    toReturQty: Number(ic.toReturQty) || Number(linkedSo?.toReturQty) || 0,
    returReason: ic.reason || linkedSo?.reason || '',
    tiReturNumber: ic.tiReturNumber || linkedSo?.tiReturNumber || '',
    tiReturDate: ic.tiReturDate || linkedSo?.tiReturDate || '',
    tiReturQty: Number(ic.tiReturQty) || Number(linkedSo?.tiReturQty) || 0,
    updatedAt: ic.updatedAt || linkedSo?.updatedAt || '',
  };
}

function mapItrReportWithOptionalOp(
  rec: ITRReportRecord,
  linkedOp: ITRRecord | undefined,
  rowNo: number,
  sourceKey: 'report' | 'report-gps',
  opKey: 'itr' | 'itr-gps',
  reportLabel: string,
  opLabel: string,
  warehouseCodeLookup: Map<string, string>
): ReportAllRecord {
  const matchedSources: ReportAllSourceKey[] = linkedOp ? [sourceKey, opKey] : [sourceKey];
  const label = linkedOp ? `${reportLabel} + ${opLabel}` : reportLabel;
  const brand = rec.brand || linkedOp?.brand || '';
  const rawFromWh = rec.fromWh || linkedOp?.fromWarehouse || '';
  const toWh = rec.toWh || linkedOp?.toWarehouse || '';
  const resolvedFromWh = rawFromWh
    ? warehouseCodeLookup.get(normKey(rawFromWh)) ?? rawFromWh
    : '';
  const resolvedStoreName = toWh
    ? warehouseCodeLookup.get(normKey(toWh)) ?? ''
    : '';
  const rawDocNumber = rec.itrNumber || linkedOp?.itrNumber || '';
  const docNumber = formatReportAllNumber(rawDocNumber, sourceKey, 'doc');
  const docQty = Number(rec.itrQty) || Number(linkedOp?.itrQty) || 0;
  const toNumber = rec.toNumber || linkedOp?.toNumber || '';
  const formattedToOrDoNumber = '';
  const toQty = Number(rec.toQty) || Number(linkedOp?.tOutQty) || 0;

  return {
    id: `${sourceKey}::${rec.id}`,
    rowNo,
    sourceKey,
    sourceRecordId: rec.id,
    sourceTemplate: label,
    matchedSourceKeys: matchedSources,
    linkedOperationalKey: linkedOp ? opKey : undefined,
    linkedOperationalRecordId: linkedOp?.id,
    prepare: linkedOp?.prepare || '',
    fromWh: resolvedFromWh,
    storeName: resolvedStoreName,
    summaryDocNumber: docNumber,
    summaryDocQty: docQty,
    toOrDoNumber: formattedToOrDoNumber,
    toOrDoQty: toQty,
    dateCopy: linkedOp?.dateCopy || '',
    datePicking: linkedOp?.datePicking || '',
    postingDate: linkedOp?.postingDate || '',
    dateOfUpdate: linkedOp?.dateOfUpdate || '',
    dueDate: linkedOp?.dueDate || '',
    generationTime: linkedOp?.generationTime || '',
    brand,
    reason: rec.reason || linkedOp?.reason || '',
    storeCodeOrToWh: toWh,
    poGps: '',
    poStatus: '',
    poStatusCancel: '',
    poDate: '',
    poQty: 0,
    poRemarks: '',
    docNumber,
    docStatus: rec.itrStatus || linkedOp?.status || '',
    soStatusCancel: '',
    refNumber: '',
    docDate: rec.itrDate || linkedOp?.itrDate || '',
    docQty,
    docRemarks: rec.itrRemarks || linkedOp?.remarks || '',
    doNumber: '',
    doSectionToOrDoNumber: formattedToOrDoNumber,
    doStatus: '',
    doStatusCancel: '',
    doDate: '',
    doQty: 0,
    doRemarks: '',
    grpoGps: '',
    grpoStatus: '',
    grpoStatusCancel: '',
    grpoDate: '',
    grpoQty: 0,
    grpoRemarks: '',
    toNumber,
    iReapToDocNumber: rec.iReapToDocNumber || linkedOp?.iReapToDocNumber || '',
    toStatusCancel: rec.toStatusCancel || linkedOp?.toStatusCancel || '',
    toDate: rec.toDate || linkedOp?.tOutDate || '',
    toQty,
    toRemarks: rec.toRemarks || linkedOp?.toRemarks || '',
    departureTime: linkedOp?.departureTime ?? '',
    kmReadingDeparture: linkedOp?.kmReadingDeparture ?? '',
    placeOfDeparture: linkedOp?.placeOfDeparture ?? '',
    arivelTime: linkedOp?.arivelTime ?? '',
    kmReadingArrival: linkedOp?.kmReadingArrival ?? '',
    placeOfArrival: linkedOp?.placeOfArrival ?? '',
    storeEmpOrPax: linkedOp?.storeEmpOrPax ?? '',
    signature: linkedOp?.signature ?? '',
    drDate: linkedOp?.drDate ?? '',
    dnNumber: linkedOp?.dnNumber ?? '',
    deliveryBrand: linkedOp?.deliveryBrand || brand,
    hsf: linkedOp?.hsf ?? '',
    numOfItems: linkedOp?.numOfItems ?? '',
    numOfPcs: linkedOp?.numOfPcs ?? '',
    amount: linkedOp?.amount ?? '',
    deliverySpacer: linkedOp?.deliverySpacer ?? '',
    awb: linkedOp?.awb ?? '',
    dateDelivery: linkedOp?.dateDelivery ?? '',
    driver: linkedOp?.driver ?? '',
    policeNum: linkedOp?.policeNum ?? '',
    dateReceived: linkedOp?.dateReceived ?? '',
    received: linkedOp?.received ?? '',
    tiNumber: rec.tInNumber || linkedOp?.tInNumber || '',
    iReapTiDocNumber: rec.iReapTInDocNumber || linkedOp?.iReapTInDocNumber || '',
    tInStatusCancel: rec.tInStatusCancel || linkedOp?.tInStatusCancel || '',
    tiDate: rec.tInDate || linkedOp?.tInDate || '',
    tiQty: Number(rec.tInQty) || Number(linkedOp?.tInQty) || 0,
    toReturNumber: '',
    iReapToReturDocNumber: '',
    toReturDate: '',
    toReturQty: 0,
    returReason: '',
    tiReturNumber: '',
    tiReturDate: '',
    tiReturQty: 0,
    updatedAt: rec.updatedAt || linkedOp?.updatedAt || '',
  };
}

function mapSoWholesaleWithOptionalSo(
  ws: SoWholesaleRecord,
  linkedSo: PoReportRecord | undefined,
  rowNo: number,
  sourceKey: 'so-wholesale-yuna' | 'so-wholesale-gps',
  opKey: 'so' | 'so-gps',
  wsLabel: string,
  opLabel: string
): ReportAllRecord {
  const matchedSources: ReportAllSourceKey[] = linkedSo ? [sourceKey, opKey] : [sourceKey];
  const label = linkedSo ? `${wsLabel} + ${opLabel}` : wsLabel;
  const brand = ws.brand || linkedSo?.brand || '';
  const rawDocNumber = ws.soNumber || linkedSo?.soYuna || '';
  const docNumber = formatReportAllNumber(rawDocNumber, sourceKey, 'doc');
  const docQty = Number(ws.soQty) || Number(linkedSo?.soQty) || 0;
  const doNumber = ws.doNumber || linkedSo?.doYuna || '';
  const doQty = Number(ws.doQty) || Number(linkedSo?.doQty) || 0;
  const toNumber = linkedSo?.toNumber || '';
  const toQty = Number(linkedSo?.toQty) || 0;
  const toOrDoNumber = '';
  const toOrDoQty = toQty || doQty;

  return {
    id: `${sourceKey}::${ws.id}`,
    rowNo,
    sourceKey,
    sourceRecordId: ws.id,
    sourceTemplate: label,
    matchedSourceKeys: matchedSources,
    linkedOperationalKey: linkedSo ? opKey : undefined,
    linkedOperationalRecordId: linkedSo?.id,
    prepare: linkedSo?.prepare || '',
    fromWh:
      sourceKey === 'so-wholesale-gps'
        ? 'GPS WHOLESALE'
        : linkedSo && hasOnlRemark(linkedSo.soRemarks)
          ? YUNA_SIA_REGULLAR_WH
          : 'YUNA WHOLESALE',
    storeName: ws.customerName || linkedSo?.storeName || '',
    summaryDocNumber: docNumber,
    summaryDocQty: docQty,
    toOrDoNumber,
    toOrDoQty,
    dateCopy: linkedSo?.dateCopy || '',
    datePicking: linkedSo?.datePicking || '',
    postingDate: linkedSo?.postingDate || '',
    dateOfUpdate: linkedSo?.dateOfUpdate || '',
    dueDate: linkedSo?.dueDate || '',
    generationTime: linkedSo?.generationTime || '',
    brand,
    reason: '',
    storeCodeOrToWh: ws.customerCode || linkedSo?.storeCode || '',
    poGps: linkedSo?.poGps || '',
    poStatus: linkedSo?.poStatus || '',
    poStatusCancel: linkedSo?.poStatusCancel || '',
    poDate: linkedSo?.poDate || '',
    poQty: Number(linkedSo?.poQty) || 0,
    poRemarks: linkedSo?.poRemarks || '',
    docNumber,
    docStatus: ws.soStatus || linkedSo?.soStatus || '',
    soStatusCancel: ws.soStatusCancel || linkedSo?.soStatusCancel || '',
    refNumber: ws.refNumber || '',
    docDate: ws.soDate || linkedSo?.soDate || '',
    docQty,
    docRemarks: ws.remarksSo || linkedSo?.soRemarks || '',
    doNumber,
    doSectionToOrDoNumber: toOrDoNumber,
    doStatus: ws.doStatus || linkedSo?.doStatus || '',
    doStatusCancel: ws.doStatusCancel || linkedSo?.doStatusCancel || '',
    doDate: ws.doDate || linkedSo?.doDate || '',
    doQty,
    doRemarks: ws.remarksDelivery || linkedSo?.doRemarks || '',
    grpoGps: linkedSo?.grpoGps || '',
    grpoStatus: linkedSo?.grpoStatus || '',
    grpoStatusCancel: linkedSo?.grpoStatusCancel || '',
    grpoDate: linkedSo?.grpoDate || '',
    grpoQty: Number(linkedSo?.grpoQty) || 0,
    grpoRemarks: linkedSo?.grpoRemarks || '',
    toNumber,
    iReapToDocNumber: '',
    toStatusCancel: '',
    toDate: linkedSo?.toDate || '',
    toQty,
    toRemarks: '',
    departureTime: linkedSo?.departureTime ?? '',
    kmReadingDeparture: linkedSo?.kmReadingDeparture ?? '',
    placeOfDeparture: linkedSo?.placeOfDeparture ?? '',
    arivelTime: linkedSo?.arivelTime ?? '',
    kmReadingArrival: linkedSo?.kmReadingArrival ?? '',
    placeOfArrival: linkedSo?.placeOfArrival ?? '',
    storeEmpOrPax: linkedSo?.storeEmpOrPax ?? '',
    signature: linkedSo?.signature ?? '',
    drDate: linkedSo?.drDate ?? '',
    dnNumber: linkedSo?.dnNumber ?? '',
    deliveryBrand: linkedSo?.deliveryBrand || brand,
    hsf: linkedSo?.hsf ?? '',
    numOfItems: linkedSo?.numOfItems ?? '',
    numOfPcs: linkedSo?.numOfPcs ?? '',
    amount: linkedSo?.amount ?? '',
    deliverySpacer: linkedSo?.deliverySpacer ?? '',
    awb: linkedSo?.awb ?? '',
    dateDelivery: linkedSo?.dateDelivery ?? '',
    driver: linkedSo?.driver ?? '',
    policeNum: linkedSo?.policeNum ?? '',
    dateReceived: linkedSo?.dateReceived ?? '',
    received: linkedSo?.received ?? '',
    tiNumber: linkedSo?.tiNumber || '',
    iReapTiDocNumber: linkedSo?.iReapTiDocNumber || '',
    tInStatusCancel: '',
    tiDate: linkedSo?.tiDate || '',
    tiQty: Number(linkedSo?.tiQty) || 0,
    toReturNumber: linkedSo?.toReturNumber || '',
    iReapToReturDocNumber: linkedSo?.iReapToReturDocNumber || '',
    toReturDate: linkedSo?.toReturDate || '',
    toReturQty: Number(linkedSo?.toReturQty) || 0,
    returReason: linkedSo?.reason || '',
    tiReturNumber: linkedSo?.tiReturNumber || '',
    tiReturDate: linkedSo?.tiReturDate || '',
    tiReturQty: Number(linkedSo?.tiReturQty) || 0,
    updatedAt: ws.updatedAt || linkedSo?.updatedAt || '',
  };
}

function mapStandaloneItrOp(
  rec: ITRRecord,
  rowNo: number,
  sourceKey: 'itr' | 'itr-gps',
  sourceLabel: string,
  warehouseCodeLookup: Map<string, string>
): ReportAllRecord {
  const base = makeEmptyReportAllRow(
    rowNo,
    sourceKey,
    sourceLabel,
    rec.id,
    rec.updatedAt || '',
    [sourceKey]
  );
  const rawFromWh = rec.fromWarehouse ?? '';
  const toWh = rec.toWarehouse ?? '';
  const resolvedFromWh = rawFromWh
    ? warehouseCodeLookup.get(normKey(rawFromWh)) ?? rawFromWh
    : '';
  const resolvedStoreName = toWh
    ? warehouseCodeLookup.get(normKey(toWh)) ?? ''
    : rec.storeName || '';
  const docNumber = rec.itrNumber ?? '';
  const docQty = Number(rec.itrQty) || 0;
  const toNumber = rec.toNumber ?? '';
  const toQty = Number(rec.tOutQty) || 0;
  return {
    ...base,
    prepare: rec.prepare ?? '',
    fromWh: resolvedFromWh,
    storeName: resolvedStoreName,
    summaryDocNumber: docNumber,
    summaryDocQty: docQty,
    toOrDoNumber: '',
    toOrDoQty: toQty,
    dateCopy: rec.dateCopy ?? '',
    datePicking: rec.datePicking ?? '',
    postingDate: rec.postingDate ?? '',
    dateOfUpdate: rec.dateOfUpdate ?? '',
    dueDate: rec.dueDate ?? '',
    generationTime: rec.generationTime ?? '',
    brand: rec.brand ?? '',
    reason: rec.reason ?? '',
    storeCodeOrToWh: rec.toWarehouse || rec.customerVendorCode || '',
    docNumber,
    docStatus: rec.status ?? '',
    docDate: rec.itrDate || rec.postingDate || '',
    docQty,
    docRemarks: rec.remarks ?? '',
    doSectionToOrDoNumber: '',
    toNumber,
    iReapToDocNumber: rec.iReapToDocNumber ?? '',
    toStatusCancel: rec.toStatusCancel ?? '',
    toDate: rec.tOutDate ?? '',
    toQty,
    toRemarks: rec.toRemarks ?? '',
    ...copyDeliveryFields(rec, rec.brand ?? ''),
    tiNumber: rec.tInNumber ?? '',
    iReapTiDocNumber: rec.iReapTInDocNumber ?? '',
    tInStatusCancel: rec.tInStatusCancel ?? '',
    tiDate: rec.tInDate ?? '',
    tiQty: Number(rec.tInQty) || 0,
  };
}

function mapStandalonePoOp(
  rec: PoReportRecord,
  rowNo: number,
  sourceKey: 'so' | 'so-gps',
  sourceLabel: string,
  warehouseCodeLookup: Map<string, string>
): ReportAllRecord {
  const base = makeEmptyReportAllRow(
    rowNo,
    sourceKey,
    sourceLabel,
    rec.id,
    rec.updatedAt || '',
    [sourceKey]
  );
  const resolvedStoreName = rec.storeCode
    ? warehouseCodeLookup.get(normKey(rec.storeCode)) ?? rec.storeName ?? ''
    : rec.storeName || '';
  const docNumber = rec.soYuna ?? '';
  const docQty = Number(rec.soQty) || 0;
  const doNumber = rec.doYuna ?? '';
  const doQty = Number(rec.doQty) || 0;
  const toNumber = rec.toNumber ?? '';
  const toQty = Number(rec.toQty) || 0;
  const toOrDoNumber = '';
  const toOrDoQty = toQty || doQty;
  return {
    ...base,
    prepare: rec.prepare ?? '',
    fromWh:
      sourceKey === 'so' && hasOnlRemark(rec.soRemarks)
        ? YUNA_SIA_REGULLAR_WH
        : '',
    storeName: resolvedStoreName,
    summaryDocNumber: docNumber,
    summaryDocQty: docQty,
    toOrDoNumber,
    toOrDoQty,
    dateCopy: rec.dateCopy ?? '',
    datePicking: rec.datePicking ?? '',
    postingDate: rec.postingDate ?? '',
    dateOfUpdate: rec.dateOfUpdate ?? '',
    dueDate: rec.dueDate ?? '',
    generationTime: rec.generationTime ?? '',
    brand: rec.brand ?? '',
    storeCodeOrToWh: rec.storeCode || rec.customerVendorCode || '',
    poGps: rec.poGps ?? '',
    poStatus: rec.poStatus ?? '',
    poStatusCancel: rec.poStatusCancel ?? '',
    poDate: rec.poDate ?? '',
    poQty: Number(rec.poQty) || 0,
    poRemarks: rec.poRemarks ?? '',
    docNumber,
    docStatus: rec.soStatus ?? '',
    soStatusCancel: rec.soStatusCancel ?? '',
    docDate: rec.soDate || rec.postingDate || '',
    docQty,
    docRemarks: rec.soRemarks ?? '',
    doNumber,
    doSectionToOrDoNumber: toOrDoNumber,
    doStatus: rec.doStatus ?? '',
    doStatusCancel: rec.doStatusCancel ?? '',
    doDate: rec.doDate ?? '',
    doQty,
    doRemarks: rec.doRemarks ?? '',
    grpoGps: rec.grpoGps ?? '',
    grpoStatus: rec.grpoStatus ?? '',
    grpoStatusCancel: rec.grpoStatusCancel ?? '',
    grpoDate: rec.grpoDate ?? '',
    grpoQty: Number(rec.grpoQty) || 0,
    grpoRemarks: rec.grpoRemarks ?? '',
    toNumber,
    toDate: rec.toDate ?? '',
    toQty,
    ...copyDeliveryFields(rec, rec.brand ?? ''),
    tiNumber: rec.tiNumber ?? '',
    iReapTiDocNumber: rec.iReapTiDocNumber ?? '',
    tiDate: rec.tiDate ?? '',
    tiQty: Number(rec.tiQty) || 0,
    toReturNumber: rec.toReturNumber ?? '',
    iReapToReturDocNumber: rec.iReapToReturDocNumber ?? '',
    toReturDate: rec.toReturDate ?? '',
    toReturQty: Number(rec.toReturQty) || 0,
    returReason: rec.reason ?? '',
    tiReturNumber: rec.tiReturNumber ?? '',
    tiReturDate: rec.tiReturDate ?? '',
    tiReturQty: Number(rec.tiReturQty) || 0,
  };
}

// Per-section memoized cache so editing 1 table (e.g. ITR GPS or SO) never rebuilds unchanged 30,000+ row sections
interface SectionCacheEntry<TDep1, TDep2, TDep3> {
  d1: TDep1;
  d2: TDep2;
  d3: TDep3;
  rows: ReportAllRecord[];
  consumedIds: Set<string>;
}

let cachedIntercompanySection: SectionCacheEntry<
  PoReportRecord[],
  PoReportRecord[],
  AppStatePayload['stores']
> | null = null;
let cachedItrYunaSection: SectionCacheEntry<
  ITRReportRecord[],
  ITRRecord[],
  AppStatePayload['stores']
> | null = null;
let cachedItrGpsSection: SectionCacheEntry<
  ITRReportRecord[],
  ITRRecord[],
  AppStatePayload['stores']
> | null = null;
let cachedSoWsYunaSection: SectionCacheEntry<
  SoWholesaleRecord[],
  PoReportRecord[],
  null
> | null = null;
let cachedSoWsGpsSection: SectionCacheEntry<
  SoWholesaleRecord[],
  PoReportRecord[],
  null
> | null = null;

function getIntercompanySection(
  icList: PoReportRecord[],
  soList: PoReportRecord[],
  stores: AppStatePayload['stores']
) {
  if (
    cachedIntercompanySection &&
    cachedIntercompanySection.d1 === icList &&
    cachedIntercompanySection.d2 === soList &&
    cachedIntercompanySection.d3 === stores
  ) {
    return cachedIntercompanySection;
  }
  const soYunaIdx = indexPoOperational(soList);
  const warehouseCodeLookup = getWarehouseCodeLookup(stores);
  const consumedIds = new Set<string>();
  const rows: ReportAllRecord[] = [];
  for (let i = 0; i < icList.length; i += 1) {
    const ic = icList[i];
    if (!isNonEmptyPo(ic)) continue;
    const linkedSo =
      (ic.soYuna && soYunaIdx.bySoNo.get(normKey(ic.soYuna))) ||
      (ic.toNumber && soYunaIdx.byToNo.get(normKey(ic.toNumber))) ||
      (ic.poGps && soYunaIdx.byPoGps.get(normKey(ic.poGps))) ||
      undefined;
    if (linkedSo) consumedIds.add(linkedSo.id);
    rows.push(mapIntercompanyWithOptionalSo(ic, linkedSo, rows.length + 1, warehouseCodeLookup));
  }
  cachedIntercompanySection = { d1: icList, d2: soList, d3: stores, rows, consumedIds };
  return cachedIntercompanySection;
}

function getItrReportSection(
  isGps: boolean,
  repList: ITRReportRecord[],
  opList: ITRRecord[],
  stores: AppStatePayload['stores']
) {
  const existing = isGps ? cachedItrGpsSection : cachedItrYunaSection;
  if (existing && existing.d1 === repList && existing.d2 === opList && existing.d3 === stores) {
    return existing;
  }
  const opIdx = indexItrOperational(opList);
  const warehouseCodeLookup = getWarehouseCodeLookup(stores);
  const consumedIds = new Set<string>();
  const rows: ReportAllRecord[] = [];
  const sourceKey = isGps ? 'report-gps' : 'report';
  const opKey = isGps ? 'itr-gps' : 'itr';
  const repLabel = isGps ? 'ITR - TOut - TIn Report GPS' : 'ITR - TOut - TIn Report YUNA';
  const opLabel = isGps ? 'ITR GPS' : 'ITR YUNA';
  for (let i = 0; i < repList.length; i += 1) {
    const rep = repList[i];
    if (!isNonEmptyItrReport(rep)) continue;
    const linkedOp =
      (rep.itrNumber && opIdx.byItrNo.get(normKey(rep.itrNumber))) ||
      (rep.toNumber && opIdx.byToNo.get(normKey(rep.toNumber))) ||
      undefined;
    if (linkedOp) consumedIds.add(linkedOp.id);
    rows.push(
      mapItrReportWithOptionalOp(
        rep,
        linkedOp,
        rows.length + 1,
        sourceKey,
        opKey,
        repLabel,
        opLabel,
        warehouseCodeLookup
      )
    );
  }
  const entry = { d1: repList, d2: opList, d3: stores, rows, consumedIds };
  if (isGps) cachedItrGpsSection = entry;
  else cachedItrYunaSection = entry;
  return entry;
}

function getSoWholesaleSection(
  isGps: boolean,
  wsList: SoWholesaleRecord[],
  soList: PoReportRecord[]
) {
  const existing = isGps ? cachedSoWsGpsSection : cachedSoWsYunaSection;
  if (existing && existing.d1 === wsList && existing.d2 === soList) {
    return existing;
  }
  const soIdx = indexPoOperational(soList);
  const consumedIds = new Set<string>();
  const rows: ReportAllRecord[] = [];
  const sourceKey = isGps ? 'so-wholesale-gps' : 'so-wholesale-yuna';
  const opKey = isGps ? 'so-gps' : 'so';
  const wsLabel = isGps ? 'SO WHOLESALE GPS' : 'SO WHOLESALE YUNA';
  const opLabel = isGps ? 'SO GPS' : 'SO YUNA';
  for (let i = 0; i < wsList.length; i += 1) {
    const ws = wsList[i];
    if (!isNonEmptySoWholesale(ws)) continue;
    const linkedSo = isGps
      ? (ws.soNumber && soIdx.bySoNo.get(normKey(ws.soNumber))) ||
        (ws.doNumber && soIdx.byDoNo.get(normKey(ws.doNumber))) ||
        (ws.refNumber && soIdx.byPoGps.get(normKey(ws.refNumber))) ||
        undefined
      : (ws.soNumber && soIdx.bySoNo.get(normKey(ws.soNumber))) || undefined;
    if (linkedSo) consumedIds.add(linkedSo.id);
    rows.push(
      mapSoWholesaleWithOptionalSo(ws, linkedSo, rows.length + 1, sourceKey, opKey, wsLabel, opLabel)
    );
  }
  const entry = { d1: wsList, d2: soList, d3: null, rows, consumedIds };
  if (isGps) cachedSoWsGpsSection = entry;
  else cachedSoWsYunaSection = entry;
  return entry;
}

function makeDuplicateGroupKey(row: ReportAllRecord): string {
  const doc = normKey(row.summaryDocNumber || row.docNumber);
  if (!doc) return '';
  return `${row.sourceKey}::${doc}`;
}

function createRemainderRow(templateRow: ReportAllRecord, remainingQty: number, rowNo: number): ReportAllRecord {
  return {
    ...templateRow,
    id: `${templateRow.id}::sisa-qty`,
    rowNo,
    isRemainderRow: true,
    summaryDocQty: remainingQty,
    docQty: remainingQty,
    toOrDoNumber: '',
    toOrDoQty: 0,
    doNumber: '',
    doSectionToOrDoNumber: '',
    doStatus: '',
    doStatusCancel: '',
    doDate: '',
    doQty: 0,
    doRemarks: '',
    grpoGps: '',
    grpoStatus: '',
    grpoStatusCancel: '',
    grpoDate: '',
    grpoQty: 0,
    grpoRemarks: '',
    toNumber: '',
    iReapToDocNumber: '',
    toStatusCancel: '',
    toDate: '',
    toQty: 0,
    toRemarks: '',
    ...EMPTY_DELIVERY,
    deliveryBrand: templateRow.brand,
    tiNumber: '',
    iReapTiDocNumber: '',
    tInStatusCancel: '',
    tiDate: '',
    tiQty: 0,
    toReturNumber: '',
    iReapToReturDocNumber: '',
    toReturDate: '',
    toReturQty: 0,
    returReason: '',
    tiReturNumber: '',
    tiReturDate: '',
    tiReturQty: 0,
  };
}

/**
 * Reconciles duplicate values in `SO YUNA / ITR Number / SO Number / SO GPS` within Report All:
 * - For any document number appearing 2+ times within a source template:
 *   1. Each duplicate row's `SO Qty / ITR Qty` (`summaryDocQty` & `docQty`) is aligned to its `TO Qty / DO Qty` (`toOrDoQty`).
 *   2. If the original document Qty exceeds the total `TO Qty / DO Qty` across the group (`remainingQty > 0`),
 *      an extra remainder row is automatically inserted immediately below with `SO Qty / ITR Qty = remainingQty`
 *      and blank `TO Number / DO Number` & `TO Qty / DO Qty`.
 */
export function reconcileDuplicateDocRows(rows: ReportAllRecord[]): ReportAllRecord[] {
  const len = rows.length;
  if (len <= 1) return rows;

  const groupStats = new Map<
    string,
    { count: number; maxOrderQty: number; sumDeliveredQty: number; lastIdx: number }
  >();
  let hasAnyDuplicate = false;

  for (let i = 0; i < len; i += 1) {
    const r = rows[i];
    const gKey = makeDuplicateGroupKey(r);
    if (!gKey) continue;
    const orderQty = Number(r.summaryDocQty) || 0;
    const deliveredQty = Number(r.toOrDoQty) || 0;
    const existing = groupStats.get(gKey);
    if (existing) {
      existing.count += 1;
      if (orderQty > existing.maxOrderQty) existing.maxOrderQty = orderQty;
      existing.sumDeliveredQty += deliveredQty;
      existing.lastIdx = i;
      hasAnyDuplicate = true;
    } else {
      groupStats.set(gKey, {
        count: 1,
        maxOrderQty: orderQty,
        sumDeliveredQty: deliveredQty,
        lastIdx: i,
      });
    }
  }

  if (!hasAnyDuplicate) return rows;

  const result: ReportAllRecord[] = [];
  let rowNo = 1;

  for (let i = 0; i < len; i += 1) {
    const r = rows[i];
    const gKey = makeDuplicateGroupKey(r);
    const stats = gKey ? groupStats.get(gKey) : undefined;

    if (!stats || stats.count < 2) {
      result.push(r.rowNo === rowNo ? r : { ...r, rowNo });
      rowNo += 1;
      continue;
    }

    const alignedQty = Number(r.toOrDoQty) || 0;
    result.push({
      ...r,
      rowNo,
      summaryDocQty: alignedQty,
      docQty: alignedQty,
    });
    rowNo += 1;

    if (i === stats.lastIdx) {
      const remainingQty = Math.round((stats.maxOrderQty - stats.sumDeliveredQty) * 100) / 100;
      if (remainingQty > 0.0001) {
        result.push(createRemainderRow(r, remainingQty, rowNo));
        rowNo += 1;
      }
    }
  }

  return result;
}

/**
 * Builds the live-linked Report All dataset from all 9 source templates:
 * 1. Intercompany Report (SO YUNA -> docNumber), merged with matching SO YUNA operational data
 * 2. ITR - TOut - TIn Report YUNA (ITR Number -> docNumber), merged with matching ITR YUNA operational data
 * 3. ITR - TOut - TIn Report GPS (ITR Number -> docNumber), merged with matching ITR GPS operational data
 * 4. SO WHOLESALE YUNA (SO Number -> docNumber), merged with matching SO YUNA operational data
 * 5. SO WHOLESALE GPS (SO Number -> docNumber), merged with matching SO GPS operational data
 * 6. Any remaining non-empty operational rows from ITR YUNA, ITR GPS, SO YUNA, SO GPS not yet present in the 5 reports
 */
let cachedBuildDeps: {
  sourceKey: string;
  stores: AppStatePayload['stores'];
  ic: AppStatePayload['intercompanyReportRecords'];
  rep: AppStatePayload['itrReportRecords'];
  repGps: AppStatePayload['itrReportGpsRecords'];
  wsYuna: AppStatePayload['soWholesaleYunaRecords'];
  wsGps: AppStatePayload['soWholesaleGpsRecords'];
  itr: AppStatePayload['itrRecords'];
  itrGps: AppStatePayload['itrGpsRecords'];
  so: AppStatePayload['soReportRecords'];
  soGps: AppStatePayload['soGpsReportRecords'];
  rows: ReportAllRecord[];
} | null = null;

function reportAllSourceCacheKey(selectedSources?: Set<ReportAllSourceKey>): string {
  if (!selectedSources || selectedSources.size === 0) return '*';
  return Array.from(selectedSources).sort().join('|');
}

export function buildReportAllRows(
  state: AppStatePayload,
  selectedSources?: Set<ReportAllSourceKey>
): ReportAllRecord[] {
  const stores = state.stores ?? [];
  const sourceKey = reportAllSourceCacheKey(selectedSources);
  const icArr = state.intercompanyReportRecords ?? [];
  const repArr = state.itrReportRecords ?? [];
  const repGpsArr = state.itrReportGpsRecords ?? [];
  const wsYunaArr = state.soWholesaleYunaRecords ?? [];
  const wsGpsArr = state.soWholesaleGpsRecords ?? [];
  const itrArr = state.itrRecords ?? [];
  const itrGpsArr = state.itrGpsRecords ?? [];
  const soArr = state.soReportRecords ?? [];
  const soGpsArr = state.soGpsReportRecords ?? [];

  if (
    cachedBuildDeps &&
    cachedBuildDeps.sourceKey === sourceKey &&
    cachedBuildDeps.stores === stores &&
    cachedBuildDeps.ic === icArr &&
    cachedBuildDeps.rep === repArr &&
    cachedBuildDeps.repGps === repGpsArr &&
    cachedBuildDeps.wsYuna === wsYunaArr &&
    cachedBuildDeps.wsGps === wsGpsArr &&
    cachedBuildDeps.itr === itrArr &&
    cachedBuildDeps.itrGps === itrGpsArr &&
    cachedBuildDeps.so === soArr &&
    cachedBuildDeps.soGps === soGpsArr
  ) {
    return cachedBuildDeps.rows;
  }

  const warehouseCodeLookup = getWarehouseCodeLookup(stores);

  const icSec = getIntercompanySection(
    state.intercompanyReportRecords ?? [],
    state.soReportRecords ?? [],
    stores
  );
  const repYunaSec = getItrReportSection(
    false,
    state.itrReportRecords ?? [],
    state.itrRecords ?? [],
    stores
  );
  const repGpsSec = getItrReportSection(
    true,
    state.itrReportGpsRecords ?? [],
    state.itrGpsRecords ?? [],
    stores
  );
  const wsYunaSec = getSoWholesaleSection(
    false,
    state.soWholesaleYunaRecords ?? [],
    state.soReportRecords ?? []
  );
  const wsGpsSec = getSoWholesaleSection(
    true,
    state.soWholesaleGpsRecords ?? [],
    state.soGpsReportRecords ?? []
  );

  const filterAll = !selectedSources || selectedSources.size >= REPORT_ALL_SOURCES.length;
  const matchesRow = (r: ReportAllRecord): boolean => {
    if (filterAll) return true;
    const sources = r.matchedSourceKeys;
    for (let i = 0; i < sources.length; i += 1) {
      if (selectedSources!.has(sources[i])) return true;
    }
    return false;
  };

  const rows: ReportAllRecord[] = [];
  let rowNo = 1;

  const appendSection = (secRows: ReportAllRecord[]) => {
    for (let i = 0; i < secRows.length; i += 1) {
      const r = secRows[i];
      if (!matchesRow(r)) continue;
      if (r.rowNo === rowNo) {
        rows.push(r);
      } else {
        rows.push({ ...r, rowNo });
      }
      rowNo += 1;
    }
  };

  appendSection(icSec.rows);
  appendSection(repYunaSec.rows);
  appendSection(repGpsSec.rows);
  appendSection(wsYunaSec.rows);
  appendSection(wsGpsSec.rows);

  if (filterAll || selectedSources!.has('itr')) {
    const list = state.itrRecords ?? [];
    for (let i = 0; i < list.length; i += 1) {
      const rec = list[i];
      if (repYunaSec.consumedIds.has(rec.id) || !isNonEmptyItr(rec)) continue;
      rows.push(mapStandaloneItrOp(rec, rowNo++, 'itr', 'ITR YUNA', warehouseCodeLookup));
    }
  }
  if (filterAll || selectedSources!.has('itr-gps')) {
    const list = state.itrGpsRecords ?? [];
    for (let i = 0; i < list.length; i += 1) {
      const rec = list[i];
      if (repGpsSec.consumedIds.has(rec.id) || !isNonEmptyItr(rec)) continue;
      rows.push(mapStandaloneItrOp(rec, rowNo++, 'itr-gps', 'ITR GPS', warehouseCodeLookup));
    }
  }
  if (filterAll || selectedSources!.has('so')) {
    const list = state.soReportRecords ?? [];
    for (let i = 0; i < list.length; i += 1) {
      const rec = list[i];
      if (
        icSec.consumedIds.has(rec.id) ||
        wsYunaSec.consumedIds.has(rec.id) ||
        !isNonEmptyPo(rec)
      ) {
        continue;
      }
      rows.push(mapStandalonePoOp(rec, rowNo++, 'so', 'SO YUNA', warehouseCodeLookup));
    }
  }
  if (filterAll || selectedSources!.has('so-gps')) {
    const list = state.soGpsReportRecords ?? [];
    for (let i = 0; i < list.length; i += 1) {
      const rec = list[i];
      if (wsGpsSec.consumedIds.has(rec.id) || !isNonEmptyPo(rec)) continue;
      rows.push(mapStandalonePoOp(rec, rowNo++, 'so-gps', 'SO GPS', warehouseCodeLookup));
    }
  }

  const builtRows = reconcileDuplicateDocRows(rows).map(formatReportAllRowNumbers);
  cachedBuildDeps = {
    sourceKey,
    stores,
    ic: icArr,
    rep: repArr,
    repGps: repGpsArr,
    wsYuna: wsYunaArr,
    wsGps: wsGpsArr,
    itr: itrArr,
    itrGps: itrGpsArr,
    so: soArr,
    soGps: soGpsArr,
    rows: builtRows,
  };
  return builtRows;
}

// Memoized fast count cache keyed by exact table array references (avoids recounting 50k rows on unrelated state updates)
let cachedCountDeps: {
  ic: PoReportRecord[];
  rep: ITRReportRecord[];
  repGps: ITRReportRecord[];
  wsYuna: SoWholesaleRecord[];
  wsGps: SoWholesaleRecord[];
  itr: ITRRecord[];
  itrGps: ITRRecord[];
  so: PoReportRecord[];
  soGps: PoReportRecord[];
  count: number;
  openCount: number;
} | null = null;

export function isReportAllOpenStatus(status: string | undefined | null): boolean {
  return String(status ?? '').trim().toLowerCase() === 'open';
}

export function filterReportAllOpenRows(rows: ReportAllRecord[]): ReportAllRecord[] {
  const openRows: ReportAllRecord[] = [];
  for (let i = 0; i < rows.length; i += 1) {
    if (isReportAllOpenStatus(rows[i].docStatus)) openRows.push(rows[i]);
  }
  return openRows;
}

/**
 * Lightweight count matching buildReportAllRows(state).length without allocating 79-field row objects.
 */
export function countReportAllRows(state: AppStatePayload): number {
  return computeReportAllCounts(state).count;
}

export function countReportAllOpenRows(state: AppStatePayload): number {
  return computeReportAllCounts(state).openCount;
}

/** Report All stays empty and unlinked until a new fill command is defined. */
export const REPORT_ALL_LIVE_LINK_ENABLED = false;

export function getDisplayedReportAllRows(
  state: AppStatePayload,
  selectedSources?: Set<ReportAllSourceKey>
): ReportAllRecord[] {
  if (!REPORT_ALL_LIVE_LINK_ENABLED) return [];
  return applyReportAllDisplayResolution(buildReportAllRows(state, selectedSources));
}

export function countDisplayedReportAllRows(state: AppStatePayload): number {
  return countManualLookupReportAllRows(state, loadManualReportAllLookups(), false);
}

export function countDisplayedReportAllOpenRows(state: AppStatePayload): number {
  return countManualLookupReportAllRows(state, loadManualReportAllLookups(), true);
}

function computeReportAllCounts(state: AppStatePayload): { count: number; openCount: number } {
  const icArr = state.intercompanyReportRecords ?? [];
  const repArr = state.itrReportRecords ?? [];
  const repGpsArr = state.itrReportGpsRecords ?? [];
  const wsYunaArr = state.soWholesaleYunaRecords ?? [];
  const wsGpsArr = state.soWholesaleGpsRecords ?? [];
  const itrArr = state.itrRecords ?? [];
  const itrGpsArr = state.itrGpsRecords ?? [];
  const soArr = state.soReportRecords ?? [];
  const soGpsArr = state.soGpsReportRecords ?? [];

  if (
    cachedCountDeps &&
    cachedCountDeps.ic === icArr &&
    cachedCountDeps.rep === repArr &&
    cachedCountDeps.repGps === repGpsArr &&
    cachedCountDeps.wsYuna === wsYunaArr &&
    cachedCountDeps.wsGps === wsGpsArr &&
    cachedCountDeps.itr === itrArr &&
    cachedCountDeps.itrGps === itrGpsArr &&
    cachedCountDeps.so === soArr &&
    cachedCountDeps.soGps === soGpsArr
  ) {
    return { count: cachedCountDeps.count, openCount: cachedCountDeps.openCount };
  }

  const itrYunaIdx = indexItrOperational(itrArr);
  const itrGpsIdx = indexItrOperational(itrGpsArr);
  const soYunaIdx = indexPoOperational(soArr);
  const soGpsIdx = indexPoOperational(soGpsArr);

  const consumedItrIds = new Set<string>();
  const consumedItrGpsIds = new Set<string>();
  const consumedSoIds = new Set<string>();
  const consumedSoGpsIds = new Set<string>();

  const dupStats = new Map<
    string,
    { count: number; maxOrderQty: number; sumDeliveredQty: number; lastOpen: boolean }
  >();
  const trackRow = (
    sourceKey: string,
    docNo: string | undefined,
    orderQty: number,
    deliveredQty: number,
    status: string | undefined
  ) => {
    const doc = normKey(docNo);
    if (!doc) return;
    const gKey = `${sourceKey}::${doc}`;
    const existing = dupStats.get(gKey);
    const lastOpen = isReportAllOpenStatus(status);
    if (existing) {
      existing.count += 1;
      if (orderQty > existing.maxOrderQty) existing.maxOrderQty = orderQty;
      existing.sumDeliveredQty += deliveredQty;
      existing.lastOpen = lastOpen;
    } else {
      dupStats.set(gKey, { count: 1, maxOrderQty: orderQty, sumDeliveredQty: deliveredQty, lastOpen });
    }
  };

  let count = 0;
  let openCount = 0;
  const addRow = (status: string | undefined) => {
    count += 1;
    if (isReportAllOpenStatus(status)) openCount += 1;
  };

  for (let i = 0; i < icArr.length; i += 1) {
    const ic = icArr[i];
    if (!isNonEmptyPo(ic)) continue;
    const linkedSo =
      (ic.soYuna && soYunaIdx.bySoNo.get(normKey(ic.soYuna))) ||
      (ic.toNumber && soYunaIdx.byToNo.get(normKey(ic.toNumber))) ||
      (ic.poGps && soYunaIdx.byPoGps.get(normKey(ic.poGps))) ||
      undefined;
    if (linkedSo) consumedSoIds.add(linkedSo.id);
    const status = ic.soStatus || linkedSo?.soStatus || '';
    trackRow(
      'intercompany',
      ic.soYuna || linkedSo?.soYuna,
      Number(ic.soQty) || Number(linkedSo?.soQty) || 0,
      Number(ic.toQty) || Number(linkedSo?.toQty) || Number(ic.doQty) || Number(linkedSo?.doQty) || 0,
      status
    );
    addRow(status);
  }

  for (let i = 0; i < repArr.length; i += 1) {
    const rep = repArr[i];
    if (!isNonEmptyItrReport(rep)) continue;
    const linkedOp =
      (rep.itrNumber && itrYunaIdx.byItrNo.get(normKey(rep.itrNumber))) ||
      (rep.toNumber && itrYunaIdx.byToNo.get(normKey(rep.toNumber))) ||
      undefined;
    if (linkedOp) consumedItrIds.add(linkedOp.id);
    const status = rep.itrStatus || linkedOp?.status || '';
    trackRow(
      'report',
      rep.itrNumber || linkedOp?.itrNumber,
      Number(rep.itrQty) || Number(linkedOp?.itrQty) || 0,
      Number(rep.toQty) || Number(linkedOp?.tOutQty) || 0,
      status
    );
    addRow(status);
  }

  for (let i = 0; i < repGpsArr.length; i += 1) {
    const rep = repGpsArr[i];
    if (!isNonEmptyItrReport(rep)) continue;
    const linkedOp =
      (rep.itrNumber && itrGpsIdx.byItrNo.get(normKey(rep.itrNumber))) ||
      (rep.toNumber && itrGpsIdx.byToNo.get(normKey(rep.toNumber))) ||
      undefined;
    if (linkedOp) consumedItrGpsIds.add(linkedOp.id);
    const status = rep.itrStatus || linkedOp?.status || '';
    trackRow(
      'report-gps',
      rep.itrNumber || linkedOp?.itrNumber,
      Number(rep.itrQty) || Number(linkedOp?.itrQty) || 0,
      Number(rep.toQty) || Number(linkedOp?.tOutQty) || 0,
      status
    );
    addRow(status);
  }

  for (let i = 0; i < wsYunaArr.length; i += 1) {
    const ws = wsYunaArr[i];
    if (!isNonEmptySoWholesale(ws)) continue;
    const linkedSo = (ws.soNumber && soYunaIdx.bySoNo.get(normKey(ws.soNumber))) || undefined;
    if (linkedSo) consumedSoIds.add(linkedSo.id);
    const status = ws.soStatus || linkedSo?.soStatus || '';
    trackRow(
      'so-wholesale-yuna',
      ws.soNumber || linkedSo?.soYuna,
      Number(ws.soQty) || Number(linkedSo?.soQty) || 0,
      Number(linkedSo?.toQty) || Number(ws.doQty) || Number(linkedSo?.doQty) || 0,
      status
    );
    addRow(status);
  }

  for (let i = 0; i < wsGpsArr.length; i += 1) {
    const ws = wsGpsArr[i];
    if (!isNonEmptySoWholesale(ws)) continue;
    const linkedSo =
      (ws.soNumber && soGpsIdx.bySoNo.get(normKey(ws.soNumber))) ||
      (ws.doNumber && soGpsIdx.byDoNo.get(normKey(ws.doNumber))) ||
      (ws.refNumber && soGpsIdx.byPoGps.get(normKey(ws.refNumber))) ||
      undefined;
    if (linkedSo) consumedSoGpsIds.add(linkedSo.id);
    const status = ws.soStatus || linkedSo?.soStatus || '';
    trackRow(
      'so-wholesale-gps',
      ws.soNumber || linkedSo?.soYuna,
      Number(ws.soQty) || Number(linkedSo?.soQty) || 0,
      Number(linkedSo?.toQty) || Number(ws.doQty) || Number(linkedSo?.doQty) || 0,
      status
    );
    addRow(status);
  }

  for (let i = 0; i < itrArr.length; i += 1) {
    const rec = itrArr[i];
    if (!consumedItrIds.has(rec.id) && isNonEmptyItr(rec)) {
      trackRow('itr', rec.itrNumber, Number(rec.itrQty) || 0, Number(rec.tOutQty) || 0, rec.status);
      addRow(rec.status);
    }
  }
  for (let i = 0; i < itrGpsArr.length; i += 1) {
    const rec = itrGpsArr[i];
    if (!consumedItrGpsIds.has(rec.id) && isNonEmptyItr(rec)) {
      trackRow('itr-gps', rec.itrNumber, Number(rec.itrQty) || 0, Number(rec.tOutQty) || 0, rec.status);
      addRow(rec.status);
    }
  }
  for (let i = 0; i < soArr.length; i += 1) {
    const rec = soArr[i];
    if (!consumedSoIds.has(rec.id) && isNonEmptyPo(rec)) {
      trackRow('so', rec.soYuna, Number(rec.soQty) || 0, Number(rec.toQty) || Number(rec.doQty) || 0, rec.soStatus);
      addRow(rec.soStatus);
    }
  }
  for (let i = 0; i < soGpsArr.length; i += 1) {
    const rec = soGpsArr[i];
    if (!consumedSoGpsIds.has(rec.id) && isNonEmptyPo(rec)) {
      trackRow('so-gps', rec.soYuna, Number(rec.soQty) || 0, Number(rec.toQty) || Number(rec.doQty) || 0, rec.soStatus);
      addRow(rec.soStatus);
    }
  }

  for (const s of dupStats.values()) {
    if (s.count >= 2 && Math.round((s.maxOrderQty - s.sumDeliveredQty) * 100) / 100 > 0.0001) {
      count += 1;
      if (s.lastOpen) openCount += 1;
    }
  }

  cachedCountDeps = {
    ic: icArr,
    rep: repArr,
    repGps: repGpsArr,
    wsYuna: wsYunaArr,
    wsGps: wsGpsArr,
    itr: itrArr,
    itrGps: itrGpsArr,
    so: soArr,
    soGps: soGpsArr,
    count,
    openCount,
  };

  return { count, openCount };
}

export function parseReportAllRowId(
  rowId: string
): { sourceKey: ReportAllSourceKey; sourceRecordId: string } | null {
  if (rowId.endsWith('::sisa-qty')) return null;
  const sepIdx = rowId.indexOf('::');
  if (sepIdx <= 0) return null;
  const sourceKey = rowId.slice(0, sepIdx) as ReportAllSourceKey;
  const sourceRecordId = rowId.slice(sepIdx + 2);
  if (!sourceRecordId) return null;
  return { sourceKey, sourceRecordId };
}

const NUMERIC_REPORT_ALL_COLS = new Set<keyof ReportAllRecord>([
  'summaryDocQty',
  'toOrDoQty',
  'poQty',
  'docQty',
  'doQty',
  'grpoQty',
  'toQty',
  'tiQty',
  'toReturQty',
  'tiReturQty',
]);

function parseNumericInput(raw: string): number {
  const n = Number.parseFloat(raw.replace(/,/g, '').trim());
  return Number.isFinite(n) ? n : 0;
}

export interface MappedSourceEdit {
  field: string;
  value: string | number;
}

/**
 * Maps an inline cell edit on Report All back to the exact field on a given source template.
 * Returns null if the edited column does not belong to that source template (e.g. PO GPS on ITR).
 */
export function mapReportAllEditToSourcePatch(
  sourceKey: ReportAllSourceKey,
  colKey: keyof ReportAllRecord & string,
  rawValue: string
): MappedSourceEdit | null {
  if (colKey === 'sourceTemplate' || colKey === 'id' || colKey === 'rowNo') return null;

  const normalizedRawValue =
    colKey === 'summaryDocNumber' || colKey === 'docNumber'
      ? stripReportAllNumberAffix(rawValue, sourceKey, 'doc')
      : colKey === 'toOrDoNumber' ||
          colKey === 'doSectionToOrDoNumber' ||
          colKey === 'toNumber' ||
          colKey === 'doNumber' ||
          colKey === 'tiNumber' ||
          colKey === 'toReturNumber' ||
          colKey === 'tiReturNumber' ||
          colKey === 'poGps' ||
          colKey === 'grpoGps'
        ? stripReportAllNumberAffix(rawValue, sourceKey, 'toDo')
        : rawValue;

  const val: string | number = NUMERIC_REPORT_ALL_COLS.has(colKey)
    ? parseNumericInput(normalizedRawValue)
    : normalizedRawValue;

  if (sourceKey === 'itr' || sourceKey === 'itr-gps') {
    if (DELIVERY_FIELD_SET.has(colKey)) return { field: colKey, value: rawValue };
    const map: Partial<Record<keyof ReportAllRecord, keyof ITRRecord>> = {
      prepare: 'prepare',
      fromWh: 'fromWarehouse',
      storeName: 'storeName',
      summaryDocNumber: 'itrNumber',
      summaryDocQty: 'itrQty',
      toOrDoNumber: 'toNumber',
      toOrDoQty: 'tOutQty',
      doSectionToOrDoNumber: 'toNumber',
      dateCopy: 'dateCopy',
      datePicking: 'datePicking',
      postingDate: 'postingDate',
      dateOfUpdate: 'dateOfUpdate',
      dueDate: 'dueDate',
      generationTime: 'generationTime',
      brand: 'brand',
      reason: 'reason',
      storeCodeOrToWh: 'toWarehouse',
      docNumber: 'itrNumber',
      docStatus: 'status',
      docDate: 'itrDate',
      docQty: 'itrQty',
      docRemarks: 'remarks',
      toNumber: 'toNumber',
      iReapToDocNumber: 'iReapToDocNumber',
      toStatusCancel: 'toStatusCancel',
      toDate: 'tOutDate',
      toQty: 'tOutQty',
      toRemarks: 'toRemarks',
      tiNumber: 'tInNumber',
      iReapTiDocNumber: 'iReapTInDocNumber',
      tInStatusCancel: 'tInStatusCancel',
      tiDate: 'tInDate',
      tiQty: 'tInQty',
    };
    const field = map[colKey];
    return field ? { field, value: val } : null;
  }

  if (sourceKey === 'report' || sourceKey === 'report-gps') {
    const map: Partial<Record<keyof ReportAllRecord, keyof ITRReportRecord>> = {
      fromWh: 'fromWh',
      summaryDocNumber: 'itrNumber',
      summaryDocQty: 'itrQty',
      toOrDoNumber: 'toNumber',
      toOrDoQty: 'toQty',
      doSectionToOrDoNumber: 'toNumber',
      brand: 'brand',
      deliveryBrand: 'brand',
      reason: 'reason',
      storeCodeOrToWh: 'toWh',
      docNumber: 'itrNumber',
      docStatus: 'itrStatus',
      docDate: 'itrDate',
      docQty: 'itrQty',
      docRemarks: 'itrRemarks',
      toNumber: 'toNumber',
      iReapToDocNumber: 'iReapToDocNumber',
      toStatusCancel: 'toStatusCancel',
      toDate: 'toDate',
      toQty: 'toQty',
      toRemarks: 'toRemarks',
      tiNumber: 'tInNumber',
      iReapTiDocNumber: 'iReapTInDocNumber',
      tInStatusCancel: 'tInStatusCancel',
      tiDate: 'tInDate',
      tiQty: 'tInQty',
    };
    const field = map[colKey];
    return field ? { field, value: val } : null;
  }

  if (sourceKey === 'so' || sourceKey === 'so-gps' || sourceKey === 'intercompany') {
    if ((sourceKey === 'so' || sourceKey === 'so-gps') && DELIVERY_FIELD_SET.has(colKey)) {
      return { field: colKey, value: rawValue };
    }
    if (sourceKey === 'intercompany' && colKey === 'deliveryBrand') {
      return { field: 'brand', value: rawValue };
    }
    const map: Partial<Record<keyof ReportAllRecord, keyof PoReportRecord>> = {
      ...(sourceKey !== 'intercompany'
        ? {
            prepare: 'prepare',
            storeName: 'storeName',
            dateCopy: 'dateCopy',
            datePicking: 'datePicking',
            postingDate: 'postingDate',
            dateOfUpdate: 'dateOfUpdate',
            dueDate: 'dueDate',
            generationTime: 'generationTime',
          }
        : {}),
      summaryDocNumber: 'soYuna',
      summaryDocQty: 'soQty',
      toOrDoNumber: 'toNumber',
      toOrDoQty: 'toQty',
      doSectionToOrDoNumber: 'toNumber',
      brand: 'brand',
      storeCodeOrToWh: 'storeCode',
      poGps: 'poGps',
      poStatus: 'poStatus',
      poStatusCancel: 'poStatusCancel',
      poDate: 'poDate',
      poQty: 'poQty',
      poRemarks: 'poRemarks',
      docNumber: 'soYuna',
      docStatus: 'soStatus',
      soStatusCancel: 'soStatusCancel',
      docDate: 'soDate',
      docQty: 'soQty',
      docRemarks: 'soRemarks',
      doNumber: 'doYuna',
      doStatus: 'doStatus',
      doStatusCancel: 'doStatusCancel',
      doDate: 'doDate',
      doQty: 'doQty',
      doRemarks: 'doRemarks',
      grpoGps: 'grpoGps',
      grpoStatus: 'grpoStatus',
      grpoStatusCancel: 'grpoStatusCancel',
      grpoDate: 'grpoDate',
      grpoQty: 'grpoQty',
      grpoRemarks: 'grpoRemarks',
      toNumber: 'toNumber',
      toDate: 'toDate',
      toQty: 'toQty',
      tiNumber: 'tiNumber',
      iReapTiDocNumber: 'iReapTiDocNumber',
      tiDate: 'tiDate',
      tiQty: 'tiQty',
      toReturNumber: 'toReturNumber',
      iReapToReturDocNumber: 'iReapToReturDocNumber',
      toReturDate: 'toReturDate',
      toReturQty: 'toReturQty',
      returReason: 'reason',
      tiReturNumber: 'tiReturNumber',
      tiReturDate: 'tiReturDate',
      tiReturQty: 'tiReturQty',
    };
    const field = map[colKey];
    return field ? { field, value: val } : null;
  }

  if (sourceKey === 'so-wholesale-yuna' || sourceKey === 'so-wholesale-gps') {
    const map: Partial<Record<keyof ReportAllRecord, keyof SoWholesaleRecord>> = {
      storeName: 'customerName',
      summaryDocNumber: 'soNumber',
      summaryDocQty: 'soQty',
      toOrDoNumber: 'doNumber',
      toOrDoQty: 'doQty',
      doSectionToOrDoNumber: 'doNumber',
      brand: 'brand',
      deliveryBrand: 'brand',
      storeCodeOrToWh: 'customerCode',
      docNumber: 'soNumber',
      docStatus: 'soStatus',
      soStatusCancel: 'soStatusCancel',
      refNumber: 'refNumber',
      docDate: 'soDate',
      docQty: 'soQty',
      docRemarks: 'remarksSo',
      doNumber: 'doNumber',
      doStatus: 'doStatus',
      doStatusCancel: 'doStatusCancel',
      doDate: 'doDate',
      doQty: 'doQty',
      doRemarks: 'remarksDelivery',
    };
    const field = map[colKey];
    return field ? { field, value: val } : null;
  }

  return null;
}

// ============================================================================
// Report All Latest-First Sorting (Newest Date & Highest Document Number)
// ============================================================================

export type ReportAllSortPreset =
  | 'latest-date-number'
  | 'latest-number'
  | 'latest-date'
  | 'original';

/**
 * Extracts the largest contiguous integer sequence from a document number string
 * (e.g. "261065890" -> 261065890, "ITR-263301309" -> 263301309, "" -> 0).
 * Zero-allocation char-code scan suitable for 77,000+ rows.
 */
function extractMaxNumericToken(raw: string | null | undefined): number {
  if (!raw) return 0;
  let best = 0;
  let cur = 0;
  let inNum = false;
  for (let i = 0; i < raw.length; i += 1) {
    const code = raw.charCodeAt(i);
    if (code >= 48 && code <= 57) {
      cur = cur * 10 + (code - 48);
      inNum = true;
    } else if (inNum) {
      if (cur > best) best = cur;
      cur = 0;
      inNum = false;
    }
  }
  if (inNum && cur > best) best = cur;
  return best;
}

/**
 * Extracts the primary numeric document ID for a Report All row (prioritizing docNumber,
 * then falling back to secondary SAP document numbers if docNumber is blank).
 */
export function extractPrimaryNumericId(row: ReportAllRecord): number {
  const primary = extractMaxNumericToken(row.docNumber);
  if (primary > 0) return primary;

  let best = 0;
  const fallbacks = [
    row.toNumber,
    row.doNumber,
    row.tiNumber,
    row.poGps,
    row.grpoGps,
    row.toReturNumber,
    row.tiReturNumber,
    row.refNumber,
  ];
  for (let i = 0; i < fallbacks.length; i += 1) {
    const val = extractMaxNumericToken(fallbacks[i]);
    if (val > best) best = val;
  }
  return best;
}

/**
 * Extracts the latest activity date key (`YYYYMMDD`) across all date columns on a Report All row.
 * Excludes `dueDate` unless no activity date is populated, so future due dates don't outrank newer updates.
 */
export function extractLatestDateKey(row: ReportAllRecord): number {
  let maxKey = 0;
  let k: number;
  if (row.dateOfUpdate && (k = parseDateToSortKey(row.dateOfUpdate)) > maxKey) maxKey = k;
  if (row.postingDate && (k = parseDateToSortKey(row.postingDate)) > maxKey) maxKey = k;
  if (row.docDate && (k = parseDateToSortKey(row.docDate)) > maxKey) maxKey = k;
  if (row.doDate && (k = parseDateToSortKey(row.doDate)) > maxKey) maxKey = k;
  if (row.toDate && (k = parseDateToSortKey(row.toDate)) > maxKey) maxKey = k;
  if (row.tiDate && (k = parseDateToSortKey(row.tiDate)) > maxKey) maxKey = k;
  if (row.grpoDate && (k = parseDateToSortKey(row.grpoDate)) > maxKey) maxKey = k;
  if (row.poDate && (k = parseDateToSortKey(row.poDate)) > maxKey) maxKey = k;
  if (row.toReturDate && (k = parseDateToSortKey(row.toReturDate)) > maxKey) maxKey = k;
  if (row.tiReturDate && (k = parseDateToSortKey(row.tiReturDate)) > maxKey) maxKey = k;
  if (row.dateCopy && (k = parseDateToSortKey(row.dateCopy)) > maxKey) maxKey = k;
  if (row.datePicking && (k = parseDateToSortKey(row.datePicking)) > maxKey) maxKey = k;
  if (maxKey === 0 && row.dueDate) {
    maxKey = parseDateToSortKey(row.dueDate);
  }
  return maxKey;
}

/**
 * Extracts a sortable integer time key (`HHMMSS`, e.g. "20:08" -> 200800, "13:43:57" -> 134357).
 */
export function extractTimeSortKey(raw: string | null | undefined): number {
  if (!raw) return 0;
  let hh = 0;
  let mm = 0;
  let ss = 0;
  let part = 0;
  let digits = 0;
  for (let i = 0; i < raw.length; i += 1) {
    const code = raw.charCodeAt(i);
    if (code >= 48 && code <= 57) {
      const d = code - 48;
      if (part === 0) hh = hh * 10 + d;
      else if (part === 1) mm = mm * 10 + d;
      else if (part === 2) ss = ss * 10 + d;
      digits += 1;
    } else if (code === 58 || code === 46) {
      part += 1;
      if (part > 2) break;
    }
  }
  if (digits === 0) return 0;
  if (part === 0 && digits >= 4) {
    // Compact SAP time format e.g. "134357" or "91219"
    return hh;
  }
  return hh * 10000 + mm * 100 + ss;
}

let cachedSortedRows: {
  sourceRef: ReportAllRecord[];
  preset: ReportAllSortPreset;
  result: ReportAllRecord[];
} | null = null;

/**
 * Sorts Report All rows so the newest dates and/or highest document numbers appear at the top.
 * Uses a single-pass Schwartzian transform + reference memoization for smooth 77k+ row performance.
 */
export function sortReportAllRows(
  rows: ReportAllRecord[],
  preset: ReportAllSortPreset
): ReportAllRecord[] {
  if (preset === 'original' || rows.length <= 1) {
    return rows;
  }

  if (
    cachedSortedRows &&
    cachedSortedRows.sourceRef === rows &&
    cachedSortedRows.preset === preset
  ) {
    return cachedSortedRows.result;
  }

  const len = rows.length;
  interface SortItem {
    row: ReportAllRecord;
    dateKey: number;
    numKey: number;
    timeKey: number;
    isRemainder: number;
    idx: number;
  }

  const compareCore = (a: SortItem, b: SortItem): number => {
    if (preset === 'latest-number') {
      if (a.numKey !== b.numKey) return b.numKey - a.numKey;
      if (a.dateKey !== b.dateKey) return b.dateKey - a.dateKey;
      if (a.timeKey !== b.timeKey) return b.timeKey - a.timeKey;
      return 0;
    }
    if (preset === 'latest-date') {
      if (a.dateKey !== b.dateKey) return b.dateKey - a.dateKey;
      if (a.timeKey !== b.timeKey) return b.timeKey - a.timeKey;
      if (a.numKey !== b.numKey) return b.numKey - a.numKey;
      return 0;
    }
    // 'latest-date-number': newest date first, then highest document number, then latest time
    if (a.dateKey !== b.dateKey) return b.dateKey - a.dateKey;
    if (a.numKey !== b.numKey) return b.numKey - a.numKey;
    if (a.timeKey !== b.timeKey) return b.timeKey - a.timeKey;
    return 0;
  };

  const indexed = new Array<SortItem>(len);
  let hasRemainder = false;

  for (let i = 0; i < len; i += 1) {
    const row = rows[i];
    if (row.isRemainderRow) hasRemainder = true;
    indexed[i] = {
      row,
      dateKey: extractLatestDateKey(row),
      numKey: extractPrimaryNumericId(row),
      timeKey: extractTimeSortKey(row.generationTime),
      isRemainder: row.isRemainderRow ? 1 : 0,
      idx: i,
    };
  }

  // Keep every auto-added remainder row anchored directly 1 row below the bottom-most duplicate row of its group
  if (hasRemainder) {
    const bottomByGroup = new Map<string, SortItem>();
    for (let i = 0; i < len; i += 1) {
      const item = indexed[i];
      if (item.isRemainder) continue;
      const gKey = makeDuplicateGroupKey(item.row);
      if (!gKey) continue;
      const cur = bottomByGroup.get(gKey);
      if (!cur || compareCore(item, cur) > 0) {
        bottomByGroup.set(gKey, item);
      }
    }
    for (let i = 0; i < len; i += 1) {
      const item = indexed[i];
      if (!item.isRemainder) continue;
      const gKey = makeDuplicateGroupKey(item.row);
      const anchor = gKey ? bottomByGroup.get(gKey) : undefined;
      if (anchor) {
        item.dateKey = anchor.dateKey;
        item.numKey = anchor.numKey;
        item.timeKey = anchor.timeKey;
      }
    }
  }

  indexed.sort((a, b) => {
    const core = compareCore(a, b);
    if (core !== 0) return core;
    if (a.isRemainder !== b.isRemainder) return a.isRemainder - b.isRemainder;
    return b.idx - a.idx;
  });

  const result = new Array<ReportAllRecord>(len);
  for (let i = 0; i < len; i += 1) {
    result[i] = indexed[i].row;
  }

  cachedSortedRows = { sourceRef: rows, preset, result };
  return result;
}

export interface ManualToOrDoOverride {
  toOrDoNumber?: string;
  doSectionToOrDoNumber?: string;
}

const EMPTY_TODO_DEPENDENT_FIELDS: Partial<ReportAllRecord> = {
  toOrDoNumber: '',
  toOrDoQty: 0,
  doSectionToOrDoNumber: '',
  grpoGps: '',
  grpoStatus: '',
  grpoStatusCancel: '',
  grpoDate: '',
  grpoQty: 0,
  grpoRemarks: '',
  toNumber: '',
  iReapToDocNumber: '',
  toStatusCancel: '',
  toDate: '',
  toQty: 0,
  toRemarks: '',
  departureTime: '',
  kmReadingDeparture: '',
  placeOfDeparture: '',
  arivelTime: '',
  kmReadingArrival: '',
  placeOfArrival: '',
  storeEmpOrPax: '',
  signature: '',
  drDate: '',
  dnNumber: '',
  hsf: '',
  numOfItems: '',
  numOfPcs: '',
  amount: '',
  deliverySpacer: '',
  awb: '',
  dateDelivery: '',
  driver: '',
  policeNum: '',
  dateReceived: '',
  received: '',
  tiNumber: '',
  iReapTiDocNumber: '',
  tInStatusCancel: '',
  tiDate: '',
  tiQty: 0,
  toReturNumber: '',
  toReturDate: '',
  toReturQty: 0,
  tiReturNumber: '',
  tiReturDate: '',
  tiReturQty: 0,
};

function pickToDoDependentFields(src: ReportAllRecord): Partial<ReportAllRecord> {
  return {
    toOrDoQty: src.toOrDoQty,
    grpoGps: src.grpoGps,
    grpoStatus: src.grpoStatus,
    grpoStatusCancel: src.grpoStatusCancel,
    grpoDate: src.grpoDate,
    grpoQty: src.grpoQty,
    grpoRemarks: src.grpoRemarks,
    toNumber: src.toNumber,
    iReapToDocNumber: src.iReapToDocNumber,
    toStatusCancel: src.toStatusCancel,
    toDate: src.toDate,
    toQty: src.toQty,
    toRemarks: src.toRemarks,
    departureTime: src.departureTime,
    kmReadingDeparture: src.kmReadingDeparture,
    placeOfDeparture: src.placeOfDeparture,
    arivelTime: src.arivelTime,
    kmReadingArrival: src.kmReadingArrival,
    placeOfArrival: src.placeOfArrival,
    storeEmpOrPax: src.storeEmpOrPax,
    signature: src.signature,
    drDate: src.drDate,
    dnNumber: src.dnNumber,
    hsf: src.hsf,
    numOfItems: src.numOfItems,
    numOfPcs: src.numOfPcs,
    amount: src.amount,
    deliverySpacer: src.deliverySpacer,
    awb: src.awb,
    dateDelivery: src.dateDelivery,
    driver: src.driver,
    policeNum: src.policeNum,
    dateReceived: src.dateReceived,
    received: src.received,
    tiNumber: src.tiNumber,
    iReapTiDocNumber: src.iReapTiDocNumber,
    tInStatusCancel: src.tInStatusCancel,
    tiDate: src.tiDate,
    tiQty: src.tiQty,
    toReturNumber: src.toReturNumber,
    toReturDate: src.toReturDate,
    toReturQty: src.toReturQty,
    tiReturNumber: src.tiReturNumber,
    tiReturDate: src.tiReturDate,
    tiReturQty: src.tiReturQty,
  };
}

function normalizeManualToDoKey(raw: string): string {
  const trimmed = raw.trim();
  if (!trimmed) return '';
  const stripped = trimmed.replace(/^(?:TO|DO)-/i, '').replace(/-(?:G|Y)$/i, '').trim();
  return (stripped || trimmed).toLowerCase();
}

/**
 * Hides TO/DO-dependent columns by default when `TO Number / DO Number` is empty,
 * and populates them automatically from the matching source row once a user manually
 * enters or pastes a `TO Number / DO Number` on that row.
 */
export function applyManualToOrDoResolution(
  baseRows: ReportAllRecord[],
  manualMap: Record<string, ManualToOrDoOverride>
): ReportAllRecord[] {
  const byExact = new Map<string, ReportAllRecord>();
  const byNorm = new Map<string, ReportAllRecord>();

  for (let i = 0; i < baseRows.length; i += 1) {
    const r = baseRows[i];
    if (r.isRemainderRow) continue;
    const candidates = [r.toNumber, r.doNumber];
    for (let c = 0; c < candidates.length; c += 1) {
      const raw = (candidates[c] || '').trim();
      if (!raw) continue;
      const lower = raw.toLowerCase();
      if (!byExact.has(lower)) byExact.set(lower, r);
      const norm = normalizeManualToDoKey(raw);
      if (norm && !byNorm.has(norm)) byNorm.set(norm, r);
    }
  }

  return baseRows.map((row) => {
    const override = manualMap[row.id];
    const manualVal = (
      override?.toOrDoNumber ??
      override?.doSectionToOrDoNumber ??
      ''
    ).trim();

    if (!manualVal) {
      return copyReportAllAutoNumbers(
        {
          ...row,
          ...EMPTY_TODO_DEPENDENT_FIELDS,
        },
        row
      );
    }

    const lower = manualVal.toLowerCase();
    const norm = normalizeManualToDoKey(manualVal);
    const selfMatches =
      (row.toNumber &&
        (row.toNumber.trim().toLowerCase() === lower ||
          normalizeManualToDoKey(row.toNumber) === norm)) ||
      (row.doNumber &&
        (row.doNumber.trim().toLowerCase() === lower ||
          normalizeManualToDoKey(row.doNumber) === norm));

    const matched = selfMatches ? row : byExact.get(lower) ?? (norm ? byNorm.get(norm) : undefined);

    if (matched) {
      return {
        ...row,
        ...pickToDoDependentFields(matched),
        toOrDoNumber: manualVal,
        doSectionToOrDoNumber: manualVal,
      };
    }

    return {
      ...copyReportAllAutoNumbers(
        {
          ...row,
          ...EMPTY_TODO_DEPENDENT_FIELDS,
        },
        row
      ),
      toOrDoNumber: manualVal,
      doSectionToOrDoNumber: manualVal,
    };
  });
}

export const REPORT_ALL_MANUAL_SUMMARY_DOC_STORAGE_KEY = 'report_all_manual_summary_doc_v1';
export const REPORT_ALL_MANUAL_TODO_STORAGE_KEY = 'report_all_manual_todo_number_v1';

export type ManualSummaryDocMap = Record<string, string>;

const REMAINDER_ROW_SUFFIX = '::sisa-qty';

export function manualSummaryDocValueForRow(
  row: Pick<ReportAllRecord, 'id' | 'isRemainderRow'>,
  manualMap: ManualSummaryDocMap
): string {
  const direct = (manualMap[row.id] ?? '').trim();
  if (direct) return direct;
  if (row.isRemainderRow && row.id.endsWith(REMAINDER_ROW_SUFFIX)) {
    return (manualMap[row.id.slice(0, -REMAINDER_ROW_SUFFIX.length)] ?? '').trim();
  }
  return '';
}

export function blankReportAllDisplayRow(row: ReportAllRecord): ReportAllRecord {
  return {
    ...makeEmptyReportAllRow(
      row.rowNo,
      row.sourceKey,
      '',
      row.sourceRecordId,
      row.updatedAt || '',
      row.matchedSourceKeys
    ),
    id: row.id,
    linkedOperationalKey: row.linkedOperationalKey,
    linkedOperationalRecordId: row.linkedOperationalRecordId,
    isRemainderRow: row.isRemainderRow,
  };
}

function revealReportAllDisplayRow(
  row: ReportAllRecord,
  matched: ReportAllRecord,
  manualVal: string
): ReportAllRecord {
  const source = row.isRemainderRow ? row : matched;
  return {
    ...source,
    id: row.id,
    rowNo: row.rowNo,
    sourceKey: row.sourceKey,
    sourceRecordId: row.sourceRecordId,
    linkedOperationalKey: row.linkedOperationalKey,
    linkedOperationalRecordId: row.linkedOperationalRecordId,
    matchedSourceKeys: row.matchedSourceKeys,
    isRemainderRow: row.isRemainderRow,
    summaryDocNumber: manualVal,
  };
}

function rowMatchesManualSummaryDoc(row: ReportAllRecord, manualVal: string): boolean {
  const lower = manualVal.toLowerCase();
  const norm = normalizeManualSummaryDocKey(manualVal);
  return Boolean(
    (row.summaryDocNumber &&
      (row.summaryDocNumber.trim().toLowerCase() === lower ||
        normalizeManualSummaryDocKey(row.summaryDocNumber) === norm)) ||
      (row.docNumber &&
        (row.docNumber.trim().toLowerCase() === lower ||
          normalizeManualSummaryDocKey(row.docNumber) === norm))
  );
}

export function normalizeManualSummaryDocKey(raw: string): string {
  const trimmed = raw.trim();
  if (!trimmed) return '';
  const stripped = stripKnownNumberAffixes(trimmed) || trimmed
    .replace(/^(?:ITR|SO)-/i, '')
    .replace(/-(?:YW|GW|In|Y|G)$/i, '')
    .trim();
  return (stripped || trimmed).toLowerCase();
}

export function loadManualSummaryDocMap(): ManualSummaryDocMap {
  if (typeof window === 'undefined' || !window.localStorage) return {};
  try {
    const raw = window.localStorage.getItem(REPORT_ALL_MANUAL_SUMMARY_DOC_STORAGE_KEY);
    if (!raw) return {};
    const parsed = JSON.parse(raw);
    return parsed && typeof parsed === 'object' ? parsed : {};
  } catch {
    return {};
  }
}

export function loadManualToOrDoMap(): Record<string, ManualToOrDoOverride> {
  if (typeof window === 'undefined' || !window.localStorage) return {};
  try {
    const raw = window.localStorage.getItem(REPORT_ALL_MANUAL_TODO_STORAGE_KEY);
    if (!raw) return {};
    const parsed = JSON.parse(raw);
    return parsed && typeof parsed === 'object' ? parsed : {};
  } catch {
    return {};
  }
}

/**
 * Report All shows no template values until
 * `SO YUNA / ITR Number / SO Number / SO GPS` is filled manually.
 * A matching number then reveals that document. Other columns stay blank
 * when the typed number does not match a source row.
 */
export function applyManualSummaryDocResolution(
  baseRows: ReportAllRecord[],
  manualMap: ManualSummaryDocMap
): ReportAllRecord[] {
  const byExact = new Map<string, ReportAllRecord>();
  const byNorm = new Map<string, ReportAllRecord>();

  for (let i = 0; i < baseRows.length; i += 1) {
    const row = baseRows[i];
    if (row.isRemainderRow) continue;
    const candidates = [row.summaryDocNumber, row.docNumber];
    for (let c = 0; c < candidates.length; c += 1) {
      const raw = (candidates[c] || '').trim();
      if (!raw) continue;
      const lower = raw.toLowerCase();
      if (!byExact.has(lower)) byExact.set(lower, row);
      const norm = normalizeManualSummaryDocKey(raw);
      if (norm && !byNorm.has(norm)) byNorm.set(norm, row);
    }
  }

  return baseRows.map((row) => {
    const manualVal = manualSummaryDocValueForRow(row, manualMap);
    const blank = copyReportAllAutoNumbers(blankReportAllDisplayRow(row), row);
    if (!manualVal) return blank;

    const selfMatches = rowMatchesManualSummaryDoc(row, manualVal);
    const lower = manualVal.toLowerCase();
    const norm = normalizeManualSummaryDocKey(manualVal);
    const matched = selfMatches
      ? row
      : byExact.get(lower) ?? (norm ? byNorm.get(norm) : undefined);

    if (!matched) {
      return { ...blank, summaryDocNumber: manualVal };
    }
    if (row.isRemainderRow && !selfMatches) {
      return { ...blank, summaryDocNumber: manualVal };
    }
    return revealReportAllDisplayRow(row, matched, row.summaryDocNumber || manualVal);
  });
}

export function applyReportAllDisplayResolution(
  baseRows: ReportAllRecord[],
  summaryMap: ManualSummaryDocMap = loadManualSummaryDocMap(),
  todoMap: Record<string, ManualToOrDoOverride> = loadManualToOrDoMap()
): ReportAllRecord[] {
  const summaryResolved = applyManualSummaryDocResolution(baseRows, summaryMap);
  const todoResolved = applyManualToOrDoResolution(summaryResolved, todoMap);
  return todoResolved.map((row, index) => {
    const base = baseRows[index];
    if (manualSummaryDocValueForRow(base, summaryMap)) return row;
    return copyReportAllAutoNumbers(blankReportAllDisplayRow(base), base);
  });
}

export const REPORT_ALL_MANUAL_LOOKUP_STORAGE_KEY = 'report_all_manual_lookup_v1';
export const REPORT_ALL_MANUAL_LOOKUP_EVENT = 'report-all-manual-lookup-changed';

export interface ReportAllManualLookup {
  id: string;
  number: string;
}

export function createManualReportAllLookupId(): string {
  return `manual::${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 8)}`;
}

export function ensureManualReportAllLookups(
  lookups: ReportAllManualLookup[]
): ReportAllManualLookup[] {
  const next = lookups
    .filter((item) => item && typeof item.id === 'string')
    .map((item) => ({ id: item.id, number: String(item.number ?? '') }));
  if (next.length === 0 || next[next.length - 1].number.trim()) {
    next.push({ id: createManualReportAllLookupId(), number: '' });
  }
  return next;
}

export function loadManualReportAllLookups(): ReportAllManualLookup[] {
  if (typeof window === 'undefined' || !window.localStorage) {
    return ensureManualReportAllLookups([]);
  }
  try {
    const raw = window.localStorage.getItem(REPORT_ALL_MANUAL_LOOKUP_STORAGE_KEY);
    if (!raw) return ensureManualReportAllLookups([]);
    const parsed = JSON.parse(raw);
    return ensureManualReportAllLookups(Array.isArray(parsed) ? parsed : []);
  } catch {
    return ensureManualReportAllLookups([]);
  }
}

export function saveManualReportAllLookups(lookups: ReportAllManualLookup[]): ReportAllManualLookup[] {
  const next = ensureManualReportAllLookups(lookups);
  if (typeof window !== 'undefined' && window.localStorage) {
    try {
      window.localStorage.setItem(REPORT_ALL_MANUAL_LOOKUP_STORAGE_KEY, JSON.stringify(next));
      window.dispatchEvent(new Event(REPORT_ALL_MANUAL_LOOKUP_EVENT));
    } catch {
      // Ignore storage quota / restricted iframe errors
    }
  }
  return next;
}

export function createManualReportAllEntryRow(
  lookup: ReportAllManualLookup,
  rowNo: number
): ReportAllRecord {
  const typed = lookup.number.trim();
  return {
    ...makeEmptyReportAllRow(rowNo, 'report', '', lookup.id, '', []),
    id: lookup.id,
    sourceRecordId: lookup.id,
    summaryDocNumber: typed,
    docNumber: typed,
  };
}

function sourceRowMatchesLookup(row: ReportAllRecord, typed: string): boolean {
  if (rowMatchesManualSummaryDoc(row, typed)) return true;
  const norm = normalizeManualSummaryDocKey(typed);
  if (!norm) return false;
  const extras = [row.poGps, row.doNumber, row.toNumber, row.tiNumber, row.toReturNumber, row.tiReturNumber];
  for (let i = 0; i < extras.length; i += 1) {
    const raw = (extras[i] || '').trim();
    if (!raw) continue;
    if (raw.toLowerCase() === typed.toLowerCase() || normalizeManualSummaryDocKey(raw) === norm) {
      return true;
    }
  }
  return false;
}

/**
 * Report All stays blank until `SO YUNA / ITR Number / SO Number / SO GPS`
 * is filled manually. A typed number then reveals every matching row and
 * linked column from all source templates.
 */
export function buildManualLookupReportAllRows(
  state: AppStatePayload,
  lookups: ReportAllManualLookup[],
  options?: { openOnly?: boolean }
): ReportAllRecord[] {
  const normalizedLookups = ensureManualReportAllLookups(lookups);
  const hasTypedNumber = normalizedLookups.some((item) => item.number.trim());
  const sourceRows = hasTypedNumber ? buildReportAllRows(state) : [];
  const scopedRows = options?.openOnly ? filterReportAllOpenRows(sourceRows) : sourceRows;
  const rows: ReportAllRecord[] = [];
  const seen = new Set<string>();

  for (let i = 0; i < normalizedLookups.length; i += 1) {
    const lookup = normalizedLookups[i];
    const typed = lookup.number.trim();
    if (!typed) {
      rows.push(createManualReportAllEntryRow(lookup, rows.length + 1));
      continue;
    }

    const matchedIds = new Set<string>();
    for (let r = 0; r < scopedRows.length; r += 1) {
      const row = scopedRows[r];
      if (row.isRemainderRow) continue;
      if (sourceRowMatchesLookup(row, typed)) matchedIds.add(row.id);
    }

    if (matchedIds.size === 0) {
      rows.push(createManualReportAllEntryRow(lookup, rows.length + 1));
      continue;
    }

    for (let r = 0; r < sourceRows.length; r += 1) {
      const row = sourceRows[r];
      const parentId = row.isRemainderRow && row.id.endsWith(REMAINDER_ROW_SUFFIX)
        ? row.id.slice(0, -REMAINDER_ROW_SUFFIX.length)
        : row.id;
      if (!matchedIds.has(parentId) || seen.has(row.id)) continue;
      if (options?.openOnly && !row.isRemainderRow && !isReportAllOpenStatus(row.docStatus)) continue;
      seen.add(row.id);
      rows.push({
        ...row,
        rowNo: rows.length + 1,
      });
    }
  }

  return rows;
}

export function countManualLookupReportAllRows(
  state: AppStatePayload,
  lookups: ReportAllManualLookup[] = loadManualReportAllLookups(),
  openOnly = false
): number {
  if (!lookups.some((item) => item.number.trim())) return 0;
  return buildManualLookupReportAllRows(state, lookups, { openOnly }).filter(
    (row) => !row.id.startsWith('manual::')
  ).length;
}


