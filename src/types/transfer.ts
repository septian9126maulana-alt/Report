export type TransferStatus = 'Open' | 'TIn' | 'Closed' | 'Cancel Y' | '';

export type BuiltinTab =
  | 'itr'
  | 'itr-gps'
  | 'report'
  | 'report-gps'
  | 'so'
  | 'so-gps'
  | 'so-wholesale-yuna'
  | 'so-wholesale-gps'
  | 'intercompany'
  | 'report-all'
  | 'report-all-open'
  | 'so-itr-list'
  | 'store-name'
  | 'sj-keluar'
  | 'sj-masuk'
  | 'ringkasan'
  | 'multi-sheet-import'
  | 'ai-assistant';

export type ActiveTab = BuiltinTab | `custom:${string}`;

export type KpiFilter = 'ALL' | Exclude<TransferStatus, ''>;

export interface DeliveryTrackingFields {
  departureTime: string;
  kmReadingDeparture: string;
  placeOfDeparture: string;
  arivelTime: string;
  kmReadingArrival: string;
  placeOfArrival: string;
  storeEmpOrPax: string;
  signature: string;
  drDate: string;
  dnNumber: string;
  deliveryBrand: string;
  hsf: string;
  numOfItems: string;
  numOfPcs: string;
  amount: string;
  deliverySpacer: string;
  awb: string;
  dateDelivery: string;
  driver: string;
  policeNum: string;
  dateReceived: string;
  received: string;
}

/**
 * Template 1: ITR (master operational table with Prep/Tracking + Delivery + ITR + synced TOut/TIn fields)
 */
export interface ITRRecord extends DeliveryTrackingFields {
  id: string;
  rowNo: number;
  prepare: string;
  filter: string;
  storeName: string;
  dateCopy: string;
  datePicking: string;
  postingDate: string;
  dateOfUpdate: string;
  dueDate: string;
  generationTime: string;
  brand: string;
  itrNumber: string;
  itrDate: string;
  reason: string;
  fromWarehouse: string;
  toWarehouse: string;
  customerVendorCode: string;
  itrQty: number;
  totalQty: number;
  toNumber: string;
  iReapToDocNumber: string;
  toStatusCancel: string;
  tOutDate: string;
  tOutQty: number;
  tInNumber: string;
  iReapTInDocNumber: string;
  tInStatusCancel: string;
  tInDate: string;
  tInQty: number;
  status: TransferStatus;
  remarks: string;
  toRemarks: string;
  creationTimeInclSecs: string;
  updateFullTime: string;
  cancelationDate: string;
  creationDate: string;
  dateOfReporting: string;
  documentDate: string;
  updatedAt: string;
}

/**
 * Template 2: ITR - TOut - TIn Report (independent 20-column report storage)
 */
export interface ITRReportRecord {
  id: string;
  rowNo: number;
  brand: string;
  itrNumber: string;
  itrStatus: TransferStatus;
  itrDate: string;
  fromWh: string;
  toWh: string;
  reason: string;
  itrQty: number;
  toNumber: string;
  iReapToDocNumber: string;
  toStatusCancel: string;
  toDate: string;
  toQty: number;
  tInNumber: string;
  iReapTInDocNumber: string;
  tInStatusCancel: string;
  tInDate: string;
  tInQty: number;
  itrRemarks: string;
  toRemarks: string;
  updatedAt: string;
}

/**
 * Template 3 & 4: SO (72 cols: 9 Prep & Tracking + Brand + 22 Delivery & Logistics + 40 PO-GRPO-TO-TI-RETUR)
 * and Intercompany Report (41 cols: PO-GRPO-TO-TI-RETUR)
 */
export interface PoReportRecord extends DeliveryTrackingFields {
  id: string;
  rowNo: number;
  // 9 Preparation & Tracking columns (used in SO)
  prepare: string;
  filter: string;
  storeName: string;
  dateCopy: string;
  datePicking: string;
  postingDate: string;
  dateOfUpdate: string;
  dueDate: string;
  generationTime: string;
  // PO GPS (8 cols)
  brand: string;
  storeCode: string;
  customerVendorCode: string;
  poGps: string;
  poStatus: string;
  poStatusCancel: string;
  poDate: string;
  poQty: number;
  poRemarks: string;
  // SO YUNA (6 cols)
  soYuna: string;
  soStatus: string;
  soStatusCancel: string;
  soDate: string;
  soQty: number;
  soRemarks: string;
  // DO YUNA (6 cols)
  doYuna: string;
  doStatus: string;
  doStatusCancel: string;
  doDate: string;
  doQty: number;
  doRemarks: string;
  // GRPO GPS (6 cols)
  grpoGps: string;
  grpoStatus: string;
  grpoStatusCancel: string;
  grpoDate: string;
  grpoQty: number;
  grpoRemarks: string;
  // TO & TI (7 cols)
  toNumber: string;
  toDate: string;
  toQty: number;
  tiNumber: string;
  iReapTiDocNumber: string;
  tiDate: string;
  tiQty: number;
  // TO & TI RETUR (8 cols)
  toReturNumber: string;
  iReapToReturDocNumber: string;
  toReturDate: string;
  toReturQty: number;
  reason: string;
  tiReturNumber: string;
  tiReturDate: string;
  tiReturQty: number;
  updatedAt: string;
}

/**
 * Template 5: List of SO / ITR (with Date Copy before Document Number)
 */
export interface ItrListRecord {
  id: string;
  rowNo: number;
  dateCopy: string;
  documentNumber: string;
  postingDate: string;
  dateOfUpdate: string;
  dueDate: string;
  generationTime: string;
  filter: string;
  toWarehouseCode: string;
  storeName: string;
  customerVendorCode: string;
  totalQuantity: number;
  remarks: string;
  documentStatus: string;
  updatedAt: string;
}

/**
 * Template 6: Store Name (Master Warehouse - 27 SAP Warehouse columns)
 */
export interface StoreItem {
  id: string;
  warehouseCode: string;
  warehouseName: string;
  street: string;
  block: string;
  zipCode: string;
  city: string;
  county: string;
  country: string;
  state: string;
  location: string;
  buildingFloorRoom: string;
  defaultBinInternalNumber: string;
  inactive: string;
  warehouseType: string;
  taxOffice: string;
  addressName2: string;
  addressName3: string;
  businessPartnerCode: string;
  storePhoneNumber: string;
  closeDate1: string;
  closeDate2: string;
  sqm: string;
  staff: string;
  openStore: string;
  conceptStore: string;
  channel: string;
  creationDateHistory: string;
}

/**
 * Template 9 & 10: SO WHOLESALE YUNA & SO WHOLESALE GPS (16-column SO & DO Wholesale report)
 */
export interface SoWholesaleRecord {
  id: string;
  rowNo: number;
  brand: string;
  customerCode: string;
  customerName: string;
  soNumber: string;
  soStatus: TransferStatus;
  soStatusCancel: string;
  refNumber: string;
  soDate: string;
  soQty: number;
  remarksSo: string;
  doNumber: string;
  doStatus: TransferStatus;
  doStatusCancel: string;
  doDate: string;
  doQty: number;
  remarksDelivery: string;
  updatedAt: string;
}

export interface AppStatePayload {
  itrRecords: ITRRecord[];
  itrGpsRecords: ITRRecord[];
  itrReportRecords: ITRReportRecord[];
  itrReportGpsRecords: ITRReportRecord[];
  soReportRecords: PoReportRecord[];
  soGpsReportRecords: PoReportRecord[];
  soWholesaleYunaRecords: SoWholesaleRecord[];
  soWholesaleGpsRecords: SoWholesaleRecord[];
  intercompanyReportRecords: PoReportRecord[];
  itrListRecords: ItrListRecord[];
  stores: StoreItem[];
}

export interface KpiStats {
  total: number;
  open: number;
  inTransit: number;
  closed: number;
  cancelled: number;
}

export type ColumnGroupName =
  | 'SUMBER TEMPLATE'
  | 'PREPARATION & TRACKING'
  | 'DELIVERY & LOGISTICS'
  | 'INVENTORY & TRANSFER'
  | 'SJ KELUAR (TOUT)'
  | 'SJ MASUK (TIN)'
  | 'STATUS & REMARKS'
  | 'INVENTORY TRANSFER REQUEST (ITR)'
  | 'TRANSFER OUT (TOUT)'
  | 'TRANSFER IN (TIN)'
  | 'REMARKS'
  | 'PO GPS'
  | 'SO YUNA'
  | 'DO YUNA'
  | 'GRPO GPS'
  | 'TO & TI'
  | 'TO & TI RETUR'
  | 'CUSTOMER & BRAND'
  | 'SALES ORDER (SO)'
  | 'DELIVERY ORDER (DO)'
  | 'LIST OF SO / ITR'
  | 'MASTER WAREHOUSE (STORE NAME)'
  | 'TABEL KUSTOM';

export interface GenericColumnDef<T> {
  key: keyof T & string;
  label: string;
  group: ColumnGroupName;
  width: number;
  type?: 'text' | 'number' | 'decimal' | 'status' | 'date';
  editable?: boolean;
  headerHighlight?: 'yellow' | 'blue';
}

export type ReportAllSourceKey =
  | 'itr'
  | 'itr-gps'
  | 'report'
  | 'report-gps'
  | 'so'
  | 'so-gps'
  | 'so-wholesale-yuna'
  | 'so-wholesale-gps'
  | 'intercompany';

export interface ReportAllRecord extends DeliveryTrackingFields {
  id: string;
  rowNo: number;
  sourceKey: ReportAllSourceKey;
  sourceRecordId: string;
  sourceTemplate: string;
  linkedOperationalKey?: 'itr' | 'itr-gps' | 'so' | 'so-gps';
  linkedOperationalRecordId?: string;
  matchedSourceKeys: ReportAllSourceKey[];
  isRemainderRow?: boolean;
  // Prep & Tracking + Core
  dateCopy: string;
  datePicking: string;
  prepare: string;
  fromWh: string;
  storeName: string;
  summaryDocNumber: string;
  summaryDocQty: number;
  toOrDoNumber: string;
  toOrDoQty: number;
  postingDate: string;
  dateOfUpdate: string;
  dueDate: string;
  generationTime: string;
  brand: string;
  reason: string;
  storeCodeOrToWh: string;
  // PO GPS
  poGps: string;
  poStatus: string;
  poStatusCancel: string;
  poDate: string;
  poQty: number;
  poRemarks: string;
  // Unified SO / ITR
  docNumber: string;
  docStatus: string;
  soStatusCancel: string;
  refNumber: string;
  docDate: string;
  docQty: number;
  docRemarks: string;
  // DO
  doNumber: string;
  doSectionToOrDoNumber: string;
  doStatus: string;
  doStatusCancel: string;
  doDate: string;
  doQty: number;
  doRemarks: string;
  // GRPO GPS
  grpoGps: string;
  grpoStatus: string;
  grpoStatusCancel: string;
  grpoDate: string;
  grpoQty: number;
  grpoRemarks: string;
  // TO
  toNumber: string;
  iReapToDocNumber: string;
  toStatusCancel: string;
  toDate: string;
  toQty: number;
  toRemarks: string;
  // TI
  tiNumber: string;
  iReapTiDocNumber: string;
  tInStatusCancel: string;
  tiDate: string;
  tiQty: number;
  // TO & TI Retur
  toReturNumber: string;
  iReapToReturDocNumber: string;
  toReturDate: string;
  toReturQty: number;
  returReason: string;
  tiReturNumber: string;
  tiReturDate: string;
  tiReturQty: number;
  updatedAt: string;
}

export type ColumnDef = GenericColumnDef<ITRRecord>;

export interface CellCoord<K extends string = string> {
  rowId: string;
  colKey: K;
}

export type DateFilterMode = 'date' | 'month' | 'year';

export interface ColumnFilterValue {
  mode: DateFilterMode;
  selected: string[];
  excluded?: string[];
  searchQuery?: string;
}

export interface WarehouseSummaryRow {
  storeName: string;
  brand: string;
  totalDocs: number;
  openCount: number;
  inTransitCount: number;
  closedCount: number;
  cancelledCount: number;
  totalItrQty: number;
  totalTOutQty: number;
  totalTInQty: number;
}
