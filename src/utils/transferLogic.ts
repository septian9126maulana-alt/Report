import type {
  CellCoord,
  ColumnFilterValue,
  DeliveryTrackingFields,
  GenericColumnDef,
  ITRRecord,
  ITRReportRecord,
  ItrListRecord,
  KpiFilter,
  KpiStats,
  PoReportRecord,
  SoWholesaleRecord,
  StoreItem,
  TransferStatus,
  WarehouseSummaryRow,
} from '../types/transfer';
import {
  compileColumnFilters,
  isDateColumnKey,
  matchesCompiledColumnFilter,
  parseDateToSortKey,
} from './dateFilter';
import { normalizeScientificMatrix } from './excelNumberText';
import { stripKnownNumberAffixes } from './templateNumberFormat';

export const ID_NUMERIC_COLLATOR = new Intl.Collator('id', { numeric: true });

// ============================================================================
// Column Definitions per Template
// ============================================================================

export const EMPTY_DELIVERY_TRACKING_DEFAULTS: DeliveryTrackingFields = {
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

export const DELIVERY_TRACKING_COLUMNS: GenericColumnDef<DeliveryTrackingFields>[] = [
  { key: 'departureTime', label: 'DEPARTURE TIME', group: 'DELIVERY & LOGISTICS', width: 132, editable: true },
  { key: 'kmReadingDeparture', label: 'KM READING', group: 'DELIVERY & LOGISTICS', width: 112, editable: true },
  { key: 'placeOfDeparture', label: 'PLACE OF DEPARTURE', group: 'DELIVERY & LOGISTICS', width: 162, editable: true },
  { key: 'arivelTime', label: 'ARIVEL TIME', group: 'DELIVERY & LOGISTICS', width: 118, editable: true },
  { key: 'kmReadingArrival', label: 'KM READING', group: 'DELIVERY & LOGISTICS', width: 112, editable: true },
  { key: 'placeOfArrival', label: 'PLACE OF ARRIVAL', group: 'DELIVERY & LOGISTICS', width: 152, editable: true },
  { key: 'storeEmpOrPax', label: 'NAME OF STORE EMP OR PAX', group: 'DELIVERY & LOGISTICS', width: 205, editable: true },
  { key: 'signature', label: 'SIGNATURE', group: 'DELIVERY & LOGISTICS', width: 118, editable: true },
  { key: 'drDate', label: 'DR DATE', group: 'DELIVERY & LOGISTICS', width: 102, type: 'date', editable: true },
  { key: 'dnNumber', label: 'DN#', group: 'DELIVERY & LOGISTICS', width: 112, editable: true },
  { key: 'deliveryBrand', label: 'BRAND', group: 'DELIVERY & LOGISTICS', width: 120, editable: true },
  { key: 'hsf', label: 'HSF', group: 'DELIVERY & LOGISTICS', width: 92, editable: true },
  { key: 'numOfItems', label: '# OF ITEMS', group: 'DELIVERY & LOGISTICS', width: 108, editable: true },
  { key: 'numOfPcs', label: '# OF PCS', group: 'DELIVERY & LOGISTICS', width: 100, editable: true },
  { key: 'amount', label: 'AMOUNT', group: 'DELIVERY & LOGISTICS', width: 115, editable: true },
  { key: 'deliverySpacer', label: '', group: 'DELIVERY & LOGISTICS', width: 64, editable: true },
  { key: 'awb', label: 'AWB', group: 'DELIVERY & LOGISTICS', width: 132, editable: true },
  { key: 'dateDelivery', label: 'DATE DELIVERY', group: 'DELIVERY & LOGISTICS', width: 126, type: 'date', editable: true },
  { key: 'driver', label: 'DRIVER', group: 'DELIVERY & LOGISTICS', width: 138, editable: true },
  { key: 'policeNum', label: 'POLICE NUM', group: 'DELIVERY & LOGISTICS', width: 118, editable: true },
  { key: 'dateReceived', label: 'DATE RECEIVED', group: 'DELIVERY & LOGISTICS', width: 126, type: 'date', editable: true },
  { key: 'received', label: 'RECEIVED', group: 'DELIVERY & LOGISTICS', width: 128, editable: true },
];

// Exact 12 SAP columns for ITR YUNA
export const ITR_COLUMNS: GenericColumnDef<ITRRecord>[] = [
  { key: 'itrNumber', label: 'Document Number', group: 'INVENTORY & TRANSFER', width: 132, editable: true },
  { key: 'postingDate', label: 'Posting Date', group: 'INVENTORY & TRANSFER', width: 108, type: 'date', editable: true },
  { key: 'dateOfUpdate', label: 'Date of Update', group: 'INVENTORY & TRANSFER', width: 118, type: 'date', editable: true },
  { key: 'dueDate', label: 'Due Date', group: 'INVENTORY & TRANSFER', width: 104, type: 'date', editable: true },
  { key: 'generationTime', label: 'Generation Time', group: 'INVENTORY & TRANSFER', width: 124, editable: true },
  { key: 'filter', label: 'Filter', group: 'INVENTORY & TRANSFER', width: 220, editable: true },
  { key: 'toWarehouse', label: 'To Warehouse Code', group: 'INVENTORY & TRANSFER', width: 195, editable: true },
  { key: 'storeName', label: 'Store Name', group: 'INVENTORY & TRANSFER', width: 210, editable: true },
  { key: 'customerVendorCode', label: 'Customer/Vendor Code', group: 'INVENTORY & TRANSFER', width: 175, editable: true },
  { key: 'itrQty', label: 'Total Quantity', group: 'INVENTORY & TRANSFER', width: 112, type: 'number', editable: true },
  { key: 'remarks', label: 'Remarks', group: 'INVENTORY & TRANSFER', width: 295, editable: true },
  { key: 'status', label: 'Document Status', group: 'INVENTORY & TRANSFER', width: 124, type: 'status', editable: true },
];

// Exact 19 SAP columns for ITR GPS
export const ITR_GPS_COLUMNS: GenericColumnDef<ITRRecord>[] = [
  { key: 'itrNumber', label: 'Document Number', group: 'INVENTORY & TRANSFER', width: 132, editable: true },
  { key: 'postingDate', label: 'Posting Date', group: 'INVENTORY & TRANSFER', width: 108, type: 'date', editable: true },
  { key: 'dateOfUpdate', label: 'Date of Update', group: 'INVENTORY & TRANSFER', width: 118, type: 'date', editable: true },
  { key: 'dueDate', label: 'Due Date', group: 'INVENTORY & TRANSFER', width: 104, type: 'date', editable: true },
  { key: 'generationTime', label: 'Generation Time', group: 'INVENTORY & TRANSFER', width: 124, editable: true },
  { key: 'filter', label: 'Filter', group: 'INVENTORY & TRANSFER', width: 210, editable: true },
  { key: 'toWarehouse', label: 'To Warehouse Code', group: 'INVENTORY & TRANSFER', width: 195, editable: true },
  { key: 'storeName', label: 'Store Name', group: 'INVENTORY & TRANSFER', width: 210, editable: true },
  { key: 'customerVendorCode', label: 'Customer/Vendor Code', group: 'INVENTORY & TRANSFER', width: 175, editable: true },
  { key: 'itrQty', label: 'Total Quantity', group: 'INVENTORY & TRANSFER', width: 112, type: 'number', editable: true },
  { key: 'totalQty', label: 'Total Qty', group: 'INVENTORY & TRANSFER', width: 92, type: 'number', editable: true },
  { key: 'remarks', label: 'Remarks', group: 'INVENTORY & TRANSFER', width: 280, editable: true },
  { key: 'status', label: 'Document Status', group: 'INVENTORY & TRANSFER', width: 124, type: 'status', editable: true },
  { key: 'creationTimeInclSecs', label: 'Creatn Time - Incl. Secs', group: 'INVENTORY & TRANSFER', width: 168, editable: true },
  { key: 'updateFullTime', label: 'Update Full Time', group: 'INVENTORY & TRANSFER', width: 132, editable: true },
  { key: 'cancelationDate', label: 'Cancelation Date', group: 'INVENTORY & TRANSFER', width: 128, type: 'date', editable: true },
  { key: 'creationDate', label: 'Creation Date', group: 'INVENTORY & TRANSFER', width: 116, type: 'date', editable: true },
  { key: 'dateOfReporting', label: 'Date of Reporting', group: 'INVENTORY & TRANSFER', width: 132, type: 'date', editable: true },
  { key: 'documentDate', label: 'Document Date', group: 'INVENTORY & TRANSFER', width: 120, type: 'date', editable: true },
];

// Exact 20 columns for independent ITR - TOut - TIn Report template
export const ITR_REPORT_COLUMNS: GenericColumnDef<ITRReportRecord>[] = [
  { key: 'brand', label: 'Brand', group: 'INVENTORY TRANSFER REQUEST (ITR)', width: 165, editable: true },
  { key: 'itrNumber', label: 'ITR Number', group: 'INVENTORY TRANSFER REQUEST (ITR)', width: 118, editable: true },
  { key: 'itrStatus', label: 'ITR Status', group: 'INVENTORY TRANSFER REQUEST (ITR)', width: 100, type: 'status', editable: true },
  { key: 'itrDate', label: 'ITR Date', group: 'INVENTORY TRANSFER REQUEST (ITR)', width: 96, type: 'date', editable: true },
  { key: 'fromWh', label: 'From WH', group: 'INVENTORY TRANSFER REQUEST (ITR)', width: 96, editable: true },
  { key: 'toWh', label: 'To WH', group: 'INVENTORY TRANSFER REQUEST (ITR)', width: 96, editable: true },
  { key: 'reason', label: 'Reason', group: 'INVENTORY TRANSFER REQUEST (ITR)', width: 155, editable: true },
  { key: 'itrQty', label: 'ITR Qty', group: 'INVENTORY TRANSFER REQUEST (ITR)', width: 92, type: 'decimal', editable: true },
  { key: 'toNumber', label: 'TO Number', group: 'TRANSFER OUT (TOUT)', width: 112, editable: true },
  { key: 'iReapToDocNumber', label: 'iReap TO Doc Number', group: 'TRANSFER OUT (TOUT)', width: 190, editable: true },
  { key: 'toStatusCancel', label: 'TO Status Cancel', group: 'TRANSFER OUT (TOUT)', width: 118, editable: true },
  { key: 'toDate', label: 'TO Date', group: 'TRANSFER OUT (TOUT)', width: 96, type: 'date', editable: true },
  { key: 'toQty', label: 'TO Qty', group: 'TRANSFER OUT (TOUT)', width: 90, type: 'decimal', editable: true },
  { key: 'tInNumber', label: 'TIn Number', group: 'TRANSFER IN (TIN)', width: 112, editable: true },
  { key: 'iReapTInDocNumber', label: 'iReap TIn Doc Number', group: 'TRANSFER IN (TIN)', width: 190, editable: true },
  { key: 'tInStatusCancel', label: 'TIn Status Cancel', group: 'TRANSFER IN (TIN)', width: 118, editable: true },
  { key: 'tInDate', label: 'TIn Date', group: 'TRANSFER IN (TIN)', width: 96, type: 'date', editable: true },
  { key: 'tInQty', label: 'TIn Qty', group: 'TRANSFER IN (TIN)', width: 90, type: 'decimal', editable: true },
  { key: 'itrRemarks', label: 'ITR Remarks', group: 'REMARKS', width: 180, editable: true },
  { key: 'toRemarks', label: 'TO Remarks', group: 'REMARKS', width: 180, editable: true },
];

// 41 shared PO-GRPO-TO-TI-RETUR columns (Intercompany Report exact columns)
export const INTERCOMPANY_COLUMNS: GenericColumnDef<PoReportRecord>[] = [
  // PO GPS (8)
  { key: 'brand', label: 'Brand', group: 'PO GPS', width: 145, editable: true },
  { key: 'storeCode', label: 'Store Code', group: 'PO GPS', width: 105, editable: true },
  { key: 'poGps', label: 'PO GPS', group: 'PO GPS', width: 120, editable: true },
  { key: 'poStatus', label: 'PO Status', group: 'PO GPS', width: 96, editable: true },
  { key: 'poStatusCancel', label: 'PO Status Cancel', group: 'PO GPS', width: 118, editable: true },
  { key: 'poDate', label: 'PO Date', group: 'PO GPS', width: 96, type: 'date', editable: true },
  { key: 'poQty', label: 'PO Qty', group: 'PO GPS', width: 88, type: 'decimal', editable: true },
  { key: 'poRemarks', label: 'PO Remarks', group: 'PO GPS', width: 170, editable: true },
  // SO YUNA (6)
  { key: 'soYuna', label: 'SO YUNA', group: 'SO YUNA', width: 120, editable: true },
  { key: 'soStatus', label: 'SO Status', group: 'SO YUNA', width: 96, editable: true },
  { key: 'soStatusCancel', label: 'SO Status Cancel', group: 'SO YUNA', width: 118, editable: true },
  { key: 'soDate', label: 'SO Date', group: 'SO YUNA', width: 96, type: 'date', editable: true },
  { key: 'soQty', label: 'SO Qty', group: 'SO YUNA', width: 88, type: 'decimal', editable: true },
  { key: 'soRemarks', label: 'SO Remarks', group: 'SO YUNA', width: 170, editable: true },
  // DO YUNA (6)
  { key: 'doYuna', label: 'DO YUNA', group: 'DO YUNA', width: 120, editable: true },
  { key: 'doStatus', label: 'DO Status', group: 'DO YUNA', width: 96, editable: true },
  { key: 'doStatusCancel', label: 'DO Status Cancel', group: 'DO YUNA', width: 118, editable: true },
  { key: 'doDate', label: 'DO Date', group: 'DO YUNA', width: 96, type: 'date', editable: true },
  { key: 'doQty', label: 'DO Qty', group: 'DO YUNA', width: 88, type: 'decimal', editable: true },
  { key: 'doRemarks', label: 'DO Remarks', group: 'DO YUNA', width: 170, editable: true },
  // GRPO GPS (6)
  { key: 'grpoGps', label: 'GRPO GPS', group: 'GRPO GPS', width: 120, editable: true },
  { key: 'grpoStatus', label: 'GRPO Status', group: 'GRPO GPS', width: 102, editable: true },
  { key: 'grpoStatusCancel', label: 'GRPO Status Cancel', group: 'GRPO GPS', width: 128, editable: true },
  { key: 'grpoDate', label: 'GRPO Date', group: 'GRPO GPS', width: 96, type: 'date', editable: true },
  { key: 'grpoQty', label: 'GRPO Qty', group: 'GRPO GPS', width: 90, type: 'decimal', editable: true },
  { key: 'grpoRemarks', label: 'GRPO Remarks', group: 'GRPO GPS', width: 170, editable: true },
  // TO & TI (7)
  { key: 'toNumber', label: 'TO Number', group: 'TO & TI', width: 115, editable: true },
  { key: 'toDate', label: 'TO Date', group: 'TO & TI', width: 96, type: 'date', editable: true },
  { key: 'toQty', label: 'TO Qty', group: 'TO & TI', width: 88, type: 'decimal', editable: true },
  { key: 'tiNumber', label: 'TI Number', group: 'TO & TI', width: 115, editable: true },
  { key: 'iReapTiDocNumber', label: 'iReap TI Doc Number', group: 'TO & TI', width: 190, editable: true },
  { key: 'tiDate', label: 'TI Date', group: 'TO & TI', width: 96, type: 'date', editable: true },
  { key: 'tiQty', label: 'TI Qty', group: 'TO & TI', width: 88, type: 'decimal', editable: true },
  // TO & TI RETUR (8)
  { key: 'toReturNumber', label: 'TO Retur Number', group: 'TO & TI RETUR', width: 128, editable: true },
  { key: 'iReapToReturDocNumber', label: 'iReap TO Retur Doc Number', group: 'TO & TI RETUR', width: 200, editable: true },
  { key: 'toReturDate', label: 'TO Retur Date', group: 'TO & TI RETUR', width: 108, type: 'date', editable: true },
  { key: 'toReturQty', label: 'TO Retur Qty', group: 'TO & TI RETUR', width: 102, type: 'decimal', editable: true },
  { key: 'reason', label: 'Reason', group: 'TO & TI RETUR', width: 145, editable: true },
  { key: 'tiReturNumber', label: 'TI Retur Number', group: 'TO & TI RETUR', width: 128, editable: true },
  { key: 'tiReturDate', label: 'TI Retur Date', group: 'TO & TI RETUR', width: 108, type: 'date', editable: true },
  { key: 'tiReturQty', label: 'TI Retur Qty', group: 'TO & TI RETUR', width: 102, type: 'decimal', editable: true },
];

// Exact 13 SAP columns for SO YUNA & SO GPS
export const PO_REPORT_COLUMNS: GenericColumnDef<PoReportRecord>[] = [
  { key: 'soYuna', label: 'Document Number', group: 'SALES ORDER (SO)', width: 132, editable: true },
  { key: 'postingDate', label: 'Posting Date', group: 'SALES ORDER (SO)', width: 108, type: 'date', editable: true },
  { key: 'dateOfUpdate', label: 'Date of Update', group: 'SALES ORDER (SO)', width: 118, type: 'date', editable: true },
  { key: 'dueDate', label: 'Due Date', group: 'SALES ORDER (SO)', width: 104, type: 'date', editable: true },
  { key: 'generationTime', label: 'Generation Time', group: 'SALES ORDER (SO)', width: 124, editable: true },
  { key: 'filter', label: 'Filter', group: 'SALES ORDER (SO)', width: 118, editable: true },
  { key: 'storeCode', label: 'To Warehouse Code', group: 'SALES ORDER (SO)', width: 148, editable: true },
  { key: 'storeName', label: 'Store Name', group: 'SALES ORDER (SO)', width: 245, editable: true },
  { key: 'customerVendorCode', label: 'Customer/Vendor Code', group: 'SALES ORDER (SO)', width: 245, editable: true },
  { key: 'soQty', label: 'Total Quantity', group: 'SALES ORDER (SO)', width: 112, type: 'number', editable: true },
  { key: 'soRemarks', label: 'Remarks', group: 'SALES ORDER (SO)', width: 320, editable: true },
  { key: 'soStatus', label: 'Document Status', group: 'SALES ORDER (SO)', width: 124, type: 'status', editable: true },
  { key: 'brand', label: 'BRAND', group: 'SALES ORDER (SO)', width: 124, editable: true },
];

// List of SO / ITR columns (Date Copy right before Document Number)
export const ITR_LIST_COLUMNS: GenericColumnDef<ItrListRecord>[] = [
  { key: 'dateCopy', label: 'Date Copy', group: 'LIST OF SO / ITR', width: 102, type: 'date', editable: true },
  { key: 'documentNumber', label: 'Document Number', group: 'LIST OF SO / ITR', width: 138, editable: true },
  { key: 'postingDate', label: 'Posting Date', group: 'LIST OF SO / ITR', width: 106, type: 'date', editable: true },
  { key: 'dateOfUpdate', label: 'Date of Update', group: 'LIST OF SO / ITR', width: 115, type: 'date', editable: true },
  { key: 'dueDate', label: 'Due Date', group: 'LIST OF SO / ITR', width: 100, type: 'date', editable: true },
  { key: 'generationTime', label: 'Generation Time', group: 'LIST OF SO / ITR', width: 120, editable: true },
  { key: 'filter', label: 'Filter', group: 'LIST OF SO / ITR', width: 130, editable: true },
  { key: 'toWarehouseCode', label: 'To Warehouse Code', group: 'LIST OF SO / ITR', width: 138, editable: true },
  { key: 'storeName', label: 'Store Name', group: 'LIST OF SO / ITR', width: 235, editable: true },
  { key: 'customerVendorCode', label: 'Customer/Vendor Code', group: 'LIST OF SO / ITR', width: 155, editable: true },
  { key: 'totalQuantity', label: 'Total Quantity', group: 'LIST OF SO / ITR', width: 112, type: 'decimal', editable: true },
  { key: 'remarks', label: 'Remarks', group: 'LIST OF SO / ITR', width: 195, editable: true },
  { key: 'documentStatus', label: 'Document Status', group: 'LIST OF SO / ITR', width: 125, editable: true },
];

// Store Name (Master Warehouse) - exact 27 SAP Warehouse columns
export const STORE_COLUMNS: GenericColumnDef<StoreItem>[] = [
  { key: 'warehouseCode', label: 'Warehouse Code', group: 'MASTER WAREHOUSE (STORE NAME)', width: 135, editable: true },
  { key: 'warehouseName', label: 'Warehouse Name', group: 'MASTER WAREHOUSE (STORE NAME)', width: 255, editable: true },
  { key: 'street', label: 'Street', group: 'MASTER WAREHOUSE (STORE NAME)', width: 210, editable: true },
  { key: 'block', label: 'Block', group: 'MASTER WAREHOUSE (STORE NAME)', width: 110, editable: true },
  { key: 'zipCode', label: 'Zip Code', group: 'MASTER WAREHOUSE (STORE NAME)', width: 96, editable: true },
  { key: 'city', label: 'City', group: 'MASTER WAREHOUSE (STORE NAME)', width: 135, editable: true },
  { key: 'county', label: 'County', group: 'MASTER WAREHOUSE (STORE NAME)', width: 125, editable: true },
  { key: 'country', label: 'Country', group: 'MASTER WAREHOUSE (STORE NAME)', width: 96, editable: true },
  { key: 'state', label: 'State', group: 'MASTER WAREHOUSE (STORE NAME)', width: 100, editable: true },
  { key: 'location', label: 'Location', group: 'MASTER WAREHOUSE (STORE NAME)', width: 125, editable: true },
  { key: 'buildingFloorRoom', label: 'Building/Floor/Room', group: 'MASTER WAREHOUSE (STORE NAME)', width: 165, editable: true },
  { key: 'defaultBinInternalNumber', label: 'Default Bin Internal Number', group: 'MASTER WAREHOUSE (STORE NAME)', width: 185, editable: true },
  { key: 'inactive', label: 'Inactive', group: 'MASTER WAREHOUSE (STORE NAME)', width: 85, editable: true },
  { key: 'warehouseType', label: 'Warehouse Type', group: 'MASTER WAREHOUSE (STORE NAME)', width: 135, editable: true },
  { key: 'taxOffice', label: 'Tax Office', group: 'MASTER WAREHOUSE (STORE NAME)', width: 120, editable: true },
  { key: 'addressName2', label: 'Address Name 2', group: 'MASTER WAREHOUSE (STORE NAME)', width: 155, editable: true },
  { key: 'addressName3', label: 'Address Name 3', group: 'MASTER WAREHOUSE (STORE NAME)', width: 155, editable: true },
  { key: 'businessPartnerCode', label: 'Business Partner Code', group: 'MASTER WAREHOUSE (STORE NAME)', width: 165, editable: true },
  { key: 'storePhoneNumber', label: 'Store Phone Number', group: 'MASTER WAREHOUSE (STORE NAME)', width: 145, editable: true },
  { key: 'closeDate1', label: 'Close Date 1', group: 'MASTER WAREHOUSE (STORE NAME)', width: 112, type: 'date', editable: true },
  { key: 'closeDate2', label: 'Close Date 2', group: 'MASTER WAREHOUSE (STORE NAME)', width: 112, type: 'date', editable: true },
  { key: 'sqm', label: 'SQM', group: 'MASTER WAREHOUSE (STORE NAME)', width: 80, editable: true },
  { key: 'staff', label: 'STAFF', group: 'MASTER WAREHOUSE (STORE NAME)', width: 80, editable: true },
  { key: 'openStore', label: 'OPEN STORE', group: 'MASTER WAREHOUSE (STORE NAME)', width: 112, type: 'date', editable: true },
  { key: 'conceptStore', label: 'CONCEPT STORE', group: 'MASTER WAREHOUSE (STORE NAME)', width: 145, editable: true },
  { key: 'channel', label: 'CHANNEL', group: 'MASTER WAREHOUSE (STORE NAME)', width: 115, editable: true },
  { key: 'creationDateHistory', label: 'Creation Date - History', group: 'MASTER WAREHOUSE (STORE NAME)', width: 165, type: 'date', editable: true },
];

// Exact 16 columns for SO WHOLESALE YUNA template (SO Qty & DO Qty)
export const SO_WHOLESALE_COLUMNS: GenericColumnDef<SoWholesaleRecord>[] = [
  { key: 'brand', label: 'Brand', group: 'CUSTOMER & BRAND', width: 165, editable: true },
  { key: 'customerCode', label: 'Customer Code', group: 'CUSTOMER & BRAND', width: 120, editable: true },
  { key: 'customerName', label: 'Customer Name', group: 'CUSTOMER & BRAND', width: 265, editable: true },
  { key: 'soNumber', label: 'SO Number', group: 'SALES ORDER (SO)', width: 116, editable: true },
  { key: 'soStatus', label: 'SO Status', group: 'SALES ORDER (SO)', width: 100, type: 'status', editable: true },
  { key: 'soStatusCancel', label: 'SO Status Cancel', group: 'SALES ORDER (SO)', width: 124, editable: true },
  { key: 'refNumber', label: 'Ref Number', group: 'SALES ORDER (SO)', width: 150, editable: true },
  { key: 'soDate', label: 'SO Date', group: 'SALES ORDER (SO)', width: 96, type: 'date', editable: true },
  { key: 'soQty', label: 'SO Qty', group: 'SALES ORDER (SO)', width: 92, type: 'decimal', editable: true },
  { key: 'remarksSo', label: 'Remarks SO', group: 'SALES ORDER (SO)', width: 270, editable: true },
  { key: 'doNumber', label: 'DO Number', group: 'DELIVERY ORDER (DO)', width: 116, editable: true },
  { key: 'doStatus', label: 'DO Status', group: 'DELIVERY ORDER (DO)', width: 100, type: 'status', editable: true },
  { key: 'doStatusCancel', label: 'DO Status Cancel', group: 'DELIVERY ORDER (DO)', width: 124, editable: true },
  { key: 'doDate', label: 'DO Date', group: 'DELIVERY ORDER (DO)', width: 96, type: 'date', editable: true },
  { key: 'doQty', label: 'DO Qty', group: 'DELIVERY ORDER (DO)', width: 92, type: 'decimal', editable: true },
  { key: 'remarksDelivery', label: 'Remarks Delivery', group: 'DELIVERY ORDER (DO)', width: 355, editable: true },
];

// Exact 16 columns for SO WHOLESALE GPS template (Qty SO & Qty Delivery)
export const SO_WHOLESALE_GPS_COLUMNS: GenericColumnDef<SoWholesaleRecord>[] = [
  { key: 'brand', label: 'Brand', group: 'CUSTOMER & BRAND', width: 165, editable: true },
  { key: 'customerCode', label: 'Customer Code', group: 'CUSTOMER & BRAND', width: 120, editable: true },
  { key: 'customerName', label: 'Customer Name', group: 'CUSTOMER & BRAND', width: 265, editable: true },
  { key: 'soNumber', label: 'SO Number', group: 'SALES ORDER (SO)', width: 116, editable: true },
  { key: 'soStatus', label: 'SO Status', group: 'SALES ORDER (SO)', width: 100, type: 'status', editable: true },
  { key: 'soStatusCancel', label: 'SO Status Cancel', group: 'SALES ORDER (SO)', width: 124, editable: true },
  { key: 'refNumber', label: 'Ref Number', group: 'SALES ORDER (SO)', width: 150, editable: true },
  { key: 'soDate', label: 'SO Date', group: 'SALES ORDER (SO)', width: 96, type: 'date', editable: true },
  { key: 'soQty', label: 'Qty SO', group: 'SALES ORDER (SO)', width: 92, type: 'decimal', editable: true },
  { key: 'remarksSo', label: 'Remarks SO', group: 'SALES ORDER (SO)', width: 270, editable: true },
  { key: 'doNumber', label: 'DO Number', group: 'DELIVERY ORDER (DO)', width: 116, editable: true },
  { key: 'doStatus', label: 'DO Status', group: 'DELIVERY ORDER (DO)', width: 100, type: 'status', editable: true },
  { key: 'doStatusCancel', label: 'DO Status Cancel', group: 'DELIVERY ORDER (DO)', width: 124, editable: true },
  { key: 'doDate', label: 'DO Date', group: 'DELIVERY ORDER (DO)', width: 96, type: 'date', editable: true },
  { key: 'doQty', label: 'Qty Delivery', group: 'DELIVERY ORDER (DO)', width: 104, type: 'decimal', editable: true },
  { key: 'remarksDelivery', label: 'Remarks Delivery', group: 'DELIVERY ORDER (DO)', width: 355, editable: true },
];

// ============================================================================
// Pure Status, KPI, Filtering, Sorting, Pagination & CSV Export
// ============================================================================

export function normalizeStatus(raw: string): TransferStatus {
  const val = String(raw ?? '').trim().toLowerCase();
  if (!val) return '';
  if (val.includes('cancel')) return 'Cancel Y';
  if (val === 'closed' || val.includes('selesai')) return 'Closed';
  if (val === 'tin' || val.includes('perjalanan') || val.includes('transit')) return 'TIn';
  return 'Open';
}

export function computeKpiStats(
  records: Array<{ status?: TransferStatus; itrStatus?: TransferStatus }>
): KpiStats {
  let open = 0;
  let inTransit = 0;
  let closed = 0;
  let cancelled = 0;

  for (const r of records) {
    const s = r.itrStatus ?? r.status;
    if (s === 'Open') open += 1;
    else if (s === 'TIn') inTransit += 1;
    else if (s === 'Closed') closed += 1;
    else if (s === 'Cancel Y') cancelled += 1;
  }

  return {
    total: records.length,
    open,
    inTransit,
    closed,
    cancelled,
  };
}

export interface GenericFilterCriteria<T> {
  search?: string;
  searchKeys?: Array<keyof T & string>;
  columnFilters?: Partial<Record<keyof T & string, ColumnFilterValue | string>>;
  sortBy?: (keyof T & string) | 'rowNo' | null;
  sortDir?: 'asc' | 'desc';
  extraPredicate?: (item: T) => boolean;
}

const SEARCH_HAYSTACK_CACHE = new WeakMap<object, Map<string, string[]>>();
const SEARCH_FIELD_SEP = '\u0000';

function getSearchHaystacks<T extends Record<string, unknown>>(
  records: T[],
  keys: Array<keyof T & string>
): string[] {
  const cacheKey = keys.join('\u0001');
  let byKeys = SEARCH_HAYSTACK_CACHE.get(records);
  if (!byKeys) {
    byKeys = new Map<string, string[]>();
    SEARCH_HAYSTACK_CACHE.set(records, byKeys);
  }
  const cached = byKeys.get(cacheKey);
  if (cached) return cached;

  const haystacks = new Array<string>(records.length);
  for (let i = 0; i < records.length; i += 1) {
    const row = records[i];
    let hay = '';
    for (let k = 0; k < keys.length; k += 1) {
      const val = row[keys[k]];
      if (val == null || val === '') continue;
      const str = typeof val === 'string' ? val : String(val);
      if (hay.length > 0) hay += SEARCH_FIELD_SEP;
      hay += str.toLowerCase();
    }
    haystacks[i] = hay;
  }
  byKeys.set(cacheKey, haystacks);
  return haystacks;
}

function rowMatchesSearchKeys<T extends Record<string, unknown>>(
  row: T,
  keys: Array<keyof T & string>,
  q: string
): boolean {
  for (let k = 0; k < keys.length; k += 1) {
    const val = row[keys[k]];
    if (val == null || val === '') continue;
    const str = typeof val === 'string' ? val : String(val);
    if (str.toLowerCase().includes(q)) return true;
  }
  return false;
}

export function filterAndSortGeneric<T extends Record<string, unknown>>(
  records: T[],
  criteria: GenericFilterCriteria<T>
): T[] {
  const q = (criteria.search ?? '').trim().toLowerCase();
  const qCore = stripKnownNumberAffixes(q).toLowerCase();
  const keys = criteria.searchKeys;
  const searchHaystacks = q.length > 0 && keys ? getSearchHaystacks(records, keys) : null;
  const compiledFilters = compileColumnFilters(
    criteria.columnFilters as Partial<Record<string, ColumnFilterValue | string>> | undefined
  );
  const hasFilters = compiledFilters.length > 0;
  const hasPredicate = Boolean(criteria.extraPredicate);
  const hasSearch = q.length > 0;

  // Fast-path: no filtering and no sorting -> return original reference without copying
  if (!hasSearch && !hasPredicate && !hasFilters && !criteria.sortBy) {
    return records;
  }

  // If any active column filter has an empty selection, nothing can match
  for (let i = 0; i < compiledFilters.length; i += 1) {
    if (compiledFilters[i].emptySelection) {
      return [];
    }
  }

  let filtered: T[];
  if (!hasSearch && !hasPredicate && !hasFilters) {
    filtered = records;
  } else {
    filtered = [];
    const extraPredicate = criteria.extraPredicate;

    for (let i = 0; i < records.length; i += 1) {
      const row = records[i];
      if (extraPredicate && !extraPredicate(row)) {
        continue;
      }

      if (hasFilters) {
        let matchedAll = true;
        for (let f = 0; f < compiledFilters.length; f += 1) {
          const cf = compiledFilters[f];
          if (!matchesCompiledColumnFilter(row[cf.colKey], cf)) {
            matchedAll = false;
            break;
          }
        }
        if (!matchedAll) continue;
      }

      if (hasSearch) {
        if (searchHaystacks && keys) {
          const hay = searchHaystacks[i];
          const matched = hay.includes(q) || (qCore.length > 0 && qCore !== q && hay.includes(qCore));
          if (!matched) continue;
          // Exact per-field check keeps a query from matching across two neighboring columns.
          if (q.includes(SEARCH_FIELD_SEP) && !rowMatchesSearchKeys(row, keys, q)) continue;
        } else {
          const targetKeys = keys ?? (Object.keys(row) as Array<keyof T & string>);
          if (
            !rowMatchesSearchKeys(row, targetKeys, q) &&
            !(qCore.length > 0 && qCore !== q && rowMatchesSearchKeys(row, targetKeys, qCore))
          ) {
            continue;
          }
        }
      }

      filtered.push(row);
    }
  }

  if (criteria.sortBy) {
    const key = criteria.sortBy;
    const dir = criteria.sortDir === 'desc' ? -1 : 1;
    const len = filtered.length;
    if (len > 1) {
      const sortAsDate = isDateColumnKey(key);
      if (sortAsDate) {
        const indexed = new Array<{ row: T; dateKey: number; str: string }>(len);
        for (let i = 0; i < len; i += 1) {
          const row = filtered[i];
          const v = row[key];
          const s = v == null ? '' : typeof v === 'string' ? v : String(v);
          indexed[i] = { row, dateKey: parseDateToSortKey(s), str: s };
        }
        indexed.sort((a, b) => {
          const aHas = a.dateKey > 0;
          const bHas = b.dateKey > 0;
          if (aHas && bHas) {
            if (a.dateKey !== b.dateKey) return (a.dateKey - b.dateKey) * dir;
            return ID_NUMERIC_COLLATOR.compare(a.str, b.str) * dir;
          }
          // Always keep empty/unparseable dates below valid dates so newest/oldest real dates are immediately visible
          if (aHas !== bHas) return aHas ? -1 : 1;
          if (a.str === b.str) return 0;
          if (a.str === '') return 1;
          if (b.str === '') return -1;
          return ID_NUMERIC_COLLATOR.compare(a.str, b.str) * dir;
        });
        const sorted = new Array<T>(len);
        for (let i = 0; i < len; i += 1) {
          sorted[i] = indexed[i].row;
        }
        filtered = sorted;
      } else {
        // Pre-extract sort keys once (Schwartzian transform) to avoid O(N log N) property lookups & conversions
        const indexed = new Array<{ row: T; num: number; isNum: boolean; str: string }>(len);
        let allNumeric = true;
        for (let i = 0; i < len; i += 1) {
          const row = filtered[i];
          const v = row[key];
          if (typeof v === 'number') {
            indexed[i] = { row, num: v, isNum: true, str: '' };
          } else {
            allNumeric = false;
            const s = v == null ? '' : typeof v === 'string' ? v : String(v);
            indexed[i] = { row, num: 0, isNum: false, str: s };
          }
        }

        if (allNumeric) {
          indexed.sort((a, b) => (a.num - b.num) * dir);
        } else {
          indexed.sort((a, b) => {
            if (a.isNum && b.isNum) return (a.num - b.num) * dir;
            const as = a.isNum ? String(a.num) : a.str;
            const bs = b.isNum ? String(b.num) : b.str;
            if (as === bs) return 0;
            if (as === '') return 1;
            if (bs === '') return -1;
            return ID_NUMERIC_COLLATOR.compare(as, bs) * dir;
          });
        }

        const sorted = new Array<T>(len);
        for (let i = 0; i < len; i += 1) {
          sorted[i] = indexed[i].row;
        }
        filtered = sorted;
      }
    }
  }

  return filtered;
}

export interface FilterCriteria {
  search: string;
  brand: string;
  warehouse: string;
  reason: string;
  kpiFilter: KpiFilter;
  columnFilters?: Partial<Record<keyof ITRRecord, ColumnFilterValue | string>>;
  sortBy?: keyof ITRRecord | null;
  sortDir?: 'asc' | 'desc';
}

export function filterAndSortRecords(records: ITRRecord[], criteria: FilterCriteria): ITRRecord[] {
  return filterAndSortGeneric(records as unknown as Array<Record<string, unknown>>, {
    search: criteria.search,
    searchKeys: [
      'prepare',
      'filter',
      'storeName',
      'brand',
      'deliveryBrand',
      'dnNumber',
      'awb',
      'driver',
      'policeNum',
      'placeOfDeparture',
      'placeOfArrival',
      'storeEmpOrPax',
      'received',
      'hsf',
      'itrNumber',
      'fromWarehouse',
      'toWarehouse',
      'customerVendorCode',
      'reason',
      'toNumber',
      'iReapToDocNumber',
      'tInNumber',
      'iReapTInDocNumber',
      'remarks',
      'toRemarks',
      'creationTimeInclSecs',
      'updateFullTime',
      'creationDate',
    ],
    columnFilters: criteria.columnFilters as Partial<Record<string, ColumnFilterValue | string>>,
    sortBy: criteria.sortBy as string | null | undefined,
    sortDir: criteria.sortDir,
    extraPredicate: (row) => {
      const r = row as unknown as ITRRecord;
      if (criteria.kpiFilter !== 'ALL' && r.status !== criteria.kpiFilter) return false;
      if (criteria.brand && criteria.brand !== 'ALL' && r.brand !== criteria.brand) return false;
      if (criteria.warehouse && criteria.warehouse !== 'ALL') {
        const hit =
          r.storeName === criteria.warehouse ||
          r.fromWarehouse === criteria.warehouse ||
          r.toWarehouse === criteria.warehouse;
        if (!hit) return false;
      }
      if (criteria.reason && criteria.reason !== 'ALL' && r.reason !== criteria.reason) return false;
      return true;
    },
  }) as unknown as ITRRecord[];
}

export function exportToCsvGeneric<T extends Record<string, unknown>>(
  records: T[],
  columns: GenericColumnDef<T>[]
): string {
  const headers = ['NO', ...columns.map((c) => c.label)];
  const escapeCsv = (val: unknown) => {
    const str = String(val ?? '');
    if (str.includes(',') || str.includes('"') || str.includes('\n')) {
      return `"${str.replace(/"/g, '""')}"`;
    }
    return str;
  };

  const lines = [headers.map(escapeCsv).join(',')];
  records.forEach((rec, idx) => {
    const row = [idx + 1, ...columns.map((c) => rec[c.key])];
    lines.push(row.map(escapeCsv).join(','));
  });
  return lines.join('\n');
}

export function exportRecordsToCsv(records: ITRRecord[]): string {
  return exportToCsvGeneric(records as unknown as Array<Record<string, unknown>>, ITR_COLUMNS as unknown as GenericColumnDef<Record<string, unknown>>[]);
}

export function getSelectedCellRange<T extends { id: string }, K extends string>(
  visibleRows: T[],
  columns: Array<{ key: K }>,
  anchor: CellCoord<K> | null,
  focus: CellCoord<K> | null
): Set<string> {
  const set = new Set<string>();
  if (!anchor || !focus) return set;

  const rowIdxA = visibleRows.findIndex((r) => r.id === anchor.rowId);
  const rowIdxB = visibleRows.findIndex((r) => r.id === focus.rowId);
  const colIdxA = columns.findIndex((c) => c.key === anchor.colKey);
  const colIdxB = columns.findIndex((c) => c.key === focus.colKey);

  if (rowIdxA === -1 || rowIdxB === -1 || colIdxA === -1 || colIdxB === -1) {
    return set;
  }

  const minRow = Math.min(rowIdxA, rowIdxB);
  const maxRow = Math.max(rowIdxA, rowIdxB);
  const minCol = Math.min(colIdxA, colIdxB);
  const maxCol = Math.max(colIdxA, colIdxB);

  for (let r = minRow; r <= maxRow; r += 1) {
    for (let c = minCol; c <= maxCol; c += 1) {
      set.add(`${visibleRows[r].id}::${columns[c].key}`);
    }
  }
  return set;
}

export function formatGridSelectionToTsv<T extends { id: string } & Record<string, unknown>>(
  visibleRows: T[],
  columns: GenericColumnDef<T>[],
  anchor: CellCoord<keyof T & string> | null,
  focus: CellCoord<keyof T & string> | null,
  formatCell?: (col: GenericColumnDef<T>, raw: unknown) => string
): string {
  if (!anchor || !focus) return '';

  const rowIdxA = visibleRows.findIndex((r) => r.id === anchor.rowId);
  const rowIdxB = visibleRows.findIndex((r) => r.id === focus.rowId);
  const colIdxA = columns.findIndex((c) => c.key === anchor.colKey);
  const colIdxB = columns.findIndex((c) => c.key === focus.colKey);

  if (rowIdxA === -1 || rowIdxB === -1 || colIdxA === -1 || colIdxB === -1) {
    return '';
  }

  const minRow = Math.min(rowIdxA, rowIdxB);
  const maxRow = Math.max(rowIdxA, rowIdxB);
  const minCol = Math.min(colIdxA, colIdxB);
  const maxCol = Math.max(colIdxA, colIdxB);

  const lines: string[] = [];
  for (let r = minRow; r <= maxRow; r += 1) {
    const row = visibleRows[r];
    const cells: string[] = [];
    for (let c = minCol; c <= maxCol; c += 1) {
      const col = columns[c];
      const raw = row[col.key];
      if (col.type === 'decimal') {
        const num = Number(raw ?? 0);
        cells.push(num === 0 ? '' : formatDecimalQty(num));
      } else if (col.type === 'number') {
        const num = Number(raw ?? 0);
        cells.push(num === 0 ? '' : String(raw ?? ''));
      } else {
        const text = formatCell ? formatCell(col, raw) : String(raw ?? '');
        cells.push(text.replace(/\t/g, ' ').replace(/\r?\n/g, ' '));
      }
    }
    lines.push(cells.join('\t'));
  }

  return lines.join('\n');
}

export function paginateRecords<T>(items: T[], page: number, pageSize: number): {
  slice: T[];
  totalPages: number;
  currentPage: number;
  startIndex: number;
  endIndex: number;
} {
  const safeSize = Math.max(1, pageSize);
  const totalPages = Math.max(1, Math.ceil(items.length / safeSize));
  const currentPage = Math.min(Math.max(1, page), totalPages);
  const start = (currentPage - 1) * safeSize;
  const slice = items.slice(start, start + safeSize);
  return {
    slice,
    totalPages,
    currentPage,
    startIndex: items.length === 0 ? 0 : start + 1,
    endIndex: start + slice.length,
  };
}

export function formatDecimalQty(val: number): string {
  return Number.isFinite(val) ? val.toFixed(2) : '0.00';
}

export function parseDecimal(raw: string): number {
  const cleaned = raw.replace(/,/g, '').trim();
  if (!cleaned) return 0;
  const n = Number.parseFloat(cleaned);
  return Number.isFinite(n) ? n : 0;
}

// ============================================================================
// Delimited Text Parser (Tab / Comma / Semicolon)
// Preserves leading/middle/trailing empty columns and completely empty rows!
// ============================================================================

export function parseDelimitedText(raw: string): string[][] {
  if (!raw) return [];
  const normalized = raw.includes('\r') ? raw.replace(/\r\n/g, '\n').replace(/\r/g, '\n') : raw;
  // Clipboard data from Excel/Sheets typically ends with a single trailing newline
  const body = normalized.endsWith('\n') ? normalized.slice(0, -1) : normalized;
  if (body === '' || (!body.includes('\n') && !body.includes('\t') && body.trim() === '')) {
    return [];
  }

  const hasTabs = body.includes('\t');
  let delimiter = '\t';
  if (!hasTabs) {
    // Sample first 4KB for fast delimiter detection on huge files
    const sample = body.length > 4096 ? body.slice(0, 4096) : body;
    let commaCount = 0;
    let semiCount = 0;
    for (let i = 0; i < sample.length; i += 1) {
      const c = sample.charCodeAt(i);
      if (c === 44) commaCount += 1;
      else if (c === 59) semiCount += 1;
    }
    delimiter = semiCount > commaCount ? ';' : ',';
  }

  // Fast path: no double quotes in payload (99% of Excel/SAP pastes)
  if (!body.includes('"')) {
    const rawLines = body.split('\n');
    const rows: string[][] = new Array(rawLines.length);
    for (let i = 0; i < rawLines.length; i += 1) {
      const cols = rawLines[i].split(delimiter);
      for (let c = 0; c < cols.length; c += 1) {
        const val = cols[c];
        if (val.length > 0 && (val.charCodeAt(0) <= 32 || val.charCodeAt(val.length - 1) <= 32)) {
          cols[c] = val.trim();
        }
      }
      rows[i] = cols;
    }
    return normalizeScientificMatrix(rows);
  }

  const rows: string[][] = [];
  let currentRow: string[] = [];
  let cellParts: string[] = [];
  let segStart = 0;
  let inQuotes = false;
  const delimCode = delimiter.charCodeAt(0);
  const len = body.length;

  const flushCell = (endIdx: number) => {
    const rawCell =
      cellParts.length === 0
        ? body.slice(segStart, endIdx)
        : cellParts.join('') + body.slice(segStart, endIdx);
    cellParts.length = 0;
    const trimmed =
      rawCell.length > 0 &&
      (rawCell.charCodeAt(0) <= 32 || rawCell.charCodeAt(rawCell.length - 1) <= 32)
        ? rawCell.trim()
        : rawCell;
    currentRow.push(trimmed);
  };

  for (let i = 0; i < len; i += 1) {
    const code = body.charCodeAt(i);

    if (code === 34) {
      // '"'
      if (inQuotes && i + 1 < len && body.charCodeAt(i + 1) === 34) {
        if (i > segStart) cellParts.push(body.slice(segStart, i));
        cellParts.push('"');
        i += 1;
        segStart = i + 1;
      } else {
        if (i > segStart) cellParts.push(body.slice(segStart, i));
        inQuotes = !inQuotes;
        segStart = i + 1;
      }
    } else if (!inQuotes && code === delimCode) {
      flushCell(i);
      segStart = i + 1;
    } else if (!inQuotes && code === 10) {
      // '\n'
      flushCell(i);
      rows.push(currentRow);
      currentRow = [];
      segStart = i + 1;
    }
  }
  flushCell(len);
  rows.push(currentRow);

  return normalizeScientificMatrix(rows);
}

// ============================================================================
// Row Mappers for All Templates (Header-Aware + Positional Fallback)
// ============================================================================

function matchHeaders<T>(
  firstRow: string[],
  columns: GenericColumnDef<T>[],
  extraAliases: Record<string, keyof T & string> = {},
  totalRows = 1
) {
  const multiMap = new Map<string, Array<keyof T & string>>();
  const pushKey = (token: string, key: keyof T & string) => {
    const clean = token.trim().toLowerCase();
    if (!clean) return;
    const list = multiMap.get(clean);
    if (list) {
      if (!list.includes(key)) list.push(key);
    } else {
      multiMap.set(clean, [key]);
    }
  };
  for (const col of columns) {
    if (col.label.trim().length > 0) {
      pushKey(col.label, col.key);
    }
    pushKey(col.key, col.key);
  }
  for (const [alias, key] of Object.entries(extraAliases)) {
    pushKey(alias, key);
  }

  const seenCounts = new Map<string, number>();
  const matched = firstRow.map((h) => {
    const token = h.trim().toLowerCase();
    if (!token) return null;
    const candidates = multiMap.get(token);
    if (!candidates || candidates.length === 0) return null;
    const idx = seenCounts.get(token) ?? 0;
    seenCounts.set(token, idx + 1);
    return candidates[Math.min(idx, candidates.length - 1)] ?? null;
  });
  const hitCount = matched.filter(Boolean).length;
  const nonEmptyCells = firstRow.filter((h) => h.trim().length > 0).length;
  const hasHeader = hitCount >= 2 || (totalRows > 1 && nonEmptyCells === 1 && hitCount === 1);
  return { matched, hasHeader };
}

export function buildRowsFromPastedCells<T extends object>(
  columns: GenericColumnDef<T>[],
  cellMaps: Array<Record<string, string>>,
  baseDefaults: (rowNo: number) => Omit<T, 'id'>,
  startingRowNo = 1
): Array<Omit<T, 'id'>> {
  const colByKey = new Map(columns.map((c) => [c.key, c]));

  return cellMaps.map((cellMap, idx) => {
    const rec = baseDefaults(startingRowNo + idx);
    for (const [key, rawVal] of Object.entries(cellMap)) {
      const col = colByKey.get(key as keyof T & string);
      if (!col || col.editable === false) continue;
      if (col.type === 'decimal' || col.type === 'number') {
        (rec as Record<string, unknown>)[key] = parseDecimal(rawVal);
      } else if (col.type === 'status') {
        (rec as Record<string, unknown>)[key] = normalizeStatus(rawVal);
      } else {
        (rec as Record<string, unknown>)[key] = rawVal;
      }
    }
    return rec;
  });
}

export function createEmptyITRDefaults(rowNo: number, nowIso: string = new Date().toISOString()): Omit<ITRRecord, 'id'> {
  return {
    rowNo,
    prepare: '',
    filter: '',
    storeName: '',
    customerVendorCode: '',
    dateCopy: '',
    datePicking: '',
    postingDate: '',
    dateOfUpdate: '',
    dueDate: '',
    generationTime: '',
    brand: '',
    ...EMPTY_DELIVERY_TRACKING_DEFAULTS,
    itrNumber: '',
    itrDate: '',
    reason: '',
    fromWarehouse: '',
    toWarehouse: '',
    itrQty: 0,
    totalQty: 0,
    toNumber: '',
    iReapToDocNumber: '',
    toStatusCancel: '',
    tOutDate: '',
    tOutQty: 0,
    tInNumber: '',
    iReapTInDocNumber: '',
    tInStatusCancel: '',
    tInDate: '',
    tInQty: 0,
    status: '',
    remarks: '',
    toRemarks: '',
    creationTimeInclSecs: '',
    updateFullTime: '',
    cancelationDate: '',
    creationDate: '',
    dateOfReporting: '',
    documentDate: '',
    updatedAt: nowIso,
  };
}

export function createEmptyITRReportDefaults(
  rowNo: number,
  nowIso: string = new Date().toISOString()
): Omit<ITRReportRecord, 'id'> {
  return {
    rowNo,
    brand: '',
    itrNumber: '',
    itrStatus: '',
    itrDate: '',
    fromWh: '',
    toWh: '',
    reason: '',
    itrQty: 0,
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
    updatedAt: nowIso,
  };
}

export function createEmptyPoReportDefaults(
  rowNo: number,
  nowIso: string = new Date().toISOString()
): Omit<PoReportRecord, 'id'> {
  return {
    rowNo,
    prepare: '',
    filter: '',
    storeName: '',
    customerVendorCode: '',
    dateCopy: '',
    datePicking: '',
    postingDate: '',
    dateOfUpdate: '',
    dueDate: '',
    generationTime: '',
    brand: '',
    ...EMPTY_DELIVERY_TRACKING_DEFAULTS,
    storeCode: '',
    poGps: '',
    poStatus: '',
    poStatusCancel: '',
    poDate: '',
    poQty: 0,
    poRemarks: '',
    soYuna: '',
    soStatus: '',
    soStatusCancel: '',
    soDate: '',
    soQty: 0,
    soRemarks: '',
    doYuna: '',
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
    toDate: '',
    toQty: 0,
    tiNumber: '',
    iReapTiDocNumber: '',
    tiDate: '',
    tiQty: 0,
    toReturNumber: '',
    iReapToReturDocNumber: '',
    toReturDate: '',
    toReturQty: 0,
    reason: '',
    tiReturNumber: '',
    tiReturDate: '',
    tiReturQty: 0,
    updatedAt: nowIso,
  };
}

export function createEmptyItrListDefaults(
  rowNo: number,
  nowIso: string = new Date().toISOString()
): Omit<ItrListRecord, 'id'> {
  return {
    rowNo,
    dateCopy: '',
    documentNumber: '',
    postingDate: '',
    dateOfUpdate: '',
    dueDate: '',
    generationTime: '',
    filter: '',
    toWarehouseCode: '',
    storeName: '',
    customerVendorCode: '',
    totalQuantity: 0,
    remarks: '',
    documentStatus: '',
    updatedAt: nowIso,
  };
}

export function createEmptyStoreDefaults(): Omit<StoreItem, 'id'> {
  return {
    warehouseCode: '',
    warehouseName: '',
    street: '',
    block: '',
    zipCode: '',
    city: '',
    county: '',
    country: '',
    state: '',
    location: '',
    buildingFloorRoom: '',
    defaultBinInternalNumber: '',
    inactive: '',
    warehouseType: '',
    taxOffice: '',
    addressName2: '',
    addressName3: '',
    businessPartnerCode: '',
    storePhoneNumber: '',
    closeDate1: '',
    closeDate2: '',
    sqm: '',
    staff: '',
    openStore: '',
    conceptStore: '',
    channel: '',
    creationDateHistory: '',
  };
}

export function createEmptySoWholesaleDefaults(
  rowNo: number,
  nowIso: string = new Date().toISOString()
): Omit<SoWholesaleRecord, 'id'> {
  return {
    rowNo,
    brand: '',
    customerCode: '',
    customerName: '',
    soNumber: '',
    soStatus: '',
    soStatusCancel: '',
    refNumber: '',
    soDate: '',
    soQty: 0,
    remarksSo: '',
    doNumber: '',
    doStatus: '',
    doStatusCancel: '',
    doDate: '',
    doQty: 0,
    remarksDelivery: '',
    updatedAt: nowIso,
  };
}

const LEGACY_ITR_HEADER_COLUMNS: GenericColumnDef<ITRRecord>[] = [
  ...ITR_GPS_COLUMNS,
  { key: 'prepare', label: 'Prepare', group: 'PREPARATION & TRACKING', width: 90, editable: true },
  { key: 'dateCopy', label: 'Date copy', group: 'PREPARATION & TRACKING', width: 98, type: 'date', editable: true },
  { key: 'datePicking', label: 'Date picking', group: 'PREPARATION & TRACKING', width: 102, type: 'date', editable: true },
  { key: 'brand', label: 'Brand', group: 'INVENTORY & TRANSFER', width: 135, editable: true },
  ...(DELIVERY_TRACKING_COLUMNS as GenericColumnDef<ITRRecord>[]),
  { key: 'itrDate', label: 'ITR Date', group: 'INVENTORY & TRANSFER', width: 98, type: 'date', editable: true },
  { key: 'reason', label: 'Reason', group: 'INVENTORY & TRANSFER', width: 145, editable: true },
  { key: 'fromWarehouse', label: 'From WH', group: 'INVENTORY & TRANSFER', width: 110, editable: true },
  { key: 'toWarehouse', label: 'To WH', group: 'INVENTORY & TRANSFER', width: 110, editable: true },
  { key: 'itrQty', label: 'ITR Qty', group: 'INVENTORY & TRANSFER', width: 90, type: 'decimal', editable: true },
  { key: 'toNumber', label: 'TO Number', group: 'SJ KELUAR (TOUT)', width: 115, editable: true },
  { key: 'iReapToDocNumber', label: 'iReap TO Doc Number', group: 'SJ KELUAR (TOUT)', width: 195, editable: true },
  { key: 'toStatusCancel', label: 'TO Status Cancel', group: 'SJ KELUAR (TOUT)', width: 118, editable: true },
  { key: 'tOutDate', label: 'TO Date', group: 'SJ KELUAR (TOUT)', width: 98, type: 'date', editable: true },
  { key: 'tOutQty', label: 'TO Qty', group: 'SJ KELUAR (TOUT)', width: 90, type: 'decimal', editable: true },
  { key: 'tInNumber', label: 'TIn Number', group: 'SJ MASUK (TIN)', width: 115, editable: true },
  { key: 'iReapTInDocNumber', label: 'iReap TIn Doc Number', group: 'SJ MASUK (TIN)', width: 195, editable: true },
  { key: 'tInStatusCancel', label: 'TIn Status Cancel', group: 'SJ MASUK (TIN)', width: 118, editable: true },
  { key: 'tInDate', label: 'TIn Date', group: 'SJ MASUK (TIN)', width: 98, type: 'date', editable: true },
  { key: 'tInQty', label: 'TIn Qty', group: 'SJ MASUK (TIN)', width: 90, type: 'decimal', editable: true },
  { key: 'status', label: 'ITR Status', group: 'STATUS & REMARKS', width: 105, type: 'status', editable: true },
  { key: 'remarks', label: 'ITR Remarks', group: 'STATUS & REMARKS', width: 200, editable: true },
  { key: 'toRemarks', label: 'TO Remarks', group: 'STATUS & REMARKS', width: 200, editable: true },
];

export function mapParsedRowsToITR(
  rows: string[][],
  startingRowNo: number,
  nowIso: string = new Date().toISOString(),
  columns: GenericColumnDef<ITRRecord>[] = ITR_COLUMNS
): Omit<ITRRecord, 'id'>[] {
  if (rows.length === 0) return [];
  const { matched, hasHeader } = matchHeaders(
    rows[0],
    LEGACY_ITR_HEADER_COLUMNS,
    {
      wh: 'filter',
      'nama toko': 'storeName',
      itr: 'itrNumber',
      'itr number': 'itrNumber',
      'doc number': 'itrNumber',
      'from warehouse': 'fromWarehouse',
      'to warehouse': 'toWarehouse',
      'customer/vendor': 'customerVendorCode',
      status: 'status',
      remarks: 'remarks',
      'tout number': 'toNumber',
      'tout date': 'tOutDate',
      'tout qty': 'tOutQty',
      'tin qty': 'tInQty',
      qty: 'itrQty',
      'creation time - incl. secs': 'creationTimeInclSecs',
      'cancellation date': 'cancelationDate',
    },
    rows.length
  );

  const dataRows = hasHeader ? rows.slice(1) : rows;
  const fallbackOrder = columns.map((c) => c.key);
  const fallbackLen = fallbackOrder.length;
  const result: Array<Omit<ITRRecord, 'id'>> = new Array(dataRows.length);

  for (let idx = 0; idx < dataRows.length; idx += 1) {
    const cells = dataRows[idx];
    const rec = createEmptyITRDefaults(startingRowNo + idx, nowIso);
    const startOffset =
      !hasHeader && cells.length > fallbackLen && /^\d+$/.test(cells[0] ?? '') ? 1 : 0;

    for (let c = startOffset; c < cells.length; c += 1) {
      const targetKey = hasHeader ? matched[c] : fallbackOrder[c - startOffset];
      if (!targetKey) continue;
      const cell = cells[c];
      if (
        targetKey === 'itrQty' ||
        targetKey === 'totalQty' ||
        targetKey === 'tOutQty' ||
        targetKey === 'tInQty'
      ) {
        rec[targetKey] = parseDecimal(cell);
      } else if (targetKey === 'status') {
        rec.status = normalizeStatus(cell);
      } else if (targetKey !== 'rowNo' && targetKey !== 'updatedAt' && targetKey !== 'id') {
        (rec as Record<string, unknown>)[targetKey] = cell;
      }
    }

    if (!rec.toWarehouse && rec.storeName) rec.toWarehouse = rec.storeName;
    if (!rec.itrDate && rec.dateCopy) rec.itrDate = rec.dateCopy;
    if (rec.brand.trim().length > 0 && rec.deliveryBrand.trim().length === 0) {
      rec.deliveryBrand = rec.brand;
    }
    result[idx] = rec;
  }
  return result;
}

export function mapParsedRowsToITRReport(
  rows: string[][],
  startingRowNo: number,
  nowIso: string = new Date().toISOString()
): Omit<ITRReportRecord, 'id'>[] {
  if (rows.length === 0) return [];
  const { matched, hasHeader } = matchHeaders(
    rows[0],
    ITR_REPORT_COLUMNS,
    {
      status: 'itrStatus',
      'from warehouse': 'fromWh',
      'to warehouse': 'toWh',
      'tout number': 'toNumber',
      'tout date': 'toDate',
      'tout qty': 'toQty',
      'tin number': 'tInNumber',
      'tin date': 'tInDate',
      'tin qty': 'tInQty',
      remarks: 'itrRemarks',
    },
    rows.length
  );

  const dataRows = hasHeader ? rows.slice(1) : rows;
  const fallbackOrder = ITR_REPORT_COLUMNS.map((c) => c.key);
  const fallbackLen = fallbackOrder.length;
  const result: Array<Omit<ITRReportRecord, 'id'>> = new Array(dataRows.length);

  for (let idx = 0; idx < dataRows.length; idx += 1) {
    const cells = dataRows[idx];
    const rec = createEmptyITRReportDefaults(startingRowNo + idx, nowIso);
    const startOffset =
      !hasHeader && cells.length > fallbackLen && /^\d+$/.test(cells[0] ?? '') ? 1 : 0;

    for (let c = startOffset; c < cells.length; c += 1) {
      const targetKey = hasHeader ? matched[c] : fallbackOrder[c - startOffset];
      if (!targetKey) continue;
      const cell = cells[c];
      if (targetKey === 'itrQty' || targetKey === 'toQty' || targetKey === 'tInQty') {
        rec[targetKey] = parseDecimal(cell);
      } else if (targetKey === 'itrStatus') {
        rec.itrStatus = normalizeStatus(cell);
      } else if (targetKey !== 'rowNo' && targetKey !== 'updatedAt' && targetKey !== 'id') {
        (rec as Record<string, unknown>)[targetKey] = cell;
      }
    }

    result[idx] = rec;
  }
  return result;
}

export function mapParsedRowsToSoWholesale(
  rows: string[][],
  startingRowNo: number,
  nowIso: string = new Date().toISOString()
): Omit<SoWholesaleRecord, 'id'>[] {
  if (rows.length === 0) return [];
  const { matched, hasHeader } = matchHeaders(
    rows[0],
    SO_WHOLESALE_COLUMNS,
    {
      'customer cod': 'customerCode',
      'cust code': 'customerCode',
      'cust name': 'customerName',
      'so numb': 'soNumber',
      'so num': 'soNumber',
      'so stat': 'soStatus',
      'so status canc': 'soStatusCancel',
      'ref num': 'refNumber',
      'ref no': 'refNumber',
      'so da': 'soDate',
      'qty so': 'soQty',
      'so remarks': 'remarksSo',
      'do numb': 'doNumber',
      'do num': 'doNumber',
      'do stat': 'doStatus',
      'do status canc': 'doStatusCancel',
      'do da': 'doDate',
      'qty delivery': 'doQty',
      'delivery remarks': 'remarksDelivery',
      'do remarks': 'remarksDelivery',
      'remarks do': 'remarksDelivery',
    },
    rows.length
  );

  const dataRows = hasHeader ? rows.slice(1) : rows;
  const fallbackOrder = SO_WHOLESALE_COLUMNS.map((c) => c.key);
  const fallbackLen = fallbackOrder.length;
  const result: Array<Omit<SoWholesaleRecord, 'id'>> = new Array(dataRows.length);

  for (let idx = 0; idx < dataRows.length; idx += 1) {
    const cells = dataRows[idx];
    const rec = createEmptySoWholesaleDefaults(startingRowNo + idx, nowIso);
    const startOffset =
      !hasHeader && cells.length > fallbackLen && /^\d+$/.test(cells[0] ?? '') ? 1 : 0;

    for (let c = startOffset; c < cells.length; c += 1) {
      const targetKey = hasHeader ? matched[c] : fallbackOrder[c - startOffset];
      if (!targetKey) continue;
      const cell = cells[c];
      if (targetKey === 'soQty' || targetKey === 'doQty') {
        rec[targetKey] = parseDecimal(cell);
      } else if (targetKey === 'soStatus' || targetKey === 'doStatus') {
        rec[targetKey] = normalizeStatus(cell);
      } else if (targetKey !== 'rowNo' && targetKey !== 'updatedAt' && targetKey !== 'id') {
        (rec as Record<string, unknown>)[targetKey] = cell;
      }
    }

    result[idx] = rec;
  }
  return result;
}

const PO_REPORT_HEADER_COLUMNS: GenericColumnDef<PoReportRecord>[] = [
  ...PO_REPORT_COLUMNS,
  { key: 'prepare', label: 'Prepare', group: 'PREPARATION & TRACKING', width: 90, editable: true },
  { key: 'dateCopy', label: 'Date copy', group: 'PREPARATION & TRACKING', width: 98, type: 'date', editable: true },
  { key: 'datePicking', label: 'Date picking', group: 'PREPARATION & TRACKING', width: 102, type: 'date', editable: true },
  ...INTERCOMPANY_COLUMNS,
  ...(DELIVERY_TRACKING_COLUMNS as GenericColumnDef<PoReportRecord>[]),
];

export function mapParsedRowsToPoReport(
  rows: string[][],
  startingRowNo: number,
  prefer41Cols = false,
  nowIso: string = new Date().toISOString()
): Omit<PoReportRecord, 'id'>[] {
  if (rows.length === 0) return [];
  const { matched, hasHeader } = matchHeaders(
    rows[0],
    PO_REPORT_HEADER_COLUMNS,
    {
      wh: 'filter',
      'nama toko': 'storeName',
      'doc number': 'soYuna',
      'customer/vendor': 'customerVendorCode',
      'ireap ti doc number': 'iReapTiDocNumber',
      'ireap to retur doc number': 'iReapToReturDocNumber',
    },
    rows.length
  );

  const dataRows = hasHeader ? rows.slice(1) : rows;
  const cols13 = PO_REPORT_COLUMNS.map((c) => c.key);
  const cols41 = INTERCOMPANY_COLUMNS.map((c) => c.key);
  const cols50Legacy: Array<keyof PoReportRecord & string> = [
    'prepare',
    'filter',
    'storeName',
    'dateCopy',
    'datePicking',
    'postingDate',
    'dateOfUpdate',
    'dueDate',
    'generationTime',
    ...cols41,
  ];
  const cols72Legacy: Array<keyof PoReportRecord & string> = [
    'prepare',
    'filter',
    'storeName',
    'dateCopy',
    'datePicking',
    'postingDate',
    'dateOfUpdate',
    'dueDate',
    'generationTime',
    'brand',
    'soYuna',
    ...(DELIVERY_TRACKING_COLUMNS.map((c) => c.key) as Array<keyof PoReportRecord & string>),
    ...cols41.slice(1).filter((k) => k !== 'soYuna'),
  ];

  const numericKeys = new Set<keyof PoReportRecord>([
    'poQty',
    'soQty',
    'doQty',
    'grpoQty',
    'toQty',
    'tiQty',
    'toReturQty',
    'tiReturQty',
  ]);

  let maxRowLen = 0;
  for (let i = 0; i < dataRows.length; i += 1) {
    if (dataRows[i].length > maxRowLen) maxRowLen = dataRows[i].length;
  }

  const fallbackOrder = prefer41Cols
    ? cols41
    : maxRowLen <= cols13.length + 1
      ? cols13
      : maxRowLen <= 42
        ? cols41
        : maxRowLen <= 51
          ? cols50Legacy
          : cols72Legacy;

  const result: Array<Omit<PoReportRecord, 'id'>> = new Array(dataRows.length);

  for (let idx = 0; idx < dataRows.length; idx += 1) {
    const cells = dataRows[idx];
    const rec = createEmptyPoReportDefaults(startingRowNo + idx, nowIso);

    const startOffset =
      !hasHeader &&
      (cells.length === cols13.length + 1 ||
        cells.length === 42 ||
        cells.length === 51 ||
        cells.length === cols72Legacy.length + 1) &&
      /^\d+$/.test(cells[0] ?? '')
        ? 1
        : 0;

    for (let c = startOffset; c < cells.length; c += 1) {
      const targetKey = hasHeader ? matched[c] : fallbackOrder[c - startOffset];
      if (!targetKey) continue;
      const cell = cells[c];
      if (numericKeys.has(targetKey)) {
        (rec as Record<string, unknown>)[targetKey] = parseDecimal(cell);
      } else if (targetKey !== 'rowNo' && targetKey !== 'updatedAt' && targetKey !== 'id') {
        (rec as Record<string, unknown>)[targetKey] = cell;
      }
    }

    if (!prefer41Cols && rec.brand.trim().length > 0 && rec.deliveryBrand.trim().length === 0) {
      rec.deliveryBrand = rec.brand;
    }

    result[idx] = rec;
  }
  return result;
}

export function mapParsedRowsToItrList(
  rows: string[][],
  startingRowNo: number,
  nowIso: string = new Date().toISOString()
): Omit<ItrListRecord, 'id'>[] {
  if (rows.length === 0) return [];
  const { matched, hasHeader } = matchHeaders(
    rows[0],
    ITR_LIST_COLUMNS,
    {
      'doc number': 'documentNumber',
      'doc num': 'documentNumber',
      'to warehouse': 'toWarehouseCode',
      'nama toko': 'storeName',
      'total qty': 'totalQuantity',
      status: 'documentStatus',
    },
    rows.length
  );

  const dataRows = hasHeader ? rows.slice(1) : rows;
  const fallbackOrder = ITR_LIST_COLUMNS.map((c) => c.key);
  const fallbackLen = fallbackOrder.length;
  const result: Array<Omit<ItrListRecord, 'id'>> = new Array(dataRows.length);

  for (let idx = 0; idx < dataRows.length; idx += 1) {
    const cells = dataRows[idx];
    const rec = createEmptyItrListDefaults(startingRowNo + idx, nowIso);
    const startOffset =
      !hasHeader && cells.length > fallbackLen && /^\d+$/.test(cells[0] ?? '') ? 1 : 0;

    for (let c = startOffset; c < cells.length; c += 1) {
      const targetKey = hasHeader ? matched[c] : fallbackOrder[c - startOffset];
      if (!targetKey) continue;
      const cell = cells[c];
      if (targetKey === 'totalQuantity') {
        rec.totalQuantity = parseDecimal(cell);
      } else if (targetKey !== 'rowNo' && targetKey !== 'updatedAt' && targetKey !== 'id') {
        (rec as Record<string, unknown>)[targetKey] = cell;
      }
    }

    result[idx] = rec;
  }
  return result;
}

export function mapParsedRowsToStores(rows: string[][]): Omit<StoreItem, 'id'>[] {
  if (rows.length === 0) return [];
  const { matched, hasHeader } = matchHeaders(
    rows[0],
    STORE_COLUMNS,
    {
      'kode store': 'warehouseCode',
      warehouse: 'warehouseCode',
      'whs code': 'warehouseCode',
      'store name': 'warehouseName',
      'nama toko': 'warehouseName',
      'whs name': 'warehouseName',
      kota: 'city',
      filter: 'warehouseType',
    },
    rows.length
  );

  const dataRows = hasHeader ? rows.slice(1) : rows;
  const fallbackOrder = STORE_COLUMNS.map((c) => c.key);
  const fallbackLen = fallbackOrder.length;
  const result: Array<Omit<StoreItem, 'id'>> = new Array(dataRows.length);

  for (let idx = 0; idx < dataRows.length; idx += 1) {
    const cells = dataRows[idx];
    const item = createEmptyStoreDefaults();
    const startOffset =
      !hasHeader && cells.length > fallbackLen && /^\d+$/.test(cells[0] ?? '') ? 1 : 0;

    for (let c = startOffset; c < cells.length; c += 1) {
      const targetKey = hasHeader ? matched[c] : fallbackOrder[c - startOffset];
      if (!targetKey || targetKey === 'id') continue;
      (item as Record<string, unknown>)[targetKey] = cells[c];
    }

    result[idx] = item;
  }
  return result;
}

// ============================================================================
// Pure Cross-Template 1-Way Linking & Derivation Rules
// ============================================================================

// WeakMap-cached lookup indexes keyed by immutable table array reference
// Makes single-row edits O(1) instead of rebuilding 30,000+ entry Maps on every keystroke/commit
const storeByWhCodeCache = new WeakMap<readonly StoreItem[], Map<string, StoreItem>>();
const itrListByDocCache = new WeakMap<readonly ItrListRecord[], Map<string, ItrListRecord>>();
const itrReportByToCache = new WeakMap<readonly ITRReportRecord[], Map<string, ITRReportRecord>>();
const intercompanyByToCache = new WeakMap<readonly PoReportRecord[], Map<string, PoReportRecord>>();
const soWholesaleIndexCache = new WeakMap<
  readonly SoWholesaleRecord[],
  {
    bySo: Map<string, SoWholesaleRecord>;
    byDo: Map<string, SoWholesaleRecord>;
    byRef: Map<string, SoWholesaleRecord>;
  }
>();

function getStoreByWhCodeMap(stores: StoreItem[]): Map<string, StoreItem> {
  const cached = storeByWhCodeCache.get(stores);
  if (cached) return cached;
  const whMap = new Map<string, StoreItem>();
  for (let i = 0; i < stores.length; i += 1) {
    const s = stores[i];
    const code = s.warehouseCode.trim().toUpperCase();
    if (code) whMap.set(code, s);
  }
  storeByWhCodeCache.set(stores, whMap);
  return whMap;
}

function getItrListByDocMap(itrListRecords: ItrListRecord[]): Map<string, ItrListRecord> {
  const cached = itrListByDocCache.get(itrListRecords);
  if (cached) return cached;
  const listMap = new Map<string, ItrListRecord>();
  for (let i = 0; i < itrListRecords.length; i += 1) {
    const row = itrListRecords[i];
    const docNo = row.documentNumber.trim();
    if (docNo) listMap.set(docNo, row);
  }
  itrListByDocCache.set(itrListRecords, listMap);
  return listMap;
}

function getItrReportByToMap(reportRecords: ITRReportRecord[]): Map<string, ITRReportRecord> {
  const cached = itrReportByToCache.get(reportRecords);
  if (cached) return cached;
  const reportByTo = new Map<string, ITRReportRecord>();
  for (let i = 0; i < reportRecords.length; i += 1) {
    const r = reportRecords[i];
    const to = r.toNumber.trim();
    if (to) reportByTo.set(to, r);
  }
  itrReportByToCache.set(reportRecords, reportByTo);
  return reportByTo;
}

function getIntercompanyByToMap(icRecords: PoReportRecord[]): Map<string, PoReportRecord> {
  const cached = intercompanyByToCache.get(icRecords);
  if (cached) return cached;
  const icByTo = new Map<string, PoReportRecord>();
  for (let i = 0; i < icRecords.length; i += 1) {
    const ic = icRecords[i];
    const to = ic.toNumber.trim();
    if (to) icByTo.set(to, ic);
  }
  intercompanyByToCache.set(icRecords, icByTo);
  return icByTo;
}

function getSoWholesaleIndex(wholesaleRecords: SoWholesaleRecord[]) {
  const cached = soWholesaleIndexCache.get(wholesaleRecords);
  if (cached) return cached;
  const bySo = new Map<string, SoWholesaleRecord>();
  const byDo = new Map<string, SoWholesaleRecord>();
  const byRef = new Map<string, SoWholesaleRecord>();
  for (let i = 0; i < wholesaleRecords.length; i += 1) {
    const ws = wholesaleRecords[i];
    const soNo = ws.soNumber.trim();
    if (soNo) bySo.set(soNo, ws);
    const doNo = ws.doNumber.trim();
    if (doNo) byDo.set(doNo, ws);
    const refNo = ws.refNumber.trim();
    if (refNo && !byRef.has(refNo)) byRef.set(refNo, ws);
  }
  const idx = { bySo, byDo, byRef };
  soWholesaleIndexCache.set(wholesaleRecords, idx);
  return idx;
}

/**
 * Rule: Store Name (Master Warehouse) -> ITR
 * - To WH === Warehouse Code => fills Store Name with Warehouse Name
 * - From WH === Warehouse Code => fills Filter with Warehouse Name
 */
export function syncStoresToItr(
  itrRecords: ITRRecord[],
  stores: StoreItem[]
): { updatedRecords: ITRRecord[]; syncedCount: number } {
  if (itrRecords.length === 0 || stores.length === 0) {
    return { updatedRecords: itrRecords, syncedCount: 0 };
  }
  const whMap = getStoreByWhCodeMap(stores);
  if (whMap.size === 0) return { updatedRecords: itrRecords, syncedCount: 0 };

  let syncedCount = 0;
  let updatedRecords: ITRRecord[] | null = null;

  for (let i = 0; i < itrRecords.length; i += 1) {
    const rec = itrRecords[i];
    const toCode = rec.toWarehouse.trim().toUpperCase();
    const fromCode = rec.fromWarehouse.trim().toUpperCase();
    const toStore = toCode ? whMap.get(toCode) : undefined;
    const fromStore = fromCode ? whMap.get(fromCode) : undefined;

    const nextStoreName =
      toStore && toStore.warehouseName && rec.storeName !== toStore.warehouseName
        ? toStore.warehouseName
        : rec.storeName;
    const nextFilter =
      fromStore && fromStore.warehouseName && rec.filter !== fromStore.warehouseName
        ? fromStore.warehouseName
        : rec.filter;

    if (nextStoreName !== rec.storeName || nextFilter !== rec.filter) {
      if (!updatedRecords) updatedRecords = itrRecords.slice();
      updatedRecords[i] = { ...rec, storeName: nextStoreName, filter: nextFilter };
      syncedCount += 1;
    }
  }

  return { updatedRecords: updatedRecords ?? itrRecords, syncedCount };
}

/**
 * Rule: List of SO / ITR -> ITR (matched by Document Number === ITR Number)
 * Fills Filter (unless From WH already matches a Master Store Name) + Posting Date..Generation Time
 */
export function syncItrListToItr(
  itrRecords: ITRRecord[],
  itrListRecords: ItrListRecord[],
  stores: StoreItem[] = []
): { updatedRecords: ITRRecord[]; syncedCount: number } {
  if (itrRecords.length === 0 || itrListRecords.length === 0) {
    return { updatedRecords: itrRecords, syncedCount: 0 };
  }
  const listMap = getItrListByDocMap(itrListRecords);
  if (listMap.size === 0) return { updatedRecords: itrRecords, syncedCount: 0 };

  const whMap = stores.length > 0 ? getStoreByWhCodeMap(stores) : null;

  let syncedCount = 0;
  let updatedRecords: ITRRecord[] | null = null;

  for (let i = 0; i < itrRecords.length; i += 1) {
    const rec = itrRecords[i];
    const match = listMap.get(rec.itrNumber.trim());
    if (!match) continue;

    const fromMatchedWh = whMap ? whMap.has(rec.fromWarehouse.trim().toUpperCase()) : false;
    const nextFilter = fromMatchedWh ? rec.filter : match.filter || rec.filter;

    if (
      nextFilter !== rec.filter ||
      match.postingDate !== rec.postingDate ||
      match.dateOfUpdate !== rec.dateOfUpdate ||
      match.dueDate !== rec.dueDate ||
      match.generationTime !== rec.generationTime
    ) {
      if (!updatedRecords) updatedRecords = itrRecords.slice();
      updatedRecords[i] = {
        ...rec,
        filter: nextFilter,
        postingDate: match.postingDate,
        dateOfUpdate: match.dateOfUpdate,
        dueDate: match.dueDate,
        generationTime: match.generationTime,
      };
      syncedCount += 1;
    }
  }

  return { updatedRecords: updatedRecords ?? itrRecords, syncedCount };
}

/**
 * Rule: ITR - TOut - TIn Report -> ITR (1-way, matched by TO Number)
 * Populates 11 columns: iReap TO Doc Number through TO Remarks
 */
export function syncItrReportToItr(
  itrRecords: ITRRecord[],
  reportRecords: ITRReportRecord[]
): { updatedRecords: ITRRecord[]; syncedCount: number } {
  if (itrRecords.length === 0 || reportRecords.length === 0) {
    return { updatedRecords: itrRecords, syncedCount: 0 };
  }
  const reportByTo = getItrReportByToMap(reportRecords);
  if (reportByTo.size === 0) return { updatedRecords: itrRecords, syncedCount: 0 };

  let syncedCount = 0;
  let updatedRecords: ITRRecord[] | null = null;

  for (let i = 0; i < itrRecords.length; i += 1) {
    const rec = itrRecords[i];
    const to = rec.toNumber.trim();
    if (!to) continue;
    const match = reportByTo.get(to);
    if (!match) continue;

    if (
      match.iReapToDocNumber !== rec.iReapToDocNumber ||
      match.toStatusCancel !== rec.toStatusCancel ||
      match.toDate !== rec.tOutDate ||
      match.toQty !== rec.tOutQty ||
      match.tInNumber !== rec.tInNumber ||
      match.iReapTInDocNumber !== rec.iReapTInDocNumber ||
      match.tInStatusCancel !== rec.tInStatusCancel ||
      match.tInDate !== rec.tInDate ||
      match.tInQty !== rec.tInQty ||
      match.itrRemarks !== rec.remarks ||
      match.toRemarks !== rec.toRemarks
    ) {
      if (!updatedRecords) updatedRecords = itrRecords.slice();
      updatedRecords[i] = {
        ...rec,
        iReapToDocNumber: match.iReapToDocNumber,
        toStatusCancel: match.toStatusCancel,
        tOutDate: match.toDate,
        tOutQty: match.toQty,
        tInNumber: match.tInNumber,
        iReapTInDocNumber: match.iReapTInDocNumber,
        tInStatusCancel: match.tInStatusCancel,
        tInDate: match.tInDate,
        tInQty: match.tInQty,
        remarks: match.itrRemarks,
        toRemarks: match.toRemarks,
      };
      syncedCount += 1;
    }
  }

  return { updatedRecords: updatedRecords ?? itrRecords, syncedCount };
}

/**
 * Rule on ITR & SO: When Brand is filled and Delivery & Logistics BRAND is empty,
 * automatically populate deliveryBrand from brand.
 */
export function applyDeliveryBrandRule<
  T extends { brand: string; deliveryBrand: string }
>(records: T[]): T[] {
  let updated: T[] | null = null;
  for (let i = 0; i < records.length; i += 1) {
    const r = records[i];
    if (r.brand.trim().length > 0 && r.deliveryBrand.trim().length === 0) {
      if (!updated) updated = records.slice();
      updated[i] = { ...r, deliveryBrand: r.brand };
    }
  }
  return updated ?? records;
}

/**
 * Keeps Delivery & Logistics BRAND (deliveryBrand) synced when Brand is edited/pasted on ITR or SO,
 * while preserving explicit non-empty manual overrides on BRAND.
 */
export function syncDeliveryBrandAfterBrandEdit<
  T extends { brand: string; deliveryBrand: string }
>(
  prev: T,
  next: T,
  brandTouched: boolean,
  deliveryBrandTouched: boolean
): T {
  const nextBrand = next.brand.trim();
  const nextDeliveryBrand = next.deliveryBrand.trim();

  if (brandTouched) {
    if (nextBrand.length > 0) {
      if (!deliveryBrandTouched || nextDeliveryBrand.length === 0) {
        return next.deliveryBrand === next.brand ? next : { ...next, deliveryBrand: next.brand };
      }
    } else if (
      !deliveryBrandTouched &&
      prev.deliveryBrand === prev.brand &&
      prev.deliveryBrand !== ''
    ) {
      return { ...next, deliveryBrand: '' };
    }
  } else if (nextBrand.length > 0 && nextDeliveryBrand.length === 0) {
    return { ...next, deliveryBrand: next.brand };
  }
  return next;
}

/**
 * Rule on SO: When PO GPS is filled, Filter automatically shows 'YUNA REGULAR'.
 * When PO GPS is cleared, clears auto 'YUNA REGULAR'.
 */
export function applyPoGpsFilterRule(records: PoReportRecord[]): PoReportRecord[] {
  let updated: PoReportRecord[] | null = null;
  for (let i = 0; i < records.length; i += 1) {
    const r = records[i];
    const hasPo = r.poGps.trim().length > 0;
    if (hasPo && r.filter !== 'YUNA REGULAR') {
      if (!updated) updated = records.slice();
      updated[i] = { ...r, filter: 'YUNA REGULAR' };
    } else if (!hasPo && r.filter === 'YUNA REGULAR') {
      if (!updated) updated = records.slice();
      updated[i] = { ...r, filter: '' };
    }
  }
  return updated ?? records;
}

/**
 * Rule: Store Name (Master Warehouse) -> SO (Store Code === Warehouse Code => fills Store Name)
 */
export function syncStoresToPoReport(
  soRecords: PoReportRecord[],
  stores: StoreItem[]
): { updatedRecords: PoReportRecord[]; syncedCount: number } {
  if (soRecords.length === 0 || stores.length === 0) {
    return { updatedRecords: soRecords, syncedCount: 0 };
  }
  const whMap = getStoreByWhCodeMap(stores);
  if (whMap.size === 0) return { updatedRecords: soRecords, syncedCount: 0 };

  let syncedCount = 0;
  let updatedRecords: PoReportRecord[] | null = null;

  for (let i = 0; i < soRecords.length; i += 1) {
    const rec = soRecords[i];
    const code = rec.storeCode.trim().toUpperCase();
    const store = code ? whMap.get(code) : undefined;
    if (!store || !store.warehouseName || rec.storeName === store.warehouseName) {
      continue;
    }
    if (!updatedRecords) updatedRecords = soRecords.slice();
    updatedRecords[i] = { ...rec, storeName: store.warehouseName };
    syncedCount += 1;
  }

  return { updatedRecords: updatedRecords ?? soRecords, syncedCount };
}

/**
 * Rule: List of SO / ITR -> SO (SO YUNA === Document Number)
 * Fills Filter (unless PO GPS Rule overrides), Posting Date, Date of Update, Due Date, Generation Time
 */
export function syncItrListToPoReport(
  soRecords: PoReportRecord[],
  itrListRecords: ItrListRecord[]
): { updatedRecords: PoReportRecord[]; syncedCount: number } {
  if (soRecords.length === 0 || itrListRecords.length === 0) {
    return { updatedRecords: soRecords, syncedCount: 0 };
  }
  const listMap = getItrListByDocMap(itrListRecords);
  if (listMap.size === 0) return { updatedRecords: soRecords, syncedCount: 0 };

  let syncedCount = 0;
  let updatedRecords: PoReportRecord[] | null = null;

  for (let i = 0; i < soRecords.length; i += 1) {
    const rec = soRecords[i];
    const match = listMap.get(rec.soYuna.trim());
    if (!match) continue;

    const nextFilter = rec.poGps.trim() ? 'YUNA REGULAR' : match.filter || rec.filter;
    if (
      nextFilter !== rec.filter ||
      match.postingDate !== rec.postingDate ||
      match.dateOfUpdate !== rec.dateOfUpdate ||
      match.dueDate !== rec.dueDate ||
      match.generationTime !== rec.generationTime
    ) {
      if (!updatedRecords) updatedRecords = soRecords.slice();
      updatedRecords[i] = {
        ...rec,
        filter: nextFilter,
        postingDate: match.postingDate,
        dateOfUpdate: match.dateOfUpdate,
        dueDate: match.dueDate,
        generationTime: match.generationTime,
      };
      syncedCount += 1;
    }
  }

  return { updatedRecords: updatedRecords ?? soRecords, syncedCount };
}

const INTERCOMPANY_SYNC_KEYS: Array<keyof PoReportRecord> = [
  'doYuna',
  'doStatus',
  'doStatusCancel',
  'doDate',
  'doQty',
  'doRemarks',
  'grpoGps',
  'grpoStatus',
  'grpoStatusCancel',
  'grpoDate',
  'grpoQty',
  'grpoRemarks',
  'toDate',
  'toQty',
  'tiNumber',
  'iReapTiDocNumber',
  'tiDate',
  'tiQty',
  'toReturNumber',
  'iReapToReturDocNumber',
  'toReturDate',
  'toReturQty',
  'reason',
  'tiReturNumber',
  'tiReturDate',
  'tiReturQty',
];

/**
 * Rule: Intercompany Report -> SO (1-way, matched by TO Number)
 * Updates DO YUNA (6), GRPO GPS (6), TO & TI (toDate, toQty, tiNumber, iReapTiDocNumber, tiDate, tiQty),
 * and TO & TI RETUR (8) = 26 fields
 */
export function syncIntercompanyToPoReport(
  soRecords: PoReportRecord[],
  icRecords: PoReportRecord[]
): { updatedRecords: PoReportRecord[]; syncedCount: number } {
  if (soRecords.length === 0 || icRecords.length === 0) {
    return { updatedRecords: soRecords, syncedCount: 0 };
  }
  const icByTo = getIntercompanyByToMap(icRecords);
  if (icByTo.size === 0) return { updatedRecords: soRecords, syncedCount: 0 };

  let syncedCount = 0;
  let updatedRecords: PoReportRecord[] | null = null;

  for (let i = 0; i < soRecords.length; i += 1) {
    const rec = soRecords[i];
    const to = rec.toNumber.trim();
    if (!to) continue;
    const match = icByTo.get(to);
    if (!match) continue;

    let changed = false;
    for (let k = 0; k < INTERCOMPANY_SYNC_KEYS.length; k += 1) {
      const key = INTERCOMPANY_SYNC_KEYS[k];
      if (match[key] !== rec[key]) {
        changed = true;
        break;
      }
    }
    if (!changed) continue;

    if (!updatedRecords) updatedRecords = soRecords.slice();
    updatedRecords[i] = {
      ...rec,
      doYuna: match.doYuna,
      doStatus: match.doStatus,
      doStatusCancel: match.doStatusCancel,
      doDate: match.doDate,
      doQty: match.doQty,
      doRemarks: match.doRemarks,
      grpoGps: match.grpoGps,
      grpoStatus: match.grpoStatus,
      grpoStatusCancel: match.grpoStatusCancel,
      grpoDate: match.grpoDate,
      grpoQty: match.grpoQty,
      grpoRemarks: match.grpoRemarks,
      toDate: match.toDate,
      toQty: match.toQty,
      tiNumber: match.tiNumber,
      iReapTiDocNumber: match.iReapTiDocNumber,
      tiDate: match.tiDate,
      tiQty: match.tiQty,
      toReturNumber: match.toReturNumber,
      iReapToReturDocNumber: match.iReapToReturDocNumber,
      toReturDate: match.toReturDate,
      toReturQty: match.toReturQty,
      reason: match.reason,
      tiReturNumber: match.tiReturNumber,
      tiReturDate: match.tiReturDate,
      tiReturQty: match.tiReturQty,
    };
    syncedCount += 1;
  }

  return { updatedRecords: updatedRecords ?? soRecords, syncedCount };
}

/**
 * Rule: SO WHOLESALE -> SO / SO GPS (1-way)
 * Matches by SO Number (soYuna === soNumber). When `matchBySoNumberOnly` is false (default for SO GPS),
 * also falls back to DO Number (doYuna === doNumber) or Ref Number (poGps === refNumber).
 * Syncs Brand, Customer Code -> Store Code, Customer Name -> Store Name, Ref Number -> PO GPS,
 * SO fields (soYuna, soStatus, soStatusCancel, soDate, soQty, soRemarks), and
 * DO fields (doYuna, doStatus, doStatusCancel, doDate, doQty, doRemarks).
 */
export function syncSoWholesaleToPoReport(
  soRecords: PoReportRecord[],
  wholesaleRecords: SoWholesaleRecord[],
  options?: { matchBySoNumberOnly?: boolean }
): { updatedRecords: PoReportRecord[]; syncedCount: number } {
  if (soRecords.length === 0 || wholesaleRecords.length === 0) {
    return { updatedRecords: soRecords, syncedCount: 0 };
  }

  const soNumberOnly = Boolean(options?.matchBySoNumberOnly);
  const { bySo: wsBySo, byDo: wsByDo, byRef: wsByRef } = getSoWholesaleIndex(wholesaleRecords);

  if (wsBySo.size === 0 && (soNumberOnly || (wsByDo.size === 0 && wsByRef.size === 0))) {
    return { updatedRecords: soRecords, syncedCount: 0 };
  }

  let syncedCount = 0;
  let updatedRecords: PoReportRecord[] | null = null;

  for (let i = 0; i < soRecords.length; i += 1) {
    const rec = soRecords[i];
    const soKey = rec.soYuna.trim();
    const doKey = rec.doYuna.trim();
    const refKey = rec.poGps.trim();

    const match = soNumberOnly
      ? soKey
        ? wsBySo.get(soKey)
        : undefined
      : (soKey ? wsBySo.get(soKey) : undefined) ??
        (doKey ? wsByDo.get(doKey) : undefined) ??
        (!soKey && !doKey && refKey ? wsByRef.get(refKey) : undefined);

    if (!match) continue;

    const nextBrand = match.brand || rec.brand;
    const nextStoreCode = match.customerCode || rec.storeCode;
    const nextStoreName = match.customerName || rec.storeName;
    const nextCustomerVendorCode = match.customerName || rec.customerVendorCode;
    const nextPoGps = match.refNumber || rec.poGps;
    const nextSoYuna = match.soNumber || rec.soYuna;

    if (
      nextBrand === rec.brand &&
      nextStoreCode === rec.storeCode &&
      nextStoreName === rec.storeName &&
      nextCustomerVendorCode === rec.customerVendorCode &&
      nextPoGps === rec.poGps &&
      nextSoYuna === rec.soYuna &&
      match.soStatus === rec.soStatus &&
      match.soStatusCancel === rec.soStatusCancel &&
      match.soDate === rec.soDate &&
      match.soQty === rec.soQty &&
      match.remarksSo === rec.soRemarks &&
      match.doNumber === rec.doYuna &&
      match.doStatus === rec.doStatus &&
      match.doStatusCancel === rec.doStatusCancel &&
      match.doDate === rec.doDate &&
      match.doQty === rec.doQty &&
      match.remarksDelivery === rec.doRemarks
    ) {
      continue;
    }

    if (!updatedRecords) updatedRecords = soRecords.slice();
    updatedRecords[i] = {
      ...rec,
      brand: nextBrand,
      deliveryBrand: nextBrand || rec.deliveryBrand,
      storeCode: nextStoreCode,
      storeName: nextStoreName,
      customerVendorCode: nextCustomerVendorCode,
      poGps: nextPoGps,
      soYuna: nextSoYuna,
      soStatus: match.soStatus,
      soStatusCancel: match.soStatusCancel,
      soDate: match.soDate,
      soQty: match.soQty,
      soRemarks: match.remarksSo,
      doYuna: match.doNumber,
      doStatus: match.doStatus,
      doStatusCancel: match.doStatusCancel,
      doDate: match.doDate,
      doQty: match.doQty,
      doRemarks: match.remarksDelivery,
    };
    syncedCount += 1;
  }

  return { updatedRecords: updatedRecords ?? soRecords, syncedCount };
}

export function computeWarehouseSummary(records: ITRRecord[]): WarehouseSummaryRow[] {
  const map = new Map<string, WarehouseSummaryRow>();

  for (const r of records) {
    const storeName = r.storeName.trim() || r.toWarehouse.trim() || '(Belum Ada Store Name)';
    const brand = r.brand.trim() || '(Tanpa Brand)';
    const key = `${storeName}__${brand}`;

    let entry = map.get(key);
    if (!entry) {
      entry = {
        storeName,
        brand,
        totalDocs: 0,
        openCount: 0,
        inTransitCount: 0,
        closedCount: 0,
        cancelledCount: 0,
        totalItrQty: 0,
        totalTOutQty: 0,
        totalTInQty: 0,
      };
      map.set(key, entry);
    }

    entry.totalDocs += 1;
    if (r.status === 'Open') entry.openCount += 1;
    else if (r.status === 'TIn') entry.inTransitCount += 1;
    else if (r.status === 'Closed') entry.closedCount += 1;
    else if (r.status === 'Cancel Y') entry.cancelledCount += 1;

    entry.totalItrQty += r.itrQty || 0;
    entry.totalTOutQty += r.tOutQty || 0;
    entry.totalTInQty += r.tInQty || 0;
  }

  return Array.from(map.values()).sort((a, b) => b.totalDocs - a.totalDocs);
}

// ============================================================================
// Pure Keyboard Grid Navigation Logic (Arrow Keys, Tab, Home/End, PageUp/Down)
// ============================================================================

export interface GridNavInput {
  rowCount: number;
  colCount: number;
  currentRow: number;
  currentCol: number;
  key: string;
  shiftKey?: boolean;
  ctrlOrMetaKey?: boolean;
  pageStep?: number;
}

export interface GridNavResult {
  nextRow: number;
  nextCol: number;
  handled: boolean;
  expandSelection: boolean;
}

export function computeNextCellPosition(input: GridNavInput): GridNavResult {
  const {
    rowCount,
    colCount,
    currentRow,
    currentCol,
    key,
    shiftKey = false,
    ctrlOrMetaKey = false,
    pageStep = 10,
  } = input;

  if (rowCount <= 0 || colCount <= 0) {
    return { nextRow: 0, nextCol: 0, handled: false, expandSelection: false };
  }

  const maxRow = rowCount - 1;
  const maxCol = colCount - 1;
  const r = Math.min(Math.max(0, currentRow), maxRow);
  const c = Math.min(Math.max(0, currentCol), maxCol);
  const step = Math.max(1, pageStep);

  switch (key) {
    case 'ArrowRight':
      return {
        nextRow: r,
        nextCol: ctrlOrMetaKey ? maxCol : Math.min(maxCol, c + 1),
        handled: true,
        expandSelection: shiftKey,
      };
    case 'ArrowLeft':
      return {
        nextRow: r,
        nextCol: ctrlOrMetaKey ? 0 : Math.max(0, c - 1),
        handled: true,
        expandSelection: shiftKey,
      };
    case 'ArrowDown':
      return {
        nextRow: ctrlOrMetaKey ? maxRow : Math.min(maxRow, r + 1),
        nextCol: c,
        handled: true,
        expandSelection: shiftKey,
      };
    case 'ArrowUp':
      return {
        nextRow: ctrlOrMetaKey ? 0 : Math.max(0, r - 1),
        nextCol: c,
        handled: true,
        expandSelection: shiftKey,
      };
    case 'Tab':
      if (shiftKey) {
        if (c > 0) {
          return { nextRow: r, nextCol: c - 1, handled: true, expandSelection: false };
        }
        if (r > 0) {
          return { nextRow: r - 1, nextCol: maxCol, handled: true, expandSelection: false };
        }
        return { nextRow: 0, nextCol: 0, handled: true, expandSelection: false };
      } else {
        if (c < maxCol) {
          return { nextRow: r, nextCol: c + 1, handled: true, expandSelection: false };
        }
        if (r < maxRow) {
          return { nextRow: r + 1, nextCol: 0, handled: true, expandSelection: false };
        }
        return { nextRow: maxRow, nextCol: maxCol, handled: true, expandSelection: false };
      }
    case 'Home':
      return {
        nextRow: ctrlOrMetaKey ? 0 : r,
        nextCol: 0,
        handled: true,
        expandSelection: shiftKey,
      };
    case 'End':
      return {
        nextRow: ctrlOrMetaKey ? maxRow : r,
        nextCol: maxCol,
        handled: true,
        expandSelection: shiftKey,
      };
    case 'PageDown':
      return {
        nextRow: Math.min(maxRow, r + step),
        nextCol: c,
        handled: true,
        expandSelection: shiftKey,
      };
    case 'PageUp':
      return {
        nextRow: Math.max(0, r - step),
        nextCol: c,
        handled: true,
        expandSelection: shiftKey,
      };
    default:
      return { nextRow: r, nextCol: c, handled: false, expandSelection: false };
  }
}

