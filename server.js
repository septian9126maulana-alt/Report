// server.ts
import fs from "node:fs";
import fsp from "node:fs/promises";
import http from "node:http";
import path from "node:path";
import crypto2 from "node:crypto";
import zlib from "node:zlib";
import express from "express";

// src/utils/dateFilter.ts
var FAST_COLLATOR = new Intl.Collator("id-ID", { numeric: true, sensitivity: "base" });

// src/utils/transferLogic.ts
var ID_NUMERIC_COLLATOR = new Intl.Collator("id", { numeric: true });
var EMPTY_DELIVERY_TRACKING_DEFAULTS = {
  departureTime: "",
  kmReadingDeparture: "",
  placeOfDeparture: "",
  arivelTime: "",
  kmReadingArrival: "",
  placeOfArrival: "",
  storeEmpOrPax: "",
  signature: "",
  drDate: "",
  dnNumber: "",
  deliveryBrand: "",
  hsf: "",
  numOfItems: "",
  numOfPcs: "",
  amount: "",
  deliverySpacer: "",
  awb: "",
  dateDelivery: "",
  driver: "",
  policeNum: "",
  dateReceived: "",
  received: ""
};
var DELIVERY_TRACKING_COLUMNS = [
  { key: "departureTime", label: "DEPARTURE TIME", group: "DELIVERY & LOGISTICS", width: 132, editable: true },
  { key: "kmReadingDeparture", label: "KM READING", group: "DELIVERY & LOGISTICS", width: 112, editable: true },
  { key: "placeOfDeparture", label: "PLACE OF DEPARTURE", group: "DELIVERY & LOGISTICS", width: 162, editable: true },
  { key: "arivelTime", label: "ARIVEL TIME", group: "DELIVERY & LOGISTICS", width: 118, editable: true },
  { key: "kmReadingArrival", label: "KM READING", group: "DELIVERY & LOGISTICS", width: 112, editable: true },
  { key: "placeOfArrival", label: "PLACE OF ARRIVAL", group: "DELIVERY & LOGISTICS", width: 152, editable: true },
  { key: "storeEmpOrPax", label: "NAME OF STORE EMP OR PAX", group: "DELIVERY & LOGISTICS", width: 205, editable: true },
  { key: "signature", label: "SIGNATURE", group: "DELIVERY & LOGISTICS", width: 118, editable: true },
  { key: "drDate", label: "DR DATE", group: "DELIVERY & LOGISTICS", width: 102, type: "date", editable: true },
  { key: "dnNumber", label: "DN#", group: "DELIVERY & LOGISTICS", width: 112, editable: true },
  { key: "deliveryBrand", label: "BRAND", group: "DELIVERY & LOGISTICS", width: 120, editable: true },
  { key: "hsf", label: "HSF", group: "DELIVERY & LOGISTICS", width: 92, editable: true },
  { key: "numOfItems", label: "# OF ITEMS", group: "DELIVERY & LOGISTICS", width: 108, editable: true },
  { key: "numOfPcs", label: "# OF PCS", group: "DELIVERY & LOGISTICS", width: 100, editable: true },
  { key: "amount", label: "AMOUNT", group: "DELIVERY & LOGISTICS", width: 115, editable: true },
  { key: "deliverySpacer", label: "", group: "DELIVERY & LOGISTICS", width: 64, editable: true },
  { key: "awb", label: "AWB", group: "DELIVERY & LOGISTICS", width: 132, editable: true },
  { key: "dateDelivery", label: "DATE DELIVERY", group: "DELIVERY & LOGISTICS", width: 126, type: "date", editable: true },
  { key: "driver", label: "DRIVER", group: "DELIVERY & LOGISTICS", width: 138, editable: true },
  { key: "policeNum", label: "POLICE NUM", group: "DELIVERY & LOGISTICS", width: 118, editable: true },
  { key: "dateReceived", label: "DATE RECEIVED", group: "DELIVERY & LOGISTICS", width: 126, type: "date", editable: true },
  { key: "received", label: "RECEIVED", group: "DELIVERY & LOGISTICS", width: 128, editable: true }
];
var ITR_GPS_COLUMNS = [
  { key: "itrNumber", label: "Document Number", group: "INVENTORY & TRANSFER", width: 132, editable: true },
  { key: "postingDate", label: "Posting Date", group: "INVENTORY & TRANSFER", width: 108, type: "date", editable: true },
  { key: "dateOfUpdate", label: "Date of Update", group: "INVENTORY & TRANSFER", width: 118, type: "date", editable: true },
  { key: "dueDate", label: "Due Date", group: "INVENTORY & TRANSFER", width: 104, type: "date", editable: true },
  { key: "generationTime", label: "Generation Time", group: "INVENTORY & TRANSFER", width: 124, editable: true },
  { key: "filter", label: "Filter", group: "INVENTORY & TRANSFER", width: 210, editable: true },
  { key: "toWarehouse", label: "To Warehouse Code", group: "INVENTORY & TRANSFER", width: 195, editable: true },
  { key: "storeName", label: "Store Name", group: "INVENTORY & TRANSFER", width: 210, editable: true },
  { key: "customerVendorCode", label: "Customer/Vendor Code", group: "INVENTORY & TRANSFER", width: 175, editable: true },
  { key: "itrQty", label: "Total Quantity", group: "INVENTORY & TRANSFER", width: 112, type: "number", editable: true },
  { key: "totalQty", label: "Total Qty", group: "INVENTORY & TRANSFER", width: 92, type: "number", editable: true },
  { key: "remarks", label: "Remarks", group: "INVENTORY & TRANSFER", width: 280, editable: true },
  { key: "status", label: "Document Status", group: "INVENTORY & TRANSFER", width: 124, type: "status", editable: true },
  { key: "creationTimeInclSecs", label: "Creatn Time - Incl. Secs", group: "INVENTORY & TRANSFER", width: 168, editable: true },
  { key: "updateFullTime", label: "Update Full Time", group: "INVENTORY & TRANSFER", width: 132, editable: true },
  { key: "cancelationDate", label: "Cancelation Date", group: "INVENTORY & TRANSFER", width: 128, type: "date", editable: true },
  { key: "creationDate", label: "Creation Date", group: "INVENTORY & TRANSFER", width: 116, type: "date", editable: true },
  { key: "dateOfReporting", label: "Date of Reporting", group: "INVENTORY & TRANSFER", width: 132, type: "date", editable: true },
  { key: "documentDate", label: "Document Date", group: "INVENTORY & TRANSFER", width: 120, type: "date", editable: true }
];
var INTERCOMPANY_COLUMNS = [
  // PO GPS (8)
  { key: "brand", label: "Brand", group: "PO GPS", width: 145, editable: true },
  { key: "storeCode", label: "Store Code", group: "PO GPS", width: 105, editable: true },
  { key: "poGps", label: "PO GPS", group: "PO GPS", width: 120, editable: true },
  { key: "poStatus", label: "PO Status", group: "PO GPS", width: 96, editable: true },
  { key: "poStatusCancel", label: "PO Status Cancel", group: "PO GPS", width: 118, editable: true },
  { key: "poDate", label: "PO Date", group: "PO GPS", width: 96, type: "date", editable: true },
  { key: "poQty", label: "PO Qty", group: "PO GPS", width: 88, type: "decimal", editable: true },
  { key: "poRemarks", label: "PO Remarks", group: "PO GPS", width: 170, editable: true },
  // SO YUNA (6)
  { key: "soYuna", label: "SO YUNA", group: "SO YUNA", width: 120, editable: true },
  { key: "soStatus", label: "SO Status", group: "SO YUNA", width: 96, editable: true },
  { key: "soStatusCancel", label: "SO Status Cancel", group: "SO YUNA", width: 118, editable: true },
  { key: "soDate", label: "SO Date", group: "SO YUNA", width: 96, type: "date", editable: true },
  { key: "soQty", label: "SO Qty", group: "SO YUNA", width: 88, type: "decimal", editable: true },
  { key: "soRemarks", label: "SO Remarks", group: "SO YUNA", width: 170, editable: true },
  // DO YUNA (6)
  { key: "doYuna", label: "DO YUNA", group: "DO YUNA", width: 120, editable: true },
  { key: "doStatus", label: "DO Status", group: "DO YUNA", width: 96, editable: true },
  { key: "doStatusCancel", label: "DO Status Cancel", group: "DO YUNA", width: 118, editable: true },
  { key: "doDate", label: "DO Date", group: "DO YUNA", width: 96, type: "date", editable: true },
  { key: "doQty", label: "DO Qty", group: "DO YUNA", width: 88, type: "decimal", editable: true },
  { key: "doRemarks", label: "DO Remarks", group: "DO YUNA", width: 170, editable: true },
  // GRPO GPS (6)
  { key: "grpoGps", label: "GRPO GPS", group: "GRPO GPS", width: 120, editable: true },
  { key: "grpoStatus", label: "GRPO Status", group: "GRPO GPS", width: 102, editable: true },
  { key: "grpoStatusCancel", label: "GRPO Status Cancel", group: "GRPO GPS", width: 128, editable: true },
  { key: "grpoDate", label: "GRPO Date", group: "GRPO GPS", width: 96, type: "date", editable: true },
  { key: "grpoQty", label: "GRPO Qty", group: "GRPO GPS", width: 90, type: "decimal", editable: true },
  { key: "grpoRemarks", label: "GRPO Remarks", group: "GRPO GPS", width: 170, editable: true },
  // TO & TI (7)
  { key: "toNumber", label: "TO Number", group: "TO & TI", width: 115, editable: true },
  { key: "toDate", label: "TO Date", group: "TO & TI", width: 96, type: "date", editable: true },
  { key: "toQty", label: "TO Qty", group: "TO & TI", width: 88, type: "decimal", editable: true },
  { key: "tiNumber", label: "TI Number", group: "TO & TI", width: 115, editable: true },
  { key: "iReapTiDocNumber", label: "iReap TI Doc Number", group: "TO & TI", width: 190, editable: true },
  { key: "tiDate", label: "TI Date", group: "TO & TI", width: 96, type: "date", editable: true },
  { key: "tiQty", label: "TI Qty", group: "TO & TI", width: 88, type: "decimal", editable: true },
  // TO & TI RETUR (8)
  { key: "toReturNumber", label: "TO Retur Number", group: "TO & TI RETUR", width: 128, editable: true },
  { key: "iReapToReturDocNumber", label: "iReap TO Retur Doc Number", group: "TO & TI RETUR", width: 200, editable: true },
  { key: "toReturDate", label: "TO Retur Date", group: "TO & TI RETUR", width: 108, type: "date", editable: true },
  { key: "toReturQty", label: "TO Retur Qty", group: "TO & TI RETUR", width: 102, type: "decimal", editable: true },
  { key: "reason", label: "Reason", group: "TO & TI RETUR", width: 145, editable: true },
  { key: "tiReturNumber", label: "TI Retur Number", group: "TO & TI RETUR", width: 128, editable: true },
  { key: "tiReturDate", label: "TI Retur Date", group: "TO & TI RETUR", width: 108, type: "date", editable: true },
  { key: "tiReturQty", label: "TI Retur Qty", group: "TO & TI RETUR", width: 102, type: "decimal", editable: true }
];
var PO_REPORT_COLUMNS = [
  { key: "soYuna", label: "Document Number", group: "SALES ORDER (SO)", width: 132, editable: true },
  { key: "postingDate", label: "Posting Date", group: "SALES ORDER (SO)", width: 108, type: "date", editable: true },
  { key: "dateOfUpdate", label: "Date of Update", group: "SALES ORDER (SO)", width: 118, type: "date", editable: true },
  { key: "dueDate", label: "Due Date", group: "SALES ORDER (SO)", width: 104, type: "date", editable: true },
  { key: "generationTime", label: "Generation Time", group: "SALES ORDER (SO)", width: 124, editable: true },
  { key: "filter", label: "Filter", group: "SALES ORDER (SO)", width: 118, editable: true },
  { key: "storeCode", label: "To Warehouse Code", group: "SALES ORDER (SO)", width: 148, editable: true },
  { key: "storeName", label: "Store Name", group: "SALES ORDER (SO)", width: 245, editable: true },
  { key: "customerVendorCode", label: "Customer/Vendor Code", group: "SALES ORDER (SO)", width: 245, editable: true },
  { key: "soQty", label: "Total Quantity", group: "SALES ORDER (SO)", width: 112, type: "number", editable: true },
  { key: "soRemarks", label: "Remarks", group: "SALES ORDER (SO)", width: 320, editable: true },
  { key: "soStatus", label: "Document Status", group: "SALES ORDER (SO)", width: 124, type: "status", editable: true },
  { key: "brand", label: "BRAND", group: "SALES ORDER (SO)", width: 124, editable: true }
];
function normalizeStatus(raw) {
  const val = String(raw ?? "").trim().toLowerCase();
  if (!val) return "";
  if (val.includes("cancel")) return "Cancel Y";
  if (val === "closed" || val.includes("selesai")) return "Closed";
  if (val === "tin" || val.includes("perjalanan") || val.includes("transit")) return "TIn";
  return "Open";
}
function parseDecimal(raw) {
  const cleaned = raw.replace(/,/g, "").trim();
  if (!cleaned) return 0;
  const n2 = Number.parseFloat(cleaned);
  return Number.isFinite(n2) ? n2 : 0;
}
var LEGACY_ITR_HEADER_COLUMNS = [
  ...ITR_GPS_COLUMNS,
  { key: "prepare", label: "Prepare", group: "PREPARATION & TRACKING", width: 90, editable: true },
  { key: "dateCopy", label: "Date copy", group: "PREPARATION & TRACKING", width: 98, type: "date", editable: true },
  { key: "datePicking", label: "Date picking", group: "PREPARATION & TRACKING", width: 102, type: "date", editable: true },
  { key: "brand", label: "Brand", group: "INVENTORY & TRANSFER", width: 135, editable: true },
  ...DELIVERY_TRACKING_COLUMNS,
  { key: "itrDate", label: "ITR Date", group: "INVENTORY & TRANSFER", width: 98, type: "date", editable: true },
  { key: "reason", label: "Reason", group: "INVENTORY & TRANSFER", width: 145, editable: true },
  { key: "fromWarehouse", label: "From WH", group: "INVENTORY & TRANSFER", width: 110, editable: true },
  { key: "toWarehouse", label: "To WH", group: "INVENTORY & TRANSFER", width: 110, editable: true },
  { key: "itrQty", label: "ITR Qty", group: "INVENTORY & TRANSFER", width: 90, type: "decimal", editable: true },
  { key: "toNumber", label: "TO Number", group: "SJ KELUAR (TOUT)", width: 115, editable: true },
  { key: "iReapToDocNumber", label: "iReap TO Doc Number", group: "SJ KELUAR (TOUT)", width: 195, editable: true },
  { key: "toStatusCancel", label: "TO Status Cancel", group: "SJ KELUAR (TOUT)", width: 118, editable: true },
  { key: "tOutDate", label: "TO Date", group: "SJ KELUAR (TOUT)", width: 98, type: "date", editable: true },
  { key: "tOutQty", label: "TO Qty", group: "SJ KELUAR (TOUT)", width: 90, type: "decimal", editable: true },
  { key: "tInNumber", label: "TIn Number", group: "SJ MASUK (TIN)", width: 115, editable: true },
  { key: "iReapTInDocNumber", label: "iReap TIn Doc Number", group: "SJ MASUK (TIN)", width: 195, editable: true },
  { key: "tInStatusCancel", label: "TIn Status Cancel", group: "SJ MASUK (TIN)", width: 118, editable: true },
  { key: "tInDate", label: "TIn Date", group: "SJ MASUK (TIN)", width: 98, type: "date", editable: true },
  { key: "tInQty", label: "TIn Qty", group: "SJ MASUK (TIN)", width: 90, type: "decimal", editable: true },
  { key: "status", label: "ITR Status", group: "STATUS & REMARKS", width: 105, type: "status", editable: true },
  { key: "remarks", label: "ITR Remarks", group: "STATUS & REMARKS", width: 200, editable: true },
  { key: "toRemarks", label: "TO Remarks", group: "STATUS & REMARKS", width: 200, editable: true }
];
var PO_REPORT_HEADER_COLUMNS = [
  ...PO_REPORT_COLUMNS,
  { key: "prepare", label: "Prepare", group: "PREPARATION & TRACKING", width: 90, editable: true },
  { key: "dateCopy", label: "Date copy", group: "PREPARATION & TRACKING", width: 98, type: "date", editable: true },
  { key: "datePicking", label: "Date picking", group: "PREPARATION & TRACKING", width: 102, type: "date", editable: true },
  ...INTERCOMPANY_COLUMNS,
  ...DELIVERY_TRACKING_COLUMNS
];
var storeByWhCodeCache = /* @__PURE__ */ new WeakMap();
var itrListByDocCache = /* @__PURE__ */ new WeakMap();
var itrReportByToCache = /* @__PURE__ */ new WeakMap();
var intercompanyByToCache = /* @__PURE__ */ new WeakMap();
var soWholesaleIndexCache = /* @__PURE__ */ new WeakMap();
function getStoreByWhCodeMap(stores) {
  const cached = storeByWhCodeCache.get(stores);
  if (cached) return cached;
  const whMap = /* @__PURE__ */ new Map();
  for (let i = 0; i < stores.length; i += 1) {
    const s2 = stores[i];
    const code = s2.warehouseCode.trim().toUpperCase();
    if (code) whMap.set(code, s2);
  }
  storeByWhCodeCache.set(stores, whMap);
  return whMap;
}
function getItrListByDocMap(itrListRecords) {
  const cached = itrListByDocCache.get(itrListRecords);
  if (cached) return cached;
  const listMap = /* @__PURE__ */ new Map();
  for (let i = 0; i < itrListRecords.length; i += 1) {
    const row = itrListRecords[i];
    const docNo = row.documentNumber.trim();
    if (docNo) listMap.set(docNo, row);
  }
  itrListByDocCache.set(itrListRecords, listMap);
  return listMap;
}
function getItrReportByToMap(reportRecords) {
  const cached = itrReportByToCache.get(reportRecords);
  if (cached) return cached;
  const reportByTo = /* @__PURE__ */ new Map();
  for (let i = 0; i < reportRecords.length; i += 1) {
    const r = reportRecords[i];
    const to = r.toNumber.trim();
    if (to) reportByTo.set(to, r);
  }
  itrReportByToCache.set(reportRecords, reportByTo);
  return reportByTo;
}
function getIntercompanyByToMap(icRecords) {
  const cached = intercompanyByToCache.get(icRecords);
  if (cached) return cached;
  const icByTo = /* @__PURE__ */ new Map();
  for (let i = 0; i < icRecords.length; i += 1) {
    const ic = icRecords[i];
    const to = ic.toNumber.trim();
    if (to) icByTo.set(to, ic);
  }
  intercompanyByToCache.set(icRecords, icByTo);
  return icByTo;
}
function getSoWholesaleIndex(wholesaleRecords) {
  const cached = soWholesaleIndexCache.get(wholesaleRecords);
  if (cached) return cached;
  const bySo = /* @__PURE__ */ new Map();
  const byDo = /* @__PURE__ */ new Map();
  const byRef = /* @__PURE__ */ new Map();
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
function syncStoresToItr(itrRecords, stores) {
  if (itrRecords.length === 0 || stores.length === 0) {
    return { updatedRecords: itrRecords, syncedCount: 0 };
  }
  const whMap = getStoreByWhCodeMap(stores);
  if (whMap.size === 0) return { updatedRecords: itrRecords, syncedCount: 0 };
  let syncedCount = 0;
  let updatedRecords = null;
  for (let i = 0; i < itrRecords.length; i += 1) {
    const rec = itrRecords[i];
    const toCode = rec.toWarehouse.trim().toUpperCase();
    const fromCode = rec.fromWarehouse.trim().toUpperCase();
    const toStore = toCode ? whMap.get(toCode) : void 0;
    const fromStore = fromCode ? whMap.get(fromCode) : void 0;
    const nextStoreName = toStore && toStore.warehouseName && rec.storeName !== toStore.warehouseName ? toStore.warehouseName : rec.storeName;
    const nextFilter = fromStore && fromStore.warehouseName && rec.filter !== fromStore.warehouseName ? fromStore.warehouseName : rec.filter;
    if (nextStoreName !== rec.storeName || nextFilter !== rec.filter) {
      if (!updatedRecords) updatedRecords = itrRecords.slice();
      updatedRecords[i] = { ...rec, storeName: nextStoreName, filter: nextFilter };
      syncedCount += 1;
    }
  }
  return { updatedRecords: updatedRecords ?? itrRecords, syncedCount };
}
function syncItrListToItr(itrRecords, itrListRecords, stores = []) {
  if (itrRecords.length === 0 || itrListRecords.length === 0) {
    return { updatedRecords: itrRecords, syncedCount: 0 };
  }
  const listMap = getItrListByDocMap(itrListRecords);
  if (listMap.size === 0) return { updatedRecords: itrRecords, syncedCount: 0 };
  const whMap = stores.length > 0 ? getStoreByWhCodeMap(stores) : null;
  let syncedCount = 0;
  let updatedRecords = null;
  for (let i = 0; i < itrRecords.length; i += 1) {
    const rec = itrRecords[i];
    const match = listMap.get(rec.itrNumber.trim());
    if (!match) continue;
    const fromMatchedWh = whMap ? whMap.has(rec.fromWarehouse.trim().toUpperCase()) : false;
    const nextFilter = fromMatchedWh ? rec.filter : match.filter || rec.filter;
    if (nextFilter !== rec.filter || match.postingDate !== rec.postingDate || match.dateOfUpdate !== rec.dateOfUpdate || match.dueDate !== rec.dueDate || match.generationTime !== rec.generationTime) {
      if (!updatedRecords) updatedRecords = itrRecords.slice();
      updatedRecords[i] = {
        ...rec,
        filter: nextFilter,
        postingDate: match.postingDate,
        dateOfUpdate: match.dateOfUpdate,
        dueDate: match.dueDate,
        generationTime: match.generationTime
      };
      syncedCount += 1;
    }
  }
  return { updatedRecords: updatedRecords ?? itrRecords, syncedCount };
}
function syncItrReportToItr(itrRecords, reportRecords) {
  if (itrRecords.length === 0 || reportRecords.length === 0) {
    return { updatedRecords: itrRecords, syncedCount: 0 };
  }
  const reportByTo = getItrReportByToMap(reportRecords);
  if (reportByTo.size === 0) return { updatedRecords: itrRecords, syncedCount: 0 };
  let syncedCount = 0;
  let updatedRecords = null;
  for (let i = 0; i < itrRecords.length; i += 1) {
    const rec = itrRecords[i];
    const to = rec.toNumber.trim();
    if (!to) continue;
    const match = reportByTo.get(to);
    if (!match) continue;
    if (match.iReapToDocNumber !== rec.iReapToDocNumber || match.toStatusCancel !== rec.toStatusCancel || match.toDate !== rec.tOutDate || match.toQty !== rec.tOutQty || match.tInNumber !== rec.tInNumber || match.iReapTInDocNumber !== rec.iReapTInDocNumber || match.tInStatusCancel !== rec.tInStatusCancel || match.tInDate !== rec.tInDate || match.tInQty !== rec.tInQty || match.itrRemarks !== rec.remarks || match.toRemarks !== rec.toRemarks) {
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
        toRemarks: match.toRemarks
      };
      syncedCount += 1;
    }
  }
  return { updatedRecords: updatedRecords ?? itrRecords, syncedCount };
}
function applyDeliveryBrandRule(records) {
  let updated = null;
  for (let i = 0; i < records.length; i += 1) {
    const r = records[i];
    if (r.brand.trim().length > 0 && r.deliveryBrand.trim().length === 0) {
      if (!updated) updated = records.slice();
      updated[i] = { ...r, deliveryBrand: r.brand };
    }
  }
  return updated ?? records;
}
function syncDeliveryBrandAfterBrandEdit(prev, next, brandTouched, deliveryBrandTouched) {
  const nextBrand = next.brand.trim();
  const nextDeliveryBrand = next.deliveryBrand.trim();
  if (brandTouched) {
    if (nextBrand.length > 0) {
      if (!deliveryBrandTouched || nextDeliveryBrand.length === 0) {
        return next.deliveryBrand === next.brand ? next : { ...next, deliveryBrand: next.brand };
      }
    } else if (!deliveryBrandTouched && prev.deliveryBrand === prev.brand && prev.deliveryBrand !== "") {
      return { ...next, deliveryBrand: "" };
    }
  } else if (nextBrand.length > 0 && nextDeliveryBrand.length === 0) {
    return { ...next, deliveryBrand: next.brand };
  }
  return next;
}
function applyPoGpsFilterRule(records) {
  let updated = null;
  for (let i = 0; i < records.length; i += 1) {
    const r = records[i];
    const hasPo = r.poGps.trim().length > 0;
    if (hasPo && r.filter !== "YUNA REGULAR") {
      if (!updated) updated = records.slice();
      updated[i] = { ...r, filter: "YUNA REGULAR" };
    } else if (!hasPo && r.filter === "YUNA REGULAR") {
      if (!updated) updated = records.slice();
      updated[i] = { ...r, filter: "" };
    }
  }
  return updated ?? records;
}
function syncStoresToPoReport(soRecords, stores) {
  if (soRecords.length === 0 || stores.length === 0) {
    return { updatedRecords: soRecords, syncedCount: 0 };
  }
  const whMap = getStoreByWhCodeMap(stores);
  if (whMap.size === 0) return { updatedRecords: soRecords, syncedCount: 0 };
  let syncedCount = 0;
  let updatedRecords = null;
  for (let i = 0; i < soRecords.length; i += 1) {
    const rec = soRecords[i];
    const code = rec.storeCode.trim().toUpperCase();
    const store = code ? whMap.get(code) : void 0;
    if (!store || !store.warehouseName || rec.storeName === store.warehouseName) {
      continue;
    }
    if (!updatedRecords) updatedRecords = soRecords.slice();
    updatedRecords[i] = { ...rec, storeName: store.warehouseName };
    syncedCount += 1;
  }
  return { updatedRecords: updatedRecords ?? soRecords, syncedCount };
}
function syncItrListToPoReport(soRecords, itrListRecords) {
  if (soRecords.length === 0 || itrListRecords.length === 0) {
    return { updatedRecords: soRecords, syncedCount: 0 };
  }
  const listMap = getItrListByDocMap(itrListRecords);
  if (listMap.size === 0) return { updatedRecords: soRecords, syncedCount: 0 };
  let syncedCount = 0;
  let updatedRecords = null;
  for (let i = 0; i < soRecords.length; i += 1) {
    const rec = soRecords[i];
    const match = listMap.get(rec.soYuna.trim());
    if (!match) continue;
    const nextFilter = rec.poGps.trim() ? "YUNA REGULAR" : match.filter || rec.filter;
    if (nextFilter !== rec.filter || match.postingDate !== rec.postingDate || match.dateOfUpdate !== rec.dateOfUpdate || match.dueDate !== rec.dueDate || match.generationTime !== rec.generationTime) {
      if (!updatedRecords) updatedRecords = soRecords.slice();
      updatedRecords[i] = {
        ...rec,
        filter: nextFilter,
        postingDate: match.postingDate,
        dateOfUpdate: match.dateOfUpdate,
        dueDate: match.dueDate,
        generationTime: match.generationTime
      };
      syncedCount += 1;
    }
  }
  return { updatedRecords: updatedRecords ?? soRecords, syncedCount };
}
var INTERCOMPANY_SYNC_KEYS = [
  "doYuna",
  "doStatus",
  "doStatusCancel",
  "doDate",
  "doQty",
  "doRemarks",
  "grpoGps",
  "grpoStatus",
  "grpoStatusCancel",
  "grpoDate",
  "grpoQty",
  "grpoRemarks",
  "toDate",
  "toQty",
  "tiNumber",
  "iReapTiDocNumber",
  "tiDate",
  "tiQty",
  "toReturNumber",
  "iReapToReturDocNumber",
  "toReturDate",
  "toReturQty",
  "reason",
  "tiReturNumber",
  "tiReturDate",
  "tiReturQty"
];
function syncIntercompanyToPoReport(soRecords, icRecords) {
  if (soRecords.length === 0 || icRecords.length === 0) {
    return { updatedRecords: soRecords, syncedCount: 0 };
  }
  const icByTo = getIntercompanyByToMap(icRecords);
  if (icByTo.size === 0) return { updatedRecords: soRecords, syncedCount: 0 };
  let syncedCount = 0;
  let updatedRecords = null;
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
      tiReturQty: match.tiReturQty
    };
    syncedCount += 1;
  }
  return { updatedRecords: updatedRecords ?? soRecords, syncedCount };
}
function syncSoWholesaleToPoReport(soRecords, wholesaleRecords, options) {
  if (soRecords.length === 0 || wholesaleRecords.length === 0) {
    return { updatedRecords: soRecords, syncedCount: 0 };
  }
  const soNumberOnly = Boolean(options?.matchBySoNumberOnly);
  const { bySo: wsBySo, byDo: wsByDo, byRef: wsByRef } = getSoWholesaleIndex(wholesaleRecords);
  if (wsBySo.size === 0 && (soNumberOnly || wsByDo.size === 0 && wsByRef.size === 0)) {
    return { updatedRecords: soRecords, syncedCount: 0 };
  }
  let syncedCount = 0;
  let updatedRecords = null;
  for (let i = 0; i < soRecords.length; i += 1) {
    const rec = soRecords[i];
    const soKey = rec.soYuna.trim();
    const doKey = rec.doYuna.trim();
    const refKey = rec.poGps.trim();
    const match = soNumberOnly ? soKey ? wsBySo.get(soKey) : void 0 : (soKey ? wsBySo.get(soKey) : void 0) ?? (doKey ? wsByDo.get(doKey) : void 0) ?? (!soKey && !doKey && refKey ? wsByRef.get(refKey) : void 0);
    if (!match) continue;
    const nextBrand = match.brand || rec.brand;
    const nextStoreCode = match.customerCode || rec.storeCode;
    const nextStoreName = match.customerName || rec.storeName;
    const nextCustomerVendorCode = match.customerName || rec.customerVendorCode;
    const nextPoGps = match.refNumber || rec.poGps;
    const nextSoYuna = match.soNumber || rec.soYuna;
    if (nextBrand === rec.brand && nextStoreCode === rec.storeCode && nextStoreName === rec.storeName && nextCustomerVendorCode === rec.customerVendorCode && nextPoGps === rec.poGps && nextSoYuna === rec.soYuna && match.soStatus === rec.soStatus && match.soStatusCancel === rec.soStatusCancel && match.soDate === rec.soDate && match.soQty === rec.soQty && match.remarksSo === rec.soRemarks && match.doNumber === rec.doYuna && match.doStatus === rec.doStatus && match.doStatusCancel === rec.doStatusCancel && match.doDate === rec.doDate && match.doQty === rec.doQty && match.remarksDelivery === rec.doRemarks) {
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
      doRemarks: match.remarksDelivery
    };
    syncedCount += 1;
  }
  return { updatedRecords: updatedRecords ?? soRecords, syncedCount };
}

// src/data/seedData.ts
var RAW_SEED_STORES = [
  {
    id: "str-1",
    warehouseCode: "YRG10001",
    warehouseName: "YUNA REGULAR",
    street: "Jl. Raya Jakarta Tangerang KM 21",
    city: "Tangerang",
    state: "Banten",
    location: "DC Tangerang",
    buildingFloorRoom: "Gudang Utama A1",
    inactive: "N",
    warehouseType: "Central Warehouse",
    businessPartnerCode: "BP-YRG-01",
    storePhoneNumber: "021-5551001",
    sqm: "2400",
    staff: "24",
    openStore: "01.01.18",
    conceptStore: "Central DC",
    channel: "Warehouse"
  },
  {
    id: "str-2",
    warehouseCode: "BPKDSCGI",
    warehouseName: "BRATPACK GRAND INDONESIA",
    street: "Jl. M.H. Thamrin No.1",
    city: "Jakarta Pusat",
    state: "DKI Jakarta",
    location: "West Mall L2",
    buildingFloorRoom: "Unit 2-14",
    inactive: "N",
    warehouseType: "Retail Store",
    businessPartnerCode: "BP-CGI-01",
    storePhoneNumber: "021-2358011",
    sqm: "115",
    staff: "6",
    openStore: "15.03.18",
    conceptStore: "BRATPACK",
    channel: "Standalone"
  },
  {
    id: "str-3",
    warehouseCode: "BPKDSSPI",
    warehouseName: "BRATPACK PONDOK INDAH MALL",
    street: "Jl. Metro Pondok Indah",
    city: "Jakarta Selatan",
    state: "DKI Jakarta",
    location: "PIM 2 L2",
    buildingFloorRoom: "Unit 234",
    inactive: "N",
    warehouseType: "Retail Store",
    businessPartnerCode: "BP-SPI-01",
    storePhoneNumber: "021-7592022",
    sqm: "98",
    staff: "5",
    openStore: "20.05.18",
    conceptStore: "BRATPACK",
    channel: "Standalone"
  },
  {
    id: "str-4",
    warehouseCode: "HERDSLAV",
    warehouseName: "SIS METRO LIPPO AVE - HERSCHEL",
    street: "Jl. Kemang Raya No.2",
    city: "Jakarta Selatan",
    state: "DKI Jakarta",
    location: "Lippo Mall Kemang",
    buildingFloorRoom: "GF Metro",
    inactive: "N",
    warehouseType: "Consignment SIS",
    businessPartnerCode: "BP-MET-01",
    storePhoneNumber: "021-2952801",
    sqm: "42",
    staff: "3",
    openStore: "10.06.18",
    conceptStore: "HERSCHEL SIS",
    channel: "SIS"
  },
  {
    id: "str-5",
    warehouseCode: "HERDSCGI",
    warehouseName: "HERSCHEL GRAND INDONESIA",
    street: "Jl. M.H. Thamrin No.1",
    city: "Jakarta Pusat",
    state: "DKI Jakarta",
    location: "East Mall L2",
    buildingFloorRoom: "Unit EM-21",
    inactive: "N",
    warehouseType: "Retail Store",
    businessPartnerCode: "BP-HER-02",
    storePhoneNumber: "021-2358044",
    sqm: "85",
    staff: "5",
    openStore: "01.07.18",
    conceptStore: "HERSCHEL",
    channel: "Standalone"
  },
  {
    id: "str-6",
    warehouseCode: "BPKDSSEI",
    warehouseName: "BRATPACK SENAYAN CITY",
    street: "Jl. Asia Afrika Lot 19",
    city: "Jakarta Pusat",
    state: "DKI Jakarta",
    location: "Senayan City L3",
    buildingFloorRoom: "Unit 3-18",
    inactive: "N",
    warehouseType: "Retail Store",
    businessPartnerCode: "BP-SEI-01",
    storePhoneNumber: "021-7278102",
    sqm: "105",
    staff: "5",
    openStore: "12.08.18",
    conceptStore: "BRATPACK",
    channel: "Standalone"
  },
  {
    id: "str-7",
    warehouseCode: "HERDSSPS",
    warehouseName: "SIS SOGO PLAZA SENAYAN - HERSCHEL",
    street: "Jl. Asia Afrika No.8",
    city: "Jakarta Pusat",
    state: "DKI Jakarta",
    location: "SOGO Plaza Senayan L2",
    buildingFloorRoom: "Bags Dept",
    inactive: "N",
    warehouseType: "Consignment SIS",
    businessPartnerCode: "BP-SOG-01",
    storePhoneNumber: "021-5725501",
    sqm: "36",
    staff: "2",
    openStore: "05.09.18",
    conceptStore: "HERSCHEL SIS",
    channel: "SIS"
  },
  {
    id: "str-8",
    warehouseCode: "CSWDSSPS",
    warehouseName: "SIS SOGO PLAZA SENAYAN - COLUMBIA",
    street: "Jl. Asia Afrika No.8",
    city: "Jakarta Pusat",
    state: "DKI Jakarta",
    location: "SOGO Plaza Senayan L3",
    buildingFloorRoom: "Outdoor Dept",
    inactive: "N",
    warehouseType: "Consignment SIS",
    businessPartnerCode: "BP-SOG-02",
    storePhoneNumber: "021-5725502",
    sqm: "48",
    staff: "3",
    openStore: "15.09.18",
    conceptStore: "COLUMBIA SIS",
    channel: "SIS"
  },
  {
    id: "str-9",
    warehouseCode: "ROXDSSEI",
    warehouseName: "ROX SENAYAN CITY",
    street: "Jl. Asia Afrika Lot 19",
    city: "Jakarta Pusat",
    state: "DKI Jakarta",
    location: "Senayan City L2",
    buildingFloorRoom: "Unit 2-44",
    inactive: "N",
    warehouseType: "Retail Store",
    businessPartnerCode: "BP-ROX-01",
    storePhoneNumber: "021-7278120",
    sqm: "90",
    staff: "4",
    openStore: "01.10.18",
    conceptStore: "ROX",
    channel: "Standalone"
  },
  {
    id: "str-10",
    warehouseCode: "ROXDSSCP",
    warehouseName: "SIS SOGO CENTRAL PARK - ROX",
    street: "Jl. Letjen S. Parman Kav. 28",
    city: "Jakarta Barat",
    state: "DKI Jakarta",
    location: "SOGO Central Park L1",
    buildingFloorRoom: "Outdoor Zone",
    inactive: "N",
    warehouseType: "Consignment SIS",
    businessPartnerCode: "BP-SOG-03",
    storePhoneNumber: "021-5698501",
    sqm: "40",
    staff: "2",
    openStore: "10.10.18",
    conceptStore: "ROX SIS",
    channel: "SIS"
  },
  {
    id: "str-11",
    warehouseCode: "CSWDSMPI",
    warehouseName: "COLUMBIA PONDOK INDAH MALL",
    street: "Jl. Metro Pondok Indah",
    city: "Jakarta Selatan",
    state: "DKI Jakarta",
    location: "PIM 2 L2",
    buildingFloorRoom: "Unit 215",
    inactive: "N",
    warehouseType: "Retail Store",
    businessPartnerCode: "BP-CSW-02",
    storePhoneNumber: "021-7592099",
    sqm: "95",
    staff: "4",
    openStore: "18.11.18",
    conceptStore: "COLUMBIA",
    channel: "Standalone"
  },
  {
    id: "str-12",
    warehouseCode: "ROXDSCGI",
    warehouseName: "ROX GRAND INDONESIA",
    street: "Jl. M.H. Thamrin No.1",
    city: "Jakarta Pusat",
    state: "DKI Jakarta",
    location: "East Mall L3",
    buildingFloorRoom: "Unit 3-09",
    inactive: "N",
    warehouseType: "Retail Store",
    businessPartnerCode: "BP-ROX-02",
    storePhoneNumber: "021-2358077",
    sqm: "88",
    staff: "4",
    openStore: "01.12.18",
    conceptStore: "ROX",
    channel: "Standalone"
  },
  {
    id: "str-13",
    warehouseCode: "FFLDSMPM",
    warehouseName: "FITFLOP MALL KELAPA GADING",
    street: "Jl. Bulevar Kelapa Gading",
    city: "Jakarta Utara",
    state: "DKI Jakarta",
    location: "MKG 3 L1",
    buildingFloorRoom: "Unit 1-22",
    inactive: "N",
    warehouseType: "Retail Store",
    businessPartnerCode: "BP-FFL-01",
    storePhoneNumber: "021-4585301",
    sqm: "78",
    staff: "4",
    openStore: "08.01.19",
    conceptStore: "FITFLOP",
    channel: "Standalone"
  },
  {
    id: "str-14",
    warehouseCode: "FFLDSSEI",
    warehouseName: "FITFLOP SENAYAN CITY",
    street: "Jl. Asia Afrika Lot 19",
    city: "Jakarta Pusat",
    state: "DKI Jakarta",
    location: "Senayan City L2",
    buildingFloorRoom: "Unit 2-11",
    inactive: "N",
    warehouseType: "Retail Store",
    businessPartnerCode: "BP-FFL-02",
    storePhoneNumber: "021-7278133",
    sqm: "82",
    staff: "4",
    openStore: "15.01.19",
    conceptStore: "FITFLOP",
    channel: "Standalone"
  },
  {
    id: "str-15",
    warehouseCode: "FFLDSMTS",
    warehouseName: "FITFLOP TUNJUNGAN PLAZA",
    street: "Jl. Basuki Rahmat No.8",
    city: "Surabaya",
    state: "Jawa Timur",
    location: "TP 3 L2",
    buildingFloorRoom: "Unit 2-08",
    inactive: "N",
    warehouseType: "Retail Store",
    businessPartnerCode: "BP-FFL-03",
    storePhoneNumber: "031-5311201",
    sqm: "74",
    staff: "4",
    openStore: "02.02.19",
    conceptStore: "FITFLOP",
    channel: "Standalone"
  },
  {
    id: "str-16",
    warehouseCode: "FFLDSSPB",
    warehouseName: "FITFLOP PONDOK INDAH",
    street: "Jl. Metro Pondok Indah",
    city: "Jakarta Selatan",
    state: "DKI Jakarta",
    location: "PIM 1 L1",
    buildingFloorRoom: "Unit 1-41",
    inactive: "N",
    warehouseType: "Retail Store",
    businessPartnerCode: "BP-FFL-04",
    storePhoneNumber: "021-7506701",
    sqm: "80",
    staff: "4",
    openStore: "14.02.19",
    conceptStore: "FITFLOP",
    channel: "Standalone"
  }
];
var SEED_STORES = RAW_SEED_STORES.map((s2) => ({
  ...s2,
  block: "",
  zipCode: "",
  county: "",
  country: "ID",
  defaultBinInternalNumber: "",
  taxOffice: "",
  addressName2: "",
  addressName3: "",
  closeDate1: "",
  closeDate2: "",
  creationDateHistory: s2.openStore
}));
var SEED_ITR_REPORT_RECORDS = [
  {
    id: "rep-1",
    rowNo: 1,
    brand: "TIMBUK2",
    itrNumber: "193300000",
    itrStatus: "Closed",
    itrDate: "10.04.19",
    fromWh: "YRG10001",
    toWh: "BPKDSCGI",
    reason: "Replenishment",
    itrQty: 50,
    toNumber: "",
    iReapToDocNumber: "",
    toStatusCancel: "",
    toDate: "",
    toQty: 0,
    tInNumber: "193600000",
    iReapTInDocNumber: "",
    tInStatusCancel: "N",
    tInDate: "12.04.19",
    tInQty: 50,
    itrRemarks: "Closed",
    toRemarks: "",
    updatedAt: "2026-11-15T00:00:00Z"
  },
  {
    id: "rep-2",
    rowNo: 2,
    brand: "HERSCHEL",
    itrNumber: "193300001",
    itrStatus: "Closed",
    itrDate: "10.04.19",
    fromWh: "YRG10001",
    toWh: "BPKDSSPI",
    reason: "Replenishment",
    itrQty: 22,
    toNumber: "193500003",
    iReapToDocNumber: "",
    toStatusCancel: "N",
    toDate: "10.04.19",
    toQty: 22,
    tInNumber: "193600001",
    iReapTInDocNumber: "",
    tInStatusCancel: "N",
    tInDate: "12.04.19",
    tInQty: 22,
    itrRemarks: "Closed",
    toRemarks: "Delivered",
    updatedAt: "2026-11-15T00:00:00Z"
  },
  {
    id: "rep-3",
    rowNo: 3,
    brand: "TIMBUK2",
    itrNumber: "193300002",
    itrStatus: "Closed",
    itrDate: "10.04.19",
    fromWh: "YRG10001",
    toWh: "BPKDSCGI",
    reason: "Replenishment",
    itrQty: 50,
    toNumber: "193500000",
    iReapToDocNumber: "",
    toStatusCancel: "N",
    toDate: "10.04.19",
    toQty: 50,
    tInNumber: "193600002",
    iReapTInDocNumber: "",
    tInStatusCancel: "N",
    tInDate: "12.04.19",
    tInQty: 50,
    itrRemarks: "Closed",
    toRemarks: "Delivered",
    updatedAt: "2026-11-15T00:00:00Z"
  },
  {
    id: "rep-4",
    rowNo: 4,
    brand: "HERSCHEL",
    itrNumber: "193300003",
    itrStatus: "Closed",
    itrDate: "10.04.19",
    fromWh: "YRG10001",
    toWh: "HERDSLAV",
    reason: "Replenishment",
    itrQty: 63,
    toNumber: "193500018",
    iReapToDocNumber: "",
    toStatusCancel: "N",
    toDate: "10.04.19",
    toQty: 63,
    tInNumber: "193600003",
    iReapTInDocNumber: "",
    tInStatusCancel: "N",
    tInDate: "12.04.19",
    tInQty: 63,
    itrRemarks: "Closed",
    toRemarks: "Delivered",
    updatedAt: "2026-11-15T00:00:00Z"
  },
  {
    id: "rep-5",
    rowNo: 5,
    brand: "HERSCHEL",
    itrNumber: "193300004",
    itrStatus: "Closed",
    itrDate: "10.04.19",
    fromWh: "YRG10001",
    toWh: "HERDSCGI",
    reason: "Replenishment",
    itrQty: 63,
    toNumber: "193500004",
    iReapToDocNumber: "",
    toStatusCancel: "N",
    toDate: "10.04.19",
    toQty: 63,
    tInNumber: "193600004",
    iReapTInDocNumber: "",
    tInStatusCancel: "N",
    tInDate: "12.04.19",
    tInQty: 63,
    itrRemarks: "Closed",
    toRemarks: "Delivered",
    updatedAt: "2026-11-15T00:00:00Z"
  },
  {
    id: "rep-6",
    rowNo: 6,
    brand: "HERSCHEL",
    itrNumber: "193300005",
    itrStatus: "Closed",
    itrDate: "10.04.19",
    fromWh: "YRG10001",
    toWh: "BPKDSSEI",
    reason: "Replenishment",
    itrQty: 22,
    toNumber: "193500001",
    iReapToDocNumber: "",
    toStatusCancel: "N",
    toDate: "10.04.19",
    toQty: 22,
    tInNumber: "193600005",
    iReapTInDocNumber: "",
    tInStatusCancel: "N",
    tInDate: "12.04.19",
    tInQty: 22,
    itrRemarks: "Closed",
    toRemarks: "Delivered",
    updatedAt: "2026-11-15T00:00:00Z"
  },
  {
    id: "rep-7",
    rowNo: 7,
    brand: "HERSCHEL",
    itrNumber: "193300006",
    itrStatus: "Closed",
    itrDate: "10.04.19",
    fromWh: "YRG10001",
    toWh: "HERDSSPS",
    reason: "Replenishment",
    itrQty: 20,
    toNumber: "193500002",
    iReapToDocNumber: "",
    toStatusCancel: "N",
    toDate: "10.04.19",
    toQty: 20,
    tInNumber: "193600006",
    iReapTInDocNumber: "",
    tInStatusCancel: "N",
    tInDate: "12.04.19",
    tInQty: 20,
    itrRemarks: "Closed",
    toRemarks: "Delivered",
    updatedAt: "2026-11-15T00:00:00Z"
  },
  {
    id: "rep-8",
    rowNo: 8,
    brand: "COLUMBIA SPORTSWEAR",
    itrNumber: "193300007",
    itrStatus: "Closed",
    itrDate: "12.04.19",
    fromWh: "CSWDSSPS",
    toWh: "YRG10001",
    reason: "Stock Consolidation",
    itrQty: 13,
    toNumber: "",
    iReapToDocNumber: "",
    toStatusCancel: "",
    toDate: "",
    toQty: 0,
    tInNumber: "193600007",
    iReapTInDocNumber: "",
    tInStatusCancel: "N",
    tInDate: "14.04.19",
    tInQty: 13,
    itrRemarks: "Closed",
    toRemarks: "",
    updatedAt: "2026-11-15T00:00:00Z"
  },
  {
    id: "rep-9",
    rowNo: 9,
    brand: "COLUMBIA SPORTSWEAR",
    itrNumber: "193300008",
    itrStatus: "Closed",
    itrDate: "12.04.19",
    fromWh: "ROXDSSEI",
    toWh: "YRG10001",
    reason: "EOS Pull Out",
    itrQty: 25,
    toNumber: "193500009",
    iReapToDocNumber: "0ROXDSSEI19041201001",
    toStatusCancel: "N",
    toDate: "12.04.19",
    toQty: 25,
    tInNumber: "193600008",
    iReapTInDocNumber: "0YRG1000119041401001",
    tInStatusCancel: "N",
    tInDate: "14.04.19",
    tInQty: 25,
    itrRemarks: "Closed",
    toRemarks: "EOS Complete",
    updatedAt: "2026-11-15T00:00:00Z"
  },
  {
    id: "rep-10",
    rowNo: 10,
    brand: "COLUMBIA SPORTSWEAR",
    itrNumber: "193300009",
    itrStatus: "Closed",
    itrDate: "12.04.19",
    fromWh: "ROXDSSCP",
    toWh: "YRG10001",
    reason: "EOS Pull Out",
    itrQty: 10,
    toNumber: "193500008",
    iReapToDocNumber: "0ROXDSSCP19041201001",
    toStatusCancel: "N",
    toDate: "12.04.19",
    toQty: 10,
    tInNumber: "193600009",
    iReapTInDocNumber: "0YRG1000119041401002",
    tInStatusCancel: "N",
    tInDate: "14.04.19",
    tInQty: 10,
    itrRemarks: "Closed",
    toRemarks: "EOS Complete",
    updatedAt: "2026-11-15T00:00:00Z"
  },
  {
    id: "rep-11",
    rowNo: 11,
    brand: "COLUMBIA SPORTSWEAR",
    itrNumber: "193300010",
    itrStatus: "Closed",
    itrDate: "12.04.19",
    fromWh: "CSWDSSPS",
    toWh: "YRG10001",
    reason: "EOS Pull Out",
    itrQty: 13,
    toNumber: "193500006",
    iReapToDocNumber: "0CSWDSSPS19041201001",
    toStatusCancel: "N",
    toDate: "12.04.19",
    toQty: 13,
    tInNumber: "193600010",
    iReapTInDocNumber: "0YRG1000119041401003",
    tInStatusCancel: "N",
    tInDate: "14.04.19",
    tInQty: 13,
    itrRemarks: "Closed",
    toRemarks: "EOS Complete",
    updatedAt: "2026-11-15T00:00:00Z"
  },
  {
    id: "rep-12",
    rowNo: 12,
    brand: "COLUMBIA SPORTSWEAR",
    itrNumber: "193300011",
    itrStatus: "Closed",
    itrDate: "12.04.19",
    fromWh: "CSWDSMPI",
    toWh: "YRG10001",
    reason: "EOS Pull Out",
    itrQty: 17,
    toNumber: "193500005",
    iReapToDocNumber: "0CSWDSMPI19041201001",
    toStatusCancel: "N",
    toDate: "12.04.19",
    toQty: 17,
    tInNumber: "193600011",
    iReapTInDocNumber: "0YRG1000119041401004",
    tInStatusCancel: "N",
    tInDate: "14.04.19",
    tInQty: 17,
    itrRemarks: "Closed",
    toRemarks: "EOS Complete",
    updatedAt: "2026-11-15T00:00:00Z"
  },
  {
    id: "rep-13",
    rowNo: 13,
    brand: "COLUMBIA SPORTSWEAR",
    itrNumber: "193300012",
    itrStatus: "Closed",
    itrDate: "12.04.19",
    fromWh: "ROXDSCGI",
    toWh: "YRG10001",
    reason: "EOS Pull Out",
    itrQty: 17,
    toNumber: "193500007",
    iReapToDocNumber: "0ROXDSCGI19041201001",
    toStatusCancel: "N",
    toDate: "12.04.19",
    toQty: 17,
    tInNumber: "193600012",
    iReapTInDocNumber: "0YRG1000119041401005",
    tInStatusCancel: "N",
    tInDate: "14.04.19",
    tInQty: 17,
    itrRemarks: "Closed",
    toRemarks: "EOS Complete",
    updatedAt: "2026-11-15T00:00:00Z"
  },
  {
    id: "rep-14",
    rowNo: 14,
    brand: "FITFLOP",
    itrNumber: "193300013",
    itrStatus: "Closed",
    itrDate: "12.04.19",
    fromWh: "FFLDSMPM",
    toWh: "FFLDSSEI",
    reason: "Inter-Store Transfer",
    itrQty: 127,
    toNumber: "193500037",
    iReapToDocNumber: "0FFLDSMPM19041801001",
    toStatusCancel: "N",
    toDate: "18.04.19",
    toQty: 127,
    tInNumber: "193600013",
    iReapTInDocNumber: "0FFLDSSEI19041901001",
    tInStatusCancel: "N",
    tInDate: "19.04.19",
    tInQty: 127,
    itrRemarks: "Closed sesuai SJ",
    toRemarks: "Transfer diterima",
    updatedAt: "2026-11-15T00:00:00Z"
  },
  {
    id: "rep-15",
    rowNo: 15,
    brand: "FITFLOP",
    itrNumber: "193300014",
    itrStatus: "Closed",
    itrDate: "12.04.19",
    fromWh: "FFLDSMTS",
    toWh: "FFLDSSPB",
    reason: "Inter-Store Transfer",
    itrQty: 71,
    toNumber: "193500010",
    iReapToDocNumber: "0FFLDSMTS19041301001",
    toStatusCancel: "N",
    toDate: "13.04.19",
    toQty: 71,
    tInNumber: "193600014",
    iReapTInDocNumber: "0FFLDSSPB19041501001",
    tInStatusCancel: "N",
    tInDate: "15.04.19",
    tInQty: 71,
    itrRemarks: "Closed sesuai SJ",
    toRemarks: "Transfer diterima",
    updatedAt: "2026-11-15T00:00:00Z"
  },
  {
    id: "rep-16",
    rowNo: 16,
    brand: "TIMBUK2",
    itrNumber: "193300015",
    itrStatus: "Closed",
    itrDate: "13.04.19",
    fromWh: "YRG10001",
    toWh: "BPKDSCGI",
    reason: "Replenishment",
    itrQty: 18,
    toNumber: "193500011",
    iReapToDocNumber: "0YRG1000119041301001",
    toStatusCancel: "N",
    toDate: "13.04.19",
    toQty: 18,
    tInNumber: "193600015",
    iReapTInDocNumber: "0BPKDSCGI19041501001",
    tInStatusCancel: "N",
    tInDate: "15.04.19",
    tInQty: 18,
    itrRemarks: "Closed",
    toRemarks: "OK",
    updatedAt: "2026-11-15T00:00:00Z"
  },
  {
    id: "rep-17",
    rowNo: 17,
    brand: "HERSCHEL",
    itrNumber: "193300016",
    itrStatus: "Closed",
    itrDate: "13.04.19",
    fromWh: "YRG10001",
    toWh: "BPKDSSEI",
    reason: "Replenishment",
    itrQty: 30,
    toNumber: "193500012",
    iReapToDocNumber: "0YRG1000119041301002",
    toStatusCancel: "N",
    toDate: "13.04.19",
    toQty: 30,
    tInNumber: "193600016",
    iReapTInDocNumber: "0BPKDSSEI19041501001",
    tInStatusCancel: "N",
    tInDate: "15.04.19",
    tInQty: 30,
    itrRemarks: "Closed",
    toRemarks: "OK",
    updatedAt: "2026-11-15T00:00:00Z"
  },
  {
    id: "rep-18",
    rowNo: 18,
    brand: "HERSCHEL",
    itrNumber: "193300017",
    itrStatus: "TIn",
    itrDate: "14.04.19",
    fromWh: "YRG10001",
    toWh: "HERDSLAV",
    reason: "Replenishment",
    itrQty: 16,
    toNumber: "193500013",
    iReapToDocNumber: "0YRG1000119041401006",
    toStatusCancel: "N",
    toDate: "15.04.19",
    toQty: 16,
    tInNumber: "",
    iReapTInDocNumber: "",
    tInStatusCancel: "",
    tInDate: "",
    tInQty: 0,
    itrRemarks: "Dalam perjalanan ke store",
    toRemarks: "Menunggu TIn store",
    updatedAt: "2026-11-15T00:00:00Z"
  },
  {
    id: "rep-19",
    rowNo: 19,
    brand: "FITFLOP",
    itrNumber: "193300018",
    itrStatus: "TIn",
    itrDate: "14.04.19",
    fromWh: "FFLDSMTS",
    toWh: "FFLDSSEI",
    reason: "Inter-Store Transfer",
    itrQty: 24,
    toNumber: "193500014",
    iReapToDocNumber: "0FFLDSMTS19041401001",
    toStatusCancel: "N",
    toDate: "15.04.19",
    toQty: 24,
    tInNumber: "",
    iReapTInDocNumber: "",
    tInStatusCancel: "",
    tInDate: "",
    tInQty: 0,
    itrRemarks: "Menunggu konfirmasi TIn store",
    toRemarks: "Sudah kirim kurir",
    updatedAt: "2026-11-15T00:00:00Z"
  },
  {
    id: "rep-20",
    rowNo: 20,
    brand: "HERSCHEL",
    itrNumber: "193300019",
    itrStatus: "Open",
    itrDate: "15.04.19",
    fromWh: "YRG10001",
    toWh: "BPKDSSPI",
    reason: "Replenishment",
    itrQty: 18,
    toNumber: "",
    iReapToDocNumber: "",
    toStatusCancel: "",
    toDate: "",
    toQty: 0,
    tInNumber: "",
    iReapTInDocNumber: "",
    tInStatusCancel: "",
    tInDate: "",
    tInQty: 0,
    itrRemarks: "Menunggu proses TOut gudang",
    toRemarks: "",
    updatedAt: "2026-11-15T00:00:00Z"
  },
  {
    id: "rep-21",
    rowNo: 21,
    brand: "HERSCHEL",
    itrNumber: "193300020",
    itrStatus: "Open",
    itrDate: "15.04.19",
    fromWh: "YRG10001",
    toWh: "HERDSSPS",
    reason: "Replenishment",
    itrQty: 12,
    toNumber: "",
    iReapToDocNumber: "",
    toStatusCancel: "",
    toDate: "",
    toQty: 0,
    tInNumber: "",
    iReapTInDocNumber: "",
    tInStatusCancel: "",
    tInDate: "",
    tInQty: 0,
    itrRemarks: "Antrian picking pagi",
    toRemarks: "",
    updatedAt: "2026-11-15T00:00:00Z"
  },
  {
    id: "rep-22",
    rowNo: 22,
    brand: "TIMBUK2",
    itrNumber: "193300021",
    itrStatus: "Open",
    itrDate: "15.04.19",
    fromWh: "YRG10001",
    toWh: "BPKDSCGI",
    reason: "Replenishment",
    itrQty: 32,
    toNumber: "",
    iReapToDocNumber: "",
    toStatusCancel: "",
    toDate: "",
    toQty: 0,
    tInNumber: "",
    iReapTInDocNumber: "",
    tInStatusCancel: "",
    tInDate: "",
    tInQty: 0,
    itrRemarks: "Siap cetak picking list",
    toRemarks: "",
    updatedAt: "2026-11-15T00:00:00Z"
  },
  {
    id: "rep-23",
    rowNo: 23,
    brand: "COLUMBIA SPORTSWEAR",
    itrNumber: "193300022",
    itrStatus: "Open",
    itrDate: "15.04.19",
    fromWh: "CSWDSSPS",
    toWh: "YRG10001",
    reason: "Stock Consolidation",
    itrQty: 14,
    toNumber: "",
    iReapToDocNumber: "",
    toStatusCancel: "",
    toDate: "",
    toQty: 0,
    tInNumber: "",
    iReapTInDocNumber: "",
    tInStatusCancel: "",
    tInDate: "",
    tInQty: 0,
    itrRemarks: "Baru dibuat",
    toRemarks: "",
    updatedAt: "2026-11-15T00:00:00Z"
  },
  {
    id: "rep-24",
    rowNo: 24,
    brand: "HERSCHEL",
    itrNumber: "193300023",
    itrStatus: "Cancel Y",
    itrDate: "15.04.19",
    fromWh: "YRG10001",
    toWh: "HERDSCGI",
    reason: "Replenishment",
    itrQty: 8,
    toNumber: "",
    iReapToDocNumber: "",
    toStatusCancel: "",
    toDate: "",
    toQty: 0,
    tInNumber: "",
    iReapTInDocNumber: "",
    tInStatusCancel: "",
    tInDate: "",
    tInQty: 0,
    itrRemarks: "Dibatalkan - revisi alokasi SKU",
    toRemarks: "",
    updatedAt: "2026-11-15T00:00:00Z"
  }
];
var SEED_ITR_RECORDS = SEED_ITR_REPORT_RECORDS.map((r, idx) => {
  const fromStore = SEED_STORES.find((s2) => s2.warehouseCode === r.fromWh);
  const toStore = SEED_STORES.find((s2) => s2.warehouseCode === r.toWh);
  return {
    id: `itr-${idx + 1}`,
    rowNo: idx + 1,
    prepare: r.itrStatus === "Closed" || r.itrStatus === "TIn" ? "DONE" : r.itrStatus === "Cancel Y" ? "" : "PICKING",
    filter: fromStore?.warehouseName ?? "YUNA REGULAR",
    storeName: toStore?.warehouseName ?? r.toWh,
    customerVendorCode: "",
    dateCopy: r.itrDate,
    datePicking: r.itrDate,
    postingDate: r.itrDate,
    dateOfUpdate: r.tInDate || r.toDate || r.itrDate,
    dueDate: "22.04.19",
    generationTime: `${String(8 + Math.floor(idx / 4)).padStart(2, "0")}:${String(idx * 15 % 60).padStart(2, "0")}`,
    brand: r.brand,
    ...EMPTY_DELIVERY_TRACKING_DEFAULTS,
    deliveryBrand: r.brand,
    itrNumber: r.itrNumber,
    itrDate: r.itrDate,
    reason: r.reason,
    fromWarehouse: r.fromWh,
    toWarehouse: r.toWh,
    itrQty: r.itrQty,
    totalQty: 0,
    toNumber: r.toNumber,
    iReapToDocNumber: r.iReapToDocNumber,
    toStatusCancel: r.toStatusCancel,
    tOutDate: r.toDate,
    tOutQty: r.toQty,
    tInNumber: r.tInNumber,
    iReapTInDocNumber: r.iReapTInDocNumber,
    tInStatusCancel: r.tInStatusCancel,
    tInDate: r.tInDate,
    tInQty: r.tInQty,
    status: r.itrStatus,
    remarks: r.itrRemarks,
    toRemarks: r.toRemarks,
    creationTimeInclSecs: `${String(8 + Math.floor(idx / 4)).padStart(2, "0")}${String(idx * 15 % 60).padStart(2, "0")}12`,
    updateFullTime: `${String(8 + Math.floor(idx / 4)).padStart(2, "0")}:${String(idx * 15 % 60).padStart(2, "0")}:12`,
    cancelationDate: "",
    creationDate: r.itrDate,
    dateOfReporting: "",
    documentDate: "",
    updatedAt: r.updatedAt
  };
});
var SEED_ITR_LIST_RECORDS = [
  {
    id: "lst-1",
    rowNo: 1,
    dateCopy: "10.04.19",
    documentNumber: "193300001",
    postingDate: "10.04.19",
    dateOfUpdate: "12.04.19",
    dueDate: "17.04.19",
    generationTime: "08:45",
    filter: "YUNA REGULAR",
    toWarehouseCode: "BPKDSSPI",
    storeName: "BRATPACK PONDOK INDAH MALL",
    customerVendorCode: "C-BPK-002",
    totalQuantity: 22,
    remarks: "Replenishment Regular",
    documentStatus: "Closed",
    updatedAt: "2026-11-15T00:00:00Z"
  },
  {
    id: "lst-2",
    rowNo: 2,
    dateCopy: "12.04.19",
    documentNumber: "193300013",
    postingDate: "12.04.19",
    dateOfUpdate: "18.04.19",
    dueDate: "19.04.19",
    generationTime: "11:45",
    filter: "YUNA REGULAR",
    toWarehouseCode: "FFLDSSEI",
    storeName: "FITFLOP SENAYAN CITY",
    customerVendorCode: "C-FFL-002",
    totalQuantity: 127,
    remarks: "Inter-Store Transfer",
    documentStatus: "Closed",
    updatedAt: "2026-11-15T00:00:00Z"
  },
  {
    id: "lst-3",
    rowNo: 3,
    dateCopy: "14.04.19",
    documentNumber: "193300017",
    postingDate: "14.04.19",
    dateOfUpdate: "15.04.19",
    dueDate: "21.04.19",
    generationTime: "13:00",
    filter: "YUNA REGULAR",
    toWarehouseCode: "HERDSLAV",
    storeName: "SIS METRO LIPPO AVE - HERSCHEL",
    customerVendorCode: "C-HER-001",
    totalQuantity: 16,
    remarks: "Dalam Perjalanan",
    documentStatus: "Open",
    updatedAt: "2026-11-15T00:00:00Z"
  },
  {
    id: "lst-4",
    rowNo: 4,
    dateCopy: "10.04.19",
    documentNumber: "202100045",
    postingDate: "10.04.19",
    dateOfUpdate: "11.04.19",
    dueDate: "17.04.19",
    generationTime: "09:10",
    filter: "YUNA REGULAR",
    toWarehouseCode: "BPKDSCGI",
    storeName: "BRATPACK GRAND INDONESIA",
    customerVendorCode: "C-SO-001",
    totalQuantity: 40,
    remarks: "SO Replenishment",
    documentStatus: "Closed",
    updatedAt: "2026-11-15T00:00:00Z"
  }
];
var SEED_INTERCOMPANY_REPORT_RECORDS = [
  {
    id: "icr-1",
    rowNo: 1,
    prepare: "",
    filter: "",
    storeName: "",
    customerVendorCode: "PT GRANDIA PRIMATAMA SENTOSA",
    dateCopy: "",
    datePicking: "",
    postingDate: "",
    dateOfUpdate: "",
    dueDate: "",
    generationTime: "",
    brand: "TIMBUK2",
    ...EMPTY_DELIVERY_TRACKING_DEFAULTS,
    storeCode: "BPKDSCGI",
    poGps: "PO-GPS-9001",
    poStatus: "Closed",
    poStatusCancel: "N",
    poDate: "09.04.19",
    poQty: 40,
    poRemarks: "Order Q2",
    soYuna: "202100045",
    soStatus: "Closed",
    soStatusCancel: "N",
    soDate: "10.04.19",
    soQty: 40,
    soRemarks: "Confirmed",
    doYuna: "DO-YUN-7001",
    doStatus: "Closed",
    doStatusCancel: "N",
    doDate: "10.04.19",
    doQty: 40,
    doRemarks: "Picked",
    grpoGps: "GRPO-8001",
    grpoStatus: "Closed",
    grpoStatusCancel: "N",
    grpoDate: "12.04.19",
    grpoQty: 40,
    grpoRemarks: "Received Full",
    toNumber: "193500000",
    toDate: "10.04.19",
    toQty: 40,
    tiNumber: "193600002",
    iReapTiDocNumber: "0BPKDSCGI19041201001",
    tiDate: "12.04.19",
    tiQty: 40,
    toReturNumber: "",
    iReapToReturDocNumber: "",
    toReturDate: "",
    toReturQty: 0,
    reason: "Replenishment",
    tiReturNumber: "",
    tiReturDate: "",
    tiReturQty: 0,
    updatedAt: "2026-11-15T00:00:00Z"
  },
  {
    id: "icr-2",
    rowNo: 2,
    prepare: "",
    filter: "",
    storeName: "",
    customerVendorCode: "PT GRANDIA PRIMATAMA SENTOSA",
    dateCopy: "",
    datePicking: "",
    postingDate: "",
    dateOfUpdate: "",
    dueDate: "",
    generationTime: "",
    brand: "HERSCHEL",
    ...EMPTY_DELIVERY_TRACKING_DEFAULTS,
    storeCode: "HERDSLAV",
    poGps: "PO-GPS-9002",
    poStatus: "Open",
    poStatusCancel: "N",
    poDate: "14.04.19",
    poQty: 16,
    poRemarks: "Restock Herschel",
    soYuna: "202100046",
    soStatus: "Closed",
    soStatusCancel: "N",
    soDate: "14.04.19",
    soQty: 16,
    soRemarks: "Ready to ship",
    doYuna: "DO-YUN-7002",
    doStatus: "Open",
    doStatusCancel: "N",
    doDate: "15.04.19",
    doQty: 16,
    doRemarks: "In Transit",
    grpoGps: "",
    grpoStatus: "",
    grpoStatusCancel: "",
    grpoDate: "",
    grpoQty: 0,
    grpoRemarks: "",
    toNumber: "193500013",
    toDate: "15.04.19",
    toQty: 16,
    tiNumber: "",
    iReapTiDocNumber: "",
    tiDate: "",
    tiQty: 0,
    toReturNumber: "",
    iReapToReturDocNumber: "",
    toReturDate: "",
    toReturQty: 0,
    reason: "Replenishment",
    tiReturNumber: "",
    tiReturDate: "",
    tiReturQty: 0,
    updatedAt: "2026-11-15T00:00:00Z"
  }
];
var SEED_SO_REPORT_RECORDS = [
  {
    ...SEED_INTERCOMPANY_REPORT_RECORDS[0],
    id: "so-1",
    rowNo: 1,
    prepare: "DONE",
    filter: "YUNA REGULAR",
    storeName: "BRATPACK GRAND INDONESIA",
    dateCopy: "10.04.19",
    datePicking: "10.04.19",
    postingDate: "10.04.19",
    dateOfUpdate: "11.04.19",
    dueDate: "17.04.19",
    generationTime: "09:10",
    deliveryBrand: SEED_INTERCOMPANY_REPORT_RECORDS[0].brand
  },
  {
    ...SEED_INTERCOMPANY_REPORT_RECORDS[1],
    id: "so-2",
    rowNo: 2,
    prepare: "PICKING",
    filter: "YUNA REGULAR",
    storeName: "SIS METRO LIPPO AVE - HERSCHEL",
    dateCopy: "14.04.19",
    datePicking: "14.04.19",
    postingDate: "14.04.19",
    dateOfUpdate: "15.04.19",
    dueDate: "21.04.19",
    generationTime: "13:00",
    deliveryBrand: SEED_INTERCOMPANY_REPORT_RECORDS[1].brand
  }
];
var SEED_ITR_REPORT_GPS_RECORDS = [
  {
    id: "rep-gps-1",
    rowNo: 1,
    brand: "FITFLOP",
    itrNumber: "193300000",
    itrStatus: "Closed",
    itrDate: "11.04.19",
    fromWh: "RTGDPPIM",
    toWh: "GRG10001",
    reason: "Stock Consolidation",
    itrQty: 126,
    toNumber: "193500005",
    iReapToDocNumber: "ORTGDPPIM19041101002",
    toStatusCancel: "N",
    toDate: "11.04.19",
    toQty: 126,
    tInNumber: "193800002",
    iReapTInDocNumber: "",
    tInStatusCancel: "N",
    tInDate: "13.04.19",
    tInQty: 126,
    itrRemarks: "EP- NR-11191A FF",
    toRemarks: "EP- NR-11191A FF",
    updatedAt: "2026-11-15T00:00:00Z"
  },
  {
    id: "rep-gps-2",
    rowNo: 2,
    brand: "FITFLOP",
    itrNumber: "193300001",
    itrStatus: "Closed",
    itrDate: "11.04.19",
    fromWh: "RTGDPPIM",
    toWh: "GRG10001",
    reason: "Stock Consolidation",
    itrQty: 220,
    toNumber: "193500004",
    iReapToDocNumber: "ORTGDPPIM19041101001",
    toStatusCancel: "N",
    toDate: "11.04.19",
    toQty: 220,
    tInNumber: "193800001",
    iReapTInDocNumber: "",
    tInStatusCancel: "N",
    tInDate: "13.04.19",
    tInQty: 220,
    itrRemarks: "IRV - NR11191B - FLD",
    toRemarks: "IRV - NR11191B - FLD",
    updatedAt: "2026-11-15T00:00:00Z"
  },
  {
    id: "rep-gps-3",
    rowNo: 3,
    brand: "FITFLOP",
    itrNumber: "193300002",
    itrStatus: "Closed",
    itrDate: "11.04.19",
    fromWh: "RTGDPPIM",
    toWh: "GRG10001",
    reason: "Stock Consolidation",
    itrQty: 193,
    toNumber: "193500006",
    iReapToDocNumber: "ORTGDPPIM19041101003",
    toStatusCancel: "N",
    toDate: "11.04.19",
    toQty: 193,
    tInNumber: "193800003",
    iReapTInDocNumber: "",
    tInStatusCancel: "N",
    tInDate: "13.04.19",
    tInQty: 193,
    itrRemarks: "IRV-NR11191C-FLD",
    toRemarks: "IRV-NR11191C-FLD",
    updatedAt: "2026-11-15T00:00:00Z"
  },
  {
    id: "rep-gps-4",
    rowNo: 4,
    brand: "FITFLOP",
    itrNumber: "193300003",
    itrStatus: "Closed",
    itrDate: "11.04.19",
    fromWh: "RTGDPPIM",
    toWh: "GRG10001",
    reason: "Stock Consolidation",
    itrQty: 112,
    toNumber: "193500007",
    iReapToDocNumber: "ORTGDPPIM19041101004",
    toStatusCancel: "N",
    toDate: "11.04.19",
    toQty: 112,
    tInNumber: "193800004",
    iReapTInDocNumber: "",
    tInStatusCancel: "N",
    tInDate: "13.04.19",
    tInQty: 112,
    itrRemarks: "IRV-NR11191D-FLD",
    toRemarks: "IRV-NR11191D-FLD",
    updatedAt: "2026-11-15T00:00:00Z"
  },
  {
    id: "rep-gps-5",
    rowNo: 5,
    brand: "FITFLOP",
    itrNumber: "193300004",
    itrStatus: "Closed",
    itrDate: "11.04.19",
    fromWh: "RTGDPPIM",
    toWh: "GRG10001",
    reason: "Stock Consolidation",
    itrQty: 49,
    toNumber: "193500008",
    iReapToDocNumber: "ORTGDPPIM19041101005",
    toStatusCancel: "N",
    toDate: "11.04.19",
    toQty: 49,
    tInNumber: "193800005",
    iReapTInDocNumber: "",
    tInStatusCancel: "N",
    tInDate: "13.04.19",
    tInQty: 49,
    itrRemarks: "IRV-NR11191E-FLD",
    toRemarks: "IRV-NR11191E-FLD",
    updatedAt: "2026-11-15T00:00:00Z"
  },
  {
    id: "rep-gps-6",
    rowNo: 6,
    brand: "FITFLOP",
    itrNumber: "193300005",
    itrStatus: "Closed",
    itrDate: "11.04.19",
    fromWh: "RTGDPPIM",
    toWh: "GRG10001",
    reason: "Stock Consolidation",
    itrQty: 624,
    toNumber: "193500031",
    iReapToDocNumber: "ORTGDPPIM19041301001",
    toStatusCancel: "N",
    toDate: "13.04.19",
    toQty: 624,
    tInNumber: "193800046",
    iReapTInDocNumber: "",
    tInStatusCancel: "N",
    tInDate: "24.04.19",
    tInQty: 624,
    itrRemarks: "EP-FFL-11190A",
    toRemarks: "EP-FFL-11190A",
    updatedAt: "2026-11-15T00:00:00Z"
  },
  {
    id: "rep-gps-7",
    rowNo: 7,
    brand: "FITFLOP",
    itrNumber: "193300006",
    itrStatus: "Closed",
    itrDate: "11.04.19",
    fromWh: "RTGDPPIM",
    toWh: "GRG10001",
    reason: "Stock Consolidation",
    itrQty: 706,
    toNumber: "193500040",
    iReapToDocNumber: "ORTGDPPIM19041601001",
    toStatusCancel: "N",
    toDate: "16.04.19",
    toQty: 706,
    tInNumber: "193800045",
    iReapTInDocNumber: "",
    tInStatusCancel: "N",
    tInDate: "24.04.19",
    tInQty: 706,
    itrRemarks: "TRANSFER 5",
    toRemarks: "TRANSFER 5",
    updatedAt: "2026-11-15T00:00:00Z"
  },
  {
    id: "rep-gps-8",
    rowNo: 8,
    brand: "FITFLOP",
    itrNumber: "193300007",
    itrStatus: "Closed",
    itrDate: "11.04.19",
    fromWh: "RTGDPPIM",
    toWh: "GRG10001",
    reason: "Stock Consolidation",
    itrQty: 625,
    toNumber: "193500009",
    iReapToDocNumber: "ORTGDPPIM19041201001",
    toStatusCancel: "N",
    toDate: "12.04.19",
    toQty: 625,
    tInNumber: "193800006",
    iReapTInDocNumber: "",
    tInStatusCancel: "N",
    tInDate: "13.04.19",
    tInQty: 625,
    itrRemarks: "",
    toRemarks: "",
    updatedAt: "2026-11-15T00:00:00Z"
  },
  {
    id: "rep-gps-9",
    rowNo: 9,
    brand: "COLUMBIA SPORTSWEAR",
    itrNumber: "193300008",
    itrStatus: "Closed",
    itrDate: "12.04.19",
    fromWh: "CSWFSPIN",
    toWh: "CSWFSGCI",
    reason: "Inter-Store Transfer",
    itrQty: 14,
    toNumber: "193500014",
    iReapToDocNumber: "OCSWFSPIN19041201001",
    toStatusCancel: "N",
    toDate: "12.04.19",
    toQty: 14,
    tInNumber: "193800009",
    iReapTInDocNumber: "ICSWFSGCI19041301003",
    tInStatusCancel: "N",
    tInDate: "13.04.19",
    tInQty: 14,
    itrRemarks: "LITA-CSWFSPIN TO CSWFSCGI",
    toRemarks: "LITA-CSWFSPIN TO CSWFSCGI",
    updatedAt: "2026-11-15T00:00:00Z"
  },
  {
    id: "rep-gps-10",
    rowNo: 10,
    brand: "COLUMBIA SPORTSWEAR",
    itrNumber: "193300009",
    itrStatus: "Closed",
    itrDate: "12.04.19",
    fromWh: "CSWFSLAV",
    toWh: "CSWFSGCI",
    reason: "Inter-Store Transfer",
    itrQty: 9,
    toNumber: "193500013",
    iReapToDocNumber: "OCSWFSLAV19041201001",
    toStatusCancel: "N",
    toDate: "12.04.19",
    toQty: 9,
    tInNumber: "193800008",
    iReapTInDocNumber: "ICSWFSGCI19041301002",
    tInStatusCancel: "N",
    tInDate: "13.04.19",
    tInQty: 9,
    itrRemarks: "LITA-CSWFSLAV TO CSWFSGI",
    toRemarks: "LITA-CSWFSLAV TO CSWFSGI",
    updatedAt: "2026-11-15T00:00:00Z"
  },
  {
    id: "rep-gps-11",
    rowNo: 11,
    brand: "COLUMBIA SPORTSWEAR",
    itrNumber: "193300010",
    itrStatus: "Closed",
    itrDate: "12.04.19",
    fromWh: "CSWFSKKA",
    toWh: "CSWFSGCI",
    reason: "Inter-Store Transfer",
    itrQty: 16,
    toNumber: "193500012",
    iReapToDocNumber: "OCSWFSKKA19041201001",
    toStatusCancel: "N",
    toDate: "12.04.19",
    toQty: 16,
    tInNumber: "193800007",
    iReapTInDocNumber: "ICSWFSGCI19041301001",
    tInStatusCancel: "N",
    tInDate: "13.04.19",
    tInQty: 16,
    itrRemarks: "LITA-CSWFSKKA TO CSWFSGCI",
    toRemarks: "LITA-CSWFSKKA TO CSWFSGCI",
    updatedAt: "2026-11-15T00:00:00Z"
  },
  {
    id: "rep-gps-12",
    rowNo: 12,
    brand: "MRKT",
    itrNumber: "193300011",
    itrStatus: "Closed",
    itrDate: "12.04.19",
    fromWh: "RTGDPPIM",
    toWh: "GRG10001",
    reason: "Stock Consolidation",
    itrQty: 18,
    toNumber: "193500241",
    iReapToDocNumber: "ORTGDPPIM19050601001",
    toStatusCancel: "N",
    toDate: "06.05.19",
    toQty: 18,
    tInNumber: "193800170",
    iReapTInDocNumber: "",
    tInStatusCancel: "N",
    tInDate: "07.05.19",
    tInQty: 18,
    itrRemarks: "EP-MRKT TO BUDI BINTAN (WHOLESALE)",
    toRemarks: "EP-MRKT TO BUDI BINTAN (WHOLESALE)",
    updatedAt: "2026-11-15T00:00:00Z"
  },
  {
    id: "rep-gps-13",
    rowNo: 13,
    brand: "FITFLOP",
    itrNumber: "193300012",
    itrStatus: "Closed",
    itrDate: "11.04.19",
    fromWh: "RTGDPPIM",
    toWh: "GRG10001",
    reason: "Stock Consolidation",
    itrQty: 700,
    toNumber: "193500039",
    iReapToDocNumber: "ORTGDPPIM19041301002",
    toStatusCancel: "N",
    toDate: "16.04.19",
    toQty: 699,
    tInNumber: "193800029",
    iReapTInDocNumber: "",
    tInStatusCancel: "N",
    tInDate: "18.04.19",
    tInQty: 699,
    itrRemarks: "TRANSFER 4",
    toRemarks: "TRANSFER 4",
    updatedAt: "2026-11-15T00:00:00Z"
  },
  {
    id: "rep-gps-14",
    rowNo: 14,
    brand: "FITFLOP",
    itrNumber: "193300013",
    itrStatus: "Closed",
    itrDate: "12.04.19",
    fromWh: "RTGDPKCI",
    toWh: "FFLDPKCI",
    reason: "Inter-Store Transfer",
    itrQty: 135,
    toNumber: "193500029",
    iReapToDocNumber: "ORTGDPKCI19041201016",
    toStatusCancel: "N",
    toDate: "12.04.19",
    toQty: 135,
    tInNumber: "193800023",
    iReapTInDocNumber: "IFFLDPKCI19041201015",
    tInStatusCancel: "N",
    tInDate: "12.04.19",
    tInQty: 135,
    itrRemarks: "FFL KUNCIT - GREEN 1",
    toRemarks: "FFL KUNCIT - GREEN 1",
    updatedAt: "2026-11-15T00:00:00Z"
  },
  {
    id: "rep-gps-15",
    rowNo: 15,
    brand: "FITFLOP",
    itrNumber: "193300014",
    itrStatus: "Closed",
    itrDate: "12.04.19",
    fromWh: "RTGDPKCI",
    toWh: "FFLDPKCI",
    reason: "Inter-Store Transfer",
    itrQty: 210,
    toNumber: "193500022",
    iReapToDocNumber: "ORTGDPKCI19041201008",
    toStatusCancel: "N",
    toDate: "12.04.19",
    toQty: 210,
    tInNumber: "193800017",
    iReapTInDocNumber: "IFFLDPKCI19041201008",
    tInStatusCancel: "N",
    tInDate: "12.04.19",
    tInQty: 210,
    itrRemarks: "FF KUNCIT - YELLOW 1",
    toRemarks: "FF KUNCIT - YELLOW 1",
    updatedAt: "2026-11-15T00:00:00Z"
  },
  {
    id: "rep-gps-16",
    rowNo: 16,
    brand: "FITFLOP",
    itrNumber: "193300015",
    itrStatus: "Closed",
    itrDate: "12.04.19",
    fromWh: "RTGDPKCI",
    toWh: "FFLDPKCI",
    reason: "Inter-Store Transfer",
    itrQty: 299,
    toNumber: "193500023",
    iReapToDocNumber: "ORTGDPKCI19041201009",
    toStatusCancel: "N",
    toDate: "12.04.19",
    toQty: 299,
    tInNumber: "193800019",
    iReapTInDocNumber: "IFFLDPKCI19041201011",
    tInStatusCancel: "N",
    tInDate: "12.04.19",
    tInQty: 299,
    itrRemarks: "FITLOP KUNCIT - YELLOW 2",
    toRemarks: "FITLOP KUNCIT - YELLOW 2",
    updatedAt: "2026-11-15T00:00:00Z"
  },
  {
    id: "rep-gps-17",
    rowNo: 17,
    brand: "FITFLOP",
    itrNumber: "193300016",
    itrStatus: "Closed",
    itrDate: "12.04.19",
    fromWh: "RTGDPKCI",
    toWh: "FFLDPKCI",
    reason: "Inter-Store Transfer",
    itrQty: 303,
    toNumber: "193500024",
    iReapToDocNumber: "ORTGDPKCI19041201010",
    toStatusCancel: "N",
    toDate: "12.04.19",
    toQty: 303,
    tInNumber: "193800018",
    iReapTInDocNumber: "IFFLDPKCI19041201010",
    tInStatusCancel: "N",
    tInDate: "12.04.19",
    tInQty: 303,
    itrRemarks: "FITFLOP KUNCIT - YELLOW 3",
    toRemarks: "FITFLOP KUNCIT - YELLOW 3",
    updatedAt: "2026-11-15T00:00:00Z"
  },
  {
    id: "rep-gps-18",
    rowNo: 18,
    brand: "FITFLOP",
    itrNumber: "193300017",
    itrStatus: "Closed",
    itrDate: "12.04.19",
    fromWh: "RTGDPKCI",
    toWh: "FFLDPKCI",
    reason: "New Allocation",
    itrQty: 236,
    toNumber: "",
    iReapToDocNumber: "",
    toStatusCancel: "",
    toDate: "",
    toQty: 0,
    tInNumber: "",
    iReapTInDocNumber: "",
    tInStatusCancel: "",
    tInDate: "",
    tInQty: 0,
    itrRemarks: "FFL- GREEN 2",
    toRemarks: "",
    updatedAt: "2026-11-15T00:00:00Z"
  },
  {
    id: "rep-gps-19",
    rowNo: 19,
    brand: "FITFLOP",
    itrNumber: "193300018",
    itrStatus: "Closed",
    itrDate: "12.04.19",
    fromWh: "RTGDPKCI",
    toWh: "FFLDPKCI",
    reason: "Inter-Store Transfer",
    itrQty: 236,
    toNumber: "193500025",
    iReapToDocNumber: "ORTGDPKCI19041201012",
    toStatusCancel: "N",
    toDate: "12.04.19",
    toQty: 236,
    tInNumber: "193800024",
    iReapTInDocNumber: "IFFLDPKCI19041201016",
    tInStatusCancel: "N",
    tInDate: "12.04.19",
    tInQty: 236,
    itrRemarks: "FFL KUNCIT - GREEN 2",
    toRemarks: "FFL KUNCIT - GREEN 2",
    updatedAt: "2026-11-15T00:00:00Z"
  },
  {
    id: "rep-gps-20",
    rowNo: 20,
    brand: "FITFLOP",
    itrNumber: "193300019",
    itrStatus: "Closed",
    itrDate: "12.04.19",
    fromWh: "RTGDPKCI",
    toWh: "FFLDPKCI",
    reason: "Inter-Store Transfer",
    itrQty: 392,
    toNumber: "193500027",
    iReapToDocNumber: "ORTGDPKCI19041201014",
    toStatusCancel: "N",
    toDate: "12.04.19",
    toQty: 392,
    tInNumber: "193800021",
    iReapTInDocNumber: "IFFLDPKCI19041201013",
    tInStatusCancel: "N",
    tInDate: "12.04.19",
    tInQty: 392,
    itrRemarks: "FITFLOP KUNCIT - YELLOW 4",
    toRemarks: "FITFLOP KUNCIT - YELLOW 4",
    updatedAt: "2026-11-15T00:00:00Z"
  }
];
var SEED_ITR_GPS_RECORDS = SEED_ITR_REPORT_GPS_RECORDS.map((r, idx) => {
  const fromStore = SEED_STORES.find((s2) => s2.warehouseCode === r.fromWh);
  const toStore = SEED_STORES.find((s2) => s2.warehouseCode === r.toWh);
  return {
    id: `itr-gps-${idx + 1}`,
    rowNo: idx + 1,
    prepare: r.itrStatus === "Closed" || r.itrStatus === "TIn" ? "DONE" : r.itrStatus === "Cancel Y" ? "" : "PICKING",
    filter: fromStore?.warehouseName ?? r.fromWh,
    storeName: toStore?.warehouseName ?? r.toWh,
    customerVendorCode: "",
    dateCopy: r.itrDate,
    datePicking: r.itrDate,
    postingDate: r.itrDate,
    dateOfUpdate: r.tInDate || r.toDate || r.itrDate,
    dueDate: "22.04.19",
    generationTime: `${String(8 + Math.floor(idx / 4)).padStart(2, "0")}:${String(idx * 15 % 60).padStart(2, "0")}`,
    brand: r.brand,
    ...EMPTY_DELIVERY_TRACKING_DEFAULTS,
    deliveryBrand: r.brand,
    itrNumber: r.itrNumber,
    itrDate: r.itrDate,
    reason: r.reason,
    fromWarehouse: r.fromWh,
    toWarehouse: r.toWh,
    itrQty: r.itrQty,
    totalQty: 0,
    toNumber: r.toNumber,
    iReapToDocNumber: r.iReapToDocNumber,
    toStatusCancel: r.toStatusCancel,
    tOutDate: r.toDate,
    tOutQty: r.toQty,
    tInNumber: r.tInNumber,
    iReapTInDocNumber: r.iReapTInDocNumber,
    tInStatusCancel: r.tInStatusCancel,
    tInDate: r.tInDate,
    tInQty: r.tInQty,
    status: r.itrStatus,
    remarks: r.itrRemarks,
    toRemarks: r.toRemarks,
    creationTimeInclSecs: `${String(8 + Math.floor(idx / 4)).padStart(2, "0")}${String(idx * 15 % 60).padStart(2, "0")}32`,
    updateFullTime: `${String(8 + Math.floor(idx / 4)).padStart(2, "0")}:${String(idx * 15 % 60).padStart(2, "0")}:32`,
    cancelationDate: "",
    creationDate: r.itrDate,
    dateOfReporting: "",
    documentDate: "",
    updatedAt: r.updatedAt
  };
});
var SO_WHOLESALE_SAMPLE_TUPLES = [
  ["HERSCHEL", "CWOD0001", "PT GRANDIA PRIMATAMA SENTOSA", "191000000", "Closed", "N", "192100000", "10.04.19", 22, "SHE - HERSCHEL BP STM", "191100985", "Closed", "N", "16.04.19", 22, "SHE - HERSCHEL BP STM Based On Sales Orders 191000000."],
  ["HERSCHEL", "CWOD0001", "PT GRANDIA PRIMATAMA SENTOSA", "191000001", "Closed", "N", "192100002", "10.04.19", 68, "SHE - HERSCHEL BP SENCY", "191100719", "Closed", "N", "12.04.19", 68, "SHE - HERSCHEL BP SENCY Based On Sales Orders 191000001."],
  ["HYDRO FLASK", "CWOD0001", "PT GRANDIA PRIMATAMA SENTOSA", "191000002", "Closed", "N", "192100001", "10.04.19", 27, "HEL - Hydro Flask Replenishment", "191100554", "Closed", "N", "10.04.19", 27, "HEL - Hydro Flask Replenishment Based On Sales Orders 191000002."],
  ["HERSCHEL", "CWOD0001", "PT GRANDIA PRIMATAMA SENTOSA", "191000003", "Closed", "N", "192100003", "10.04.19", 26, "SUL - HERSCHEL REPLENISHMENT", "191100649", "Closed", "N", "11.04.19", 26, "SUL - HERSCHEL REPLENISHMENT Based On Sales Orders 191000003."],
  ["HERSCHEL", "CWOD0001", "PT GRANDIA PRIMATAMA SENTOSA", "191000004", "Closed", "N", "192100004", "10.04.19", 57, "SHE - HERSCHEL BP PIM", "191100718", "Closed", "N", "12.04.19", 57, "SHE - HERSCHEL BP PIM Based On Sales Orders 191000004."],
  ["HERSCHEL", "CWOD0001", "PT GRANDIA PRIMATAMA SENTOSA", "191000005", "Closed", "N", "192100005", "10.04.19", 64, "FIR - HERSCHEL REPLANISHMENT", "191100650", "Closed", "N", "11.04.19", 64, "FIR - HERSCHEL REPLANISHMENT Based On Sales Orders 191000005."],
  ["HERSCHEL", "CWOD0001", "PT GRANDIA PRIMATAMA SENTOSA", "191000006", "Closed", "N", "192100006", "10.04.19", 68, "IRV - HERSCHEL - REPLENISHMENT", "191100651", "Closed", "N", "11.04.19", 68, "IRV - HERSCHEL - REPLENISHMENT Based On Sales Orders 191000006."],
  ["TRAVELON", "CWOD0001", "PT GRANDIA PRIMATAMA SENTOSA", "191000007", "Closed", "N", "192100008", "10.04.19", 16, "EP-TRAVELON FLIGHT01GANCIT", "191101011", "Closed", "N", "16.04.19", 16, "EP-TRAVELON FLIGHT01GANCIT Based On Sales Orders 191000007."],
  ["TRAVELON", "CWOD0001", "PT GRANDIA PRIMATAMA SENTOSA", "191000008", "Closed", "N", "192100007", "10.04.19", 31, "EP-TRAVELON BPSTMORIZ", "191101012", "Closed", "N", "16.04.19", 31, "EP-TRAVELON BPSTMORIZ Based On Sales Orders 191000008."],
  ["COLUMBIA SPORTSWEAR", "CWOD0001", "PT GRANDIA PRIMATAMA SENTOSA", "191000009", "Closed", "N", "192100009", "13.04.19", 25, "FROM ROXDSSEI - 193500009", "191101851", "Closed", "N", "22.04.19", 25, "FROM ROXDSSEI - 193500009 Based On Sales Orders 191000009."],
  ["COLUMBIA SPORTSWEAR", "CWOD0001", "PT GRANDIA PRIMATAMA SENTOSA", "191000010", "Closed", "N", "192100010", "13.04.19", 13, "FROM CSWDSSPS - 193500006", "191101852", "Closed", "N", "22.04.19", 13, "FROM CSWDSSPS - 193500006 Based On Sales Orders 191000010."],
  ["COLUMBIA SPORTSWEAR", "CWOD0001", "PT GRANDIA PRIMATAMA SENTOSA", "191000011", "Closed", "N", "192100011", "13.04.19", 10, "FROM ROXDSSCP - 193500008", "191101853", "Closed", "N", "22.04.19", 10, "FROM ROXDSSCP - 193500008 Based On Sales Orders 191000011."],
  ["COLUMBIA SPORTSWEAR", "CWOD0001", "PT GRANDIA PRIMATAMA SENTOSA", "191000012", "Closed", "N", "192100012", "13.04.19", 17, "FROM CSWDSMPI - 193500005", "191101849", "Closed", "N", "22.04.19", 17, "FROM CSWDSMPI - 193500005 Based On Sales Orders 191000012."],
  ["COLUMBIA SPORTSWEAR", "CWOD0001", "PT GRANDIA PRIMATAMA SENTOSA", "191000013", "Closed", "N", "192100013", "13.04.19", 17, "FROM ROXDSCGI - 193500007", "191101850", "Closed", "N", "22.04.19", 17, "FROM ROXDSCGI - 193500007 Based On Sales Orders 191000013."],
  ["HEDGREN", "COOL0001", "ONLINE DINOMARKET BRATPACK", "191000014", "Closed", "N", "BPEWC7R", "15.04.19", 1, "DELIVERD ALREADY TGL 8 APRIL 2019 BPEWC7R", "191100984", "Closed", "N", "16.04.19", 1, "DELIVERD ALREADY TGL 8 APRIL 2019 BPEWC7R Based On Sales Orders 191000014."],
  ["BRIXTON", "COOL0001", "ONLINE DINOMARKET BRATPACK", "191000015", "Closed", "N", "BP9QPYB", "15.04.19", 6, "DELIVERY ALREADY TGL 8 APRIL 2019 BP9QPYB", "191101999", "Closed", "N", "23.04.19", 6, "DELIVERY ALREADY TGL 8 APRIL 2019 BP9QPYB Based On Sales Orders 191000015."],
  ["COLUMBIA SPORTSWEAR", "COOL0002", "ONLINE DINOMARKET COLUMBIA", "191000016", "Closed", "N", "CLY8PFV", "15.04.19", 4, "DELIVERY ALREADY TGL 8 APRIL 2019 CLY8PFV", "191102000", "Closed", "N", "23.04.19", 4, "DELIVERY ALREADY TGL 8 APRIL 2019 CLY8PFV Based On Sales Orders 191000016."],
  ["FITFLOP", "CCOL0001", "PT SHOPEE INTERNATIONAL INDONESIA", "191000017", "Closed", "N", "19041115571474U", "15.04.19", 1, "Delivery Already 8 April 2019 19041115571474U", "191102001", "Closed", "N", "23.04.19", 1, "Delivery Already 8 April 2019 19041115571474U Based On Sales Orders 191000017."],
  ["FITFLOP", "CCOL0001", "PT SHOPEE INTERNATIONAL INDONESIA", "191000018", "Closed", "N", "19041210501QX3M", "15.04.19", 1, "Delivery Already 12 April 2019 19041210501QX3M", "191102002", "Closed", "N", "23.04.19", 1, "Delivery Already 12 April 2019 19041210501QX3M Based On Sales Orders 191000018."],
  ["FITFLOP", "CCOL0001", "PT SHOPEE INTERNATIONAL INDONESIA", "191000019", "Closed", "N", "190412142619WUV", "15.04.19", 1, "Delivery Already 12 April 2019 190412142619WUV", "191102003", "Closed", "N", "23.04.19", 1, "Delivery Already 12 April 2019 190412142619WUV Based On Sales Orders 191000019."],
  ["HERSCHEL", "CCOL0002", "PT ECART SERVICES INDONESIA (LAZADA)", "191000020", "Closed", "N", "2.59595E+14", "15.04.19", 1, "Delivery Already 09 April 2019 259594900458111", "191102004", "Closed", "N", "23.04.19", 1, "Delivery Already 09 April 2019 259594900458111 Based On Sales Orders 191000020."],
  ["HERSCHEL", "CCOL0002", "PT ECART SERVICES INDONESIA (LAZADA)", "191000021", "Closed", "N", "2.5927E+14", "15.04.19", 1, "Delivery Already 10 April 2019 259269678258111", "191102005", "Closed", "N", "23.04.19", 1, "Delivery Already 10 April 2019 259269678258111 Based On Sales Orders 191000021."],
  ["HERSCHEL", "CCOL0002", "PT ECART SERVICES INDONESIA (LAZADA)", "191000022", "Closed", "N", "2.60078E+14", "15.04.19", 1, "Delivery Already 10 April 2019 260078135770784", "191102006", "Closed", "N", "23.04.19", 1, "Delivery Already 10 April 2019 260078135770784 Based On Sales Orders 191000022."],
  ["FITFLOP", "CCOL0002", "PT ECART SERVICES INDONESIA (LAZADA)", "191000023", "Closed", "N", "2.54477E+14", "15.04.19", 1, "Delivery Already 27 Maret 2019 254477482228596", "191102007", "Closed", "N", "23.04.19", 1, "Delivery Already 27 Maret 2019 254477482228596 Based On Sales Orders 191000023."],
  ["FITFLOP", "CCOL0002", "PT ECART SERVICES INDONESIA (LAZADA)", "191000024", "Closed", "N", "2.5533E+14", "15.04.19", 1, "Delivery Already 27 Maret 2019 255329651358128", "191102008", "Closed", "N", "23.04.19", 1, "Delivery Already 27 Maret 2019 255329651358128 Based On Sales Orders 191000024."],
  ["FITFLOP", "CCOL0002", "PT ECART SERVICES INDONESIA (LAZADA)", "191000025", "Closed", "N", "2.59491E+14", "15.04.19", 1, "Delivery Already 08 April 2019 259491157559505", "191102009", "Closed", "N", "23.04.19", 1, "Delivery Already 08 April 2019 259491157559505 Based On Sales Orders 191000025."],
  ["FITFLOP", "CCOL0002", "PT ECART SERVICES INDONESIA (LAZADA)", "191000026", "Closed", "N", "2.5997E+14", "15.04.19", 1, "Delivery Already 10 April 2019 259969995755285", "191102010", "Closed", "N", "23.04.19", 1, "Delivery Already 10 April 2019 259969995755285 Based On Sales Orders 191000026."],
  ["FITFLOP", "CCOL0002", "PT ECART SERVICES INDONESIA (LAZADA)", "191000027", "Closed", "N", "2.59509E+14", "15.04.19", 1, "Delivery Already 11 April 2019 259508629444322", "191102011", "Closed", "N", "23.04.19", 1, "Delivery Already 11 April 2019 259508629444322 Based On Sales Orders 191000027."],
  ["SALOMON", "CCOL0002", "PT ECART SERVICES INDONESIA (LAZADA)", "191000028", "Closed", "N", "2.55343E+14", "15.04.19", 1, "Delivery Already on 8 April 2019 255342856342390", "191102012", "Closed", "N", "23.04.19", 1, "Delivery Already on 8 April 2019 255342856342390 Based On Sales Orders 191000028."],
  ["HEALTHY BACK BAG", "CCOL0002", "PT ECART SERVICES INDONESIA (LAZADA)", "191000029", "Closed", "N", "2.58085E+14", "15.04.19", 1, "delivery already 15 april 2019 258084748289650", "191102013", "Closed", "N", "23.04.19", 1, "delivery already 15 april 2019 258084748289650 Based On Sales Orders 191000029."],
  ["MRKT", "CWOD0001", "PT GRANDIA PRIMATAMA SENTOSA", "191000047", "Closed", "N", "192100014", "15.04.19", 10, "EP-MRKT 150419 -BP STM", "191102100", "Closed", "N", "23.04.19", 10, "EP-MRKT 150419 -BP STM Based On Sales Orders 191000047."]
];
function buildSoWholesaleSeed(prefix) {
  return SO_WHOLESALE_SAMPLE_TUPLES.map((t, idx) => ({
    id: `${prefix}-${idx + 1}`,
    rowNo: idx + 1,
    brand: t[0],
    customerCode: t[1],
    customerName: t[2],
    soNumber: t[3],
    soStatus: t[4],
    soStatusCancel: t[5],
    refNumber: t[6],
    soDate: t[7],
    soQty: t[8],
    remarksSo: t[9],
    doNumber: t[10],
    doStatus: t[11],
    doStatusCancel: t[12],
    doDate: t[13],
    doQty: t[14],
    remarksDelivery: t[15],
    updatedAt: "2026-11-15T00:00:00Z"
  }));
}
var SEED_SO_WHOLESALE_YUNA_RECORDS = buildSoWholesaleSeed("sow-yuna");
var SEED_SO_WHOLESALE_GPS_RECORDS = buildSoWholesaleSeed("sow-gps");
var SEED_SO_GPS_REPORT_RECORDS = SEED_SO_WHOLESALE_GPS_RECORDS.slice(0, 5).map(
  (ws, idx) => ({
    id: `so-gps-${idx + 1}`,
    rowNo: idx + 1,
    prepare: ws.doStatus === "Closed" ? "DONE" : "PICKING",
    filter: "YUNA REGULAR",
    storeName: ws.customerName,
    customerVendorCode: ws.customerName,
    dateCopy: ws.soDate,
    datePicking: ws.soDate,
    postingDate: ws.soDate,
    dateOfUpdate: ws.doDate || ws.soDate,
    dueDate: ws.doDate || ws.soDate,
    generationTime: `09:${String(idx * 10).padStart(2, "0")}`,
    brand: ws.brand,
    ...EMPTY_DELIVERY_TRACKING_DEFAULTS,
    deliveryBrand: ws.brand,
    storeCode: ws.customerCode,
    poGps: ws.refNumber,
    poStatus: ws.soStatus,
    poStatusCancel: ws.soStatusCancel,
    poDate: ws.soDate,
    poQty: ws.soQty,
    poRemarks: ws.remarksSo,
    soYuna: ws.soNumber,
    soStatus: ws.soStatus,
    soStatusCancel: ws.soStatusCancel,
    soDate: ws.soDate,
    soQty: ws.soQty,
    soRemarks: ws.remarksSo,
    doYuna: ws.doNumber,
    doStatus: ws.doStatus,
    doStatusCancel: ws.doStatusCancel,
    doDate: ws.doDate,
    doQty: ws.doQty,
    doRemarks: ws.remarksDelivery,
    grpoGps: "",
    grpoStatus: "",
    grpoStatusCancel: "",
    grpoDate: "",
    grpoQty: 0,
    grpoRemarks: "",
    toNumber: "",
    toDate: "",
    toQty: 0,
    tiNumber: "",
    iReapTiDocNumber: "",
    tiDate: "",
    tiQty: 0,
    toReturNumber: "",
    iReapToReturDocNumber: "",
    toReturDate: "",
    toReturQty: 0,
    reason: "",
    tiReturNumber: "",
    tiReturDate: "",
    tiReturQty: 0,
    updatedAt: ws.updatedAt
  })
);
var INITIAL_APP_STATE = {
  itrRecords: SEED_ITR_RECORDS,
  itrGpsRecords: SEED_ITR_GPS_RECORDS,
  itrReportRecords: SEED_ITR_REPORT_RECORDS,
  itrReportGpsRecords: SEED_ITR_REPORT_GPS_RECORDS,
  soReportRecords: SEED_SO_REPORT_RECORDS,
  soGpsReportRecords: SEED_SO_GPS_REPORT_RECORDS,
  soWholesaleYunaRecords: SEED_SO_WHOLESALE_YUNA_RECORDS,
  soWholesaleGpsRecords: SEED_SO_WHOLESALE_GPS_RECORDS,
  intercompanyReportRecords: SEED_INTERCOMPANY_REPORT_RECORDS,
  itrListRecords: SEED_ITR_LIST_RECORDS,
  stores: SEED_STORES
};

// serverAi.ts
import { GoogleGenAI, Type } from "@google/genai";
var ALLOWED_MODELS = /* @__PURE__ */ new Set(["gemini-4-hydrogen", "gemini-3.5-flash-lite"]);
var ALLOWED_ACTIONS = /* @__PURE__ */ new Set([
  "select_source",
  "merge_append",
  "combine_sheets",
  "join_lookup",
  "group_sum",
  "deduplicate",
  "compare_diff",
  "filter_rows",
  "exclude_inactive",
  "split_rows",
  "sort_rows",
  "add_total_row",
  "format_dates",
  "conditional_column",
  "recap_summary",
  "build_custom_table",
  "project_columns",
  "exclude_columns",
  "add_percentage_column",
  "apply_example_format",
  "apply_formula_column",
  "audit_fix_formulas",
  "pivot_table",
  "text_to_columns",
  "flash_fill",
  "find_extreme",
  "workdays_calc",
  "configure_excel_features",
  "generate_chart",
  "formula_compatibility_test",
  "excel_to_word",
  "generate_report",
  "generate_letter",
  "update_word_doc",
  "fill_word_template",
  "export_file",
  "save_template",
  "save_format",
  "apply_saved_format",
  "verify_result",
  "inspect_templates"
]);
function getValidGeminiApiKey() {
  const raw = (process.env.GEMINI_API_KEY || "").trim();
  if (!raw || raw === "MY_GEMINI_API_KEY") return null;
  return raw;
}
var cachedClient = null;
var cachedKey = null;
function getGeminiClient() {
  const apiKey = getValidGeminiApiKey();
  if (!apiKey) return null;
  if (!cachedClient || cachedKey !== apiKey) {
    cachedClient = new GoogleGenAI({
      apiKey,
      httpOptions: {
        headers: {
          "User-Agent": "aistudio-build"
        }
      }
    });
    cachedKey = apiKey;
  }
  return cachedClient;
}
var PLAN_RESPONSE_SCHEMA = {
  type: Type.OBJECT,
  properties: {
    intentSummary: {
      type: Type.STRING,
      description: "Ringkasan singkat rencana eksekusi dalam bahasa Indonesia."
    },
    clarification: {
      type: Type.OBJECT,
      description: "Isi HANYA jika instruksi benar-benar ambigu atau sumber file wajib belum tersedia sehingga perlu klarifikasi pengguna.",
      properties: {
        question: { type: Type.STRING },
        reason: { type: Type.STRING },
        options: {
          type: Type.ARRAY,
          items: {
            type: Type.OBJECT,
            properties: {
              label: { type: Type.STRING },
              command: { type: Type.STRING }
            },
            required: ["label", "command"]
          }
        }
      },
      required: ["question", "reason", "options"]
    },
    steps: {
      type: Type.ARRAY,
      description: "Langkah-langkah berurutan yang akan dieksekusi langsung oleh Excel Engine & Word Engine.",
      items: {
        type: Type.OBJECT,
        properties: {
          action: {
            type: Type.STRING,
            description: "Salah satu dari: select_source, merge_append, combine_sheets, join_lookup, group_sum, deduplicate, compare_diff, filter_rows, exclude_inactive, split_rows, sort_rows, add_total_row, format_dates, conditional_column, recap_summary, build_custom_table, project_columns, exclude_columns, add_percentage_column, apply_example_format, apply_formula_column, audit_fix_formulas, pivot_table, text_to_columns, flash_fill, find_extreme, workdays_calc, configure_excel_features, generate_chart, formula_compatibility_test, excel_to_word, generate_report, generate_letter, update_word_doc, fill_word_template, export_file, save_template, save_format, apply_saved_format, verify_result, inspect_templates"
          },
          label: {
            type: Type.STRING,
            description: "Deskripsi singkat langkah kerja dalam bahasa Indonesia."
          },
          sources: {
            type: Type.ARRAY,
            items: { type: Type.STRING },
            description: 'ID template, nama template, ID file upload, atau "__ACTIVE__" untuk hasil sebelumnya.'
          },
          groupBy: {
            type: Type.ARRAY,
            items: { type: Type.STRING },
            description: "Kolom pengelompokan / deduplikasi."
          },
          keyColumn: {
            type: Type.STRING,
            description: "Kolom kunci untuk VLOOKUP/XLOOKUP/INDEX_MATCH atau compare_diff."
          },
          rightKeyColumn: {
            type: Type.STRING,
            description: "Kolom kunci di tabel kedua jika namanya berbeda."
          },
          valueColumns: {
            type: Type.ARRAY,
            items: { type: Type.STRING },
            description: "Kolom nilai/Qty untuk SUM/SUMIF/AVG atau kolom yang diambil saat lookup."
          },
          aggregation: {
            type: Type.STRING,
            description: "Salah satu dari: SUM, SUMIF, SUMIFS, COUNTIF, COUNTIFS, AVG"
          },
          lookupMode: {
            type: Type.STRING,
            description: "Salah satu dari: VLOOKUP, XLOOKUP, INDEX_MATCH"
          },
          filters: {
            type: Type.ARRAY,
            items: {
              type: Type.OBJECT,
              properties: {
                column: { type: Type.STRING },
                operator: {
                  type: Type.STRING,
                  description: "eq, neq, gt, gte, lt, lte, contains, not_contains, is_empty, is_not_empty"
                },
                value: { type: Type.STRING }
              },
              required: ["column", "operator", "value"]
            }
          },
          splitSecondaryLabel: {
            type: Type.STRING,
            description: 'Nama dataset terpisah saat menggunakan split_rows (mis. "Barang Tanpa Kode").'
          },
          sortDirection: {
            type: Type.STRING,
            description: "asc atau desc"
          },
          sortBy: {
            type: Type.STRING,
            description: "Nama kolom pengurutan."
          },
          outputColumn: {
            type: Type.STRING,
            description: "Nama kolom output untuk conditional_column (IF/IFS)."
          },
          conditionalRules: {
            type: Type.ARRAY,
            items: {
              type: Type.OBJECT,
              properties: {
                column: { type: Type.STRING },
                operator: { type: Type.STRING },
                value: { type: Type.STRING },
                resultLabel: { type: Type.STRING }
              },
              required: ["column", "operator", "value", "resultLabel"]
            }
          },
          defaultLabel: {
            type: Type.STRING
          },
          formulaTemplate: {
            type: Type.STRING,
            description: 'Template rumus Excel per baris (mis. "=B{row}*C{row}" atau "=NETWORKDAYS(A{row},B{row})").'
          },
          autoRepairFormulas: { type: Type.BOOLEAN },
          pivotRowColumn: { type: Type.STRING },
          pivotColColumn: { type: Type.STRING },
          pivotValueColumn: { type: Type.STRING },
          pivotAgg: { type: Type.STRING, description: "SUM, AVG, COUNT, MAX, atau MIN" },
          sourceColumn: { type: Type.STRING },
          delimiter: { type: Type.STRING },
          flashFillPattern: {
            type: Type.STRING,
            description: "prefix, suffix, upper, proper, initials, year, atau digits"
          },
          extremeMode: { type: Type.STRING, description: "max atau min" },
          extremeTopN: { type: Type.NUMBER },
          startDateColumn: { type: Type.STRING },
          endDateColumn: { type: Type.STRING },
          namedRangeName: { type: Type.STRING },
          protectSheet: { type: Type.BOOLEAN },
          asExcelTable: { type: Type.BOOLEAN },
          chartType: { type: Type.STRING, description: "bar, line, atau pie" },
          chartTitle: { type: Type.STRING },
          docTitle: { type: Type.STRING },
          docRecipient: { type: Type.STRING },
          docSubject: { type: Type.STRING },
          docSender: { type: Type.STRING },
          docBodyNotes: { type: Type.STRING },
          exportFormat: {
            type: Type.STRING,
            description: "xlsx, xls, docx, atau pdf"
          },
          saveTemplateName: { type: Type.STRING },
          formatName: {
            type: Type.STRING,
            description: "Nama format kerja pada Memori untuk save_format atau apply_saved_format."
          },
          requestedColumns: {
            type: Type.ARRAY,
            items: { type: Type.STRING },
            description: "Daftar tepat nama kolom sesuai urutan perintah pengguna untuk build_custom_table atau project_columns."
          },
          excludedColumns: {
            type: Type.ARRAY,
            items: { type: Type.STRING },
            description: "Daftar nama kolom yang diminta pengguna untuk tidak dimasukkan / dihapus (exclude_columns)."
          },
          includeRowCount: { type: Type.BOOLEAN },
          includePercentage: { type: Type.BOOLEAN },
          includeTotalRow: { type: Type.BOOLEAN },
          includeChart: { type: Type.BOOLEAN },
          includeSourceColumn: { type: Type.BOOLEAN },
          includeConclusion: { type: Type.BOOLEAN },
          onlyDifferences: { type: Type.BOOLEAN },
          exampleFileId: { type: Type.STRING },
          dateFormatStyle: {
            type: Type.STRING,
            description: "Gaya format tanggal untuk action format_dates: long_id (10 April 2019), full_weekday_id (Rabu, 10 April 2019), short_id (10 Apr 2019), month_year_id (April 2019), month_only_id (April), dmy_dot (10.04.19), dmy_slash (10/04/2019), iso (2019-04-10)."
          }
        },
        required: ["action", "label"]
      }
    },
    outputSpec: {
      type: Type.OBJECT,
      description: "Kontrak spesifikasi output persis sesuai perintah pengguna (tanpa asumsi tambahan).",
      properties: {
        outputType: {
          type: Type.STRING,
          description: "excel_table, merged_excel, multi_sheet_excel, custom_table, pivot_table, recap, comparison, chart, word_document, word_report, official_letter, pdf_document, example_format, formula_audit"
        },
        requestedColumns: {
          type: Type.ARRAY,
          items: { type: Type.STRING }
        },
        strictColumnMode: { type: Type.BOOLEAN },
        includePercentage: { type: Type.BOOLEAN },
        includeRowCount: { type: Type.BOOLEAN },
        includeTotalRow: { type: Type.BOOLEAN },
        includeChart: { type: Type.BOOLEAN },
        includeConclusion: { type: Type.BOOLEAN },
        includeSourceColumn: { type: Type.BOOLEAN },
        exampleFileId: { type: Type.STRING },
        requestedFileFormat: { type: Type.STRING }
      }
    },
    suggestedFollowUps: {
      type: Type.ARRAY,
      items: { type: Type.STRING },
      description: "Maksimal 3 saran perintah lanjutan singkat dalam bahasa Indonesia."
    }
  },
  required: ["intentSummary", "steps"]
};
async function generateWithRetry(ai, model, systemInstruction, userContent) {
  let lastErr;
  for (let attempt = 0; attempt < 2; attempt += 1) {
    try {
      return await ai.models.generateContent({
        model,
        contents: userContent,
        config: {
          systemInstruction,
          responseMimeType: "application/json",
          responseSchema: PLAN_RESPONSE_SCHEMA
        }
      });
    } catch (err) {
      lastErr = err;
      const msg = err instanceof Error ? err.message : String(err);
      if (attempt === 0 && /503|unavailable|timeout|ECONNRESET/i.test(msg)) {
        await new Promise((r) => setTimeout(r, 600));
        continue;
      }
      throw err;
    }
  }
  throw lastErr;
}
function registerAiRoutes(app) {
  app.get("/api/ai/status", (_req, res) => {
    res.json({
      geminiConfigured: Boolean(getValidGeminiApiKey()),
      models: Array.from(ALLOWED_MODELS)
    });
  });
  app.post("/api/ai/interpret", async (req, res) => {
    const body = req.body ?? {};
    const prompt = typeof body.prompt === "string" ? body.prompt.trim() : "";
    const requestedModel = typeof body.model === "string" ? body.model.trim() : "gemini-4-hydrogen";
    if (!prompt) {
      res.status(400).json({ error: "Perintah tidak boleh kosong." });
      return;
    }
    if (prompt.length > 4e3) {
      res.status(400).json({ error: "Perintah terlalu panjang (maksimal 4.000 karakter)." });
      return;
    }
    if (!ALLOWED_MODELS.has(requestedModel)) {
      res.status(400).json({ error: "Model AI yang dipilih tidak didukung." });
      return;
    }
    const ai = getGeminiClient();
    if (!ai) {
      res.status(503).json({
        error: "GEMINI_API_KEY belum terkonfigurasi di server. Periksa panel Settings > Secrets atau gunakan Mode Lokal (Gratis) yang berjalan penuh di perangkat Anda."
      });
      return;
    }
    const templates = Array.isArray(body.templates) ? body.templates.slice(0, 20) : [];
    const uploadedFiles = Array.isArray(body.uploadedFiles) ? body.uploadedFiles.slice(0, 10) : [];
    const selectedTemplateIds = Array.isArray(body.selectedTemplateIds) ? body.selectedTemplateIds.filter((x) => typeof x === "string").slice(0, 10) : [];
    const activeResult = body.activeResult && typeof body.activeResult === "object" ? body.activeResult : null;
    const memoryContext = body.memoryContext && typeof body.memoryContext === "object" ? body.memoryContext : null;
    const recentHistory = Array.isArray(body.recentHistory) ? body.recentHistory.slice(-6) : [];
    const systemInstruction = [
      "Anda adalah Professional AI Work Agent & Exact Instruction Execution Planner untuk aplikasi operasional PT. YUNA ASIA (ITR \xB7 TOut \xB7 TIn \xB7 SO \xB7 Intercompany \xB7 Store Name).",
      "ATURAN UTAMA (EXACT INSTRUCTION EXECUTION & FLEKSIBILITAS FILE ASLI): APA YANG DIPERINTAHKAN PENGGUNA = APA YANG HARUS DIHASILKAN APLIKASI, dengan mengikuti struktur kolom asli dari file/template sumber.",
      "DILARANG KERAS membuat asumsi atau memaksakan format baku (seperti memaksa tabel Brand | Total ITR Qty | Total TO Qty | Total TIn Qty | Kontribusi (%)): JANGAN otomatis membuat recap_summary, kolom Jumlah Baris, kolom Kontribusi (%), baris TOTAL, grafik/chart, atau kolom Sumber Data kecuali pengguna SECARA EKSPLISIT memintanya!",
      "Aturan penting:",
      '1. Gunakan ID template persis seperti daftar templates ("tpl-itr", "tpl-itr-report", "tpl-so", dll.) atau ID uploadedFiles atau "__ACTIVE__" untuk melanjutkan hasil tabel aktif sebelumnya secara in-place. Jika pengguna meng-upload file baru dan tidak menyebut template bawaan atau "hasil sebelumnya", PRIORITASKAN file yang di-upload.',
      "2. Jika pengguna meminta operasi tingkat baris (tampilkan data, filter, urutkan, hapus duplikat, ubah format tanggal, tambah kolom rumus, hapus kolom), PERTAHANKAN SELURUH KOLOM ASLI dari file sumber tanpa merangkum atau menghilangkan kolom lain.",
      '3. Jika pengguna meminta kolom spesifik (mis. "Buatkan tabel dengan kolom Brand, Total Qty, dan Persentase", "Tampilkan kolom Wilayah, Customer, Omzet", atau "Buat rekap dengan kolom Cabang dan Total Omzet"), WAJIB gunakan "project_columns" (jika tanpa agregasi) atau "build_custom_table" (jika ada agregasi/persentase) dengan requestedColumns persis sesuai nama dan urutan yang diminta, serta set outputSpec.strictColumnMode = true.',
      '4. Jika pengguna meminta menambahkan persentase pada tabel aktif (mis. "Tambahkan persentase"), gunakan select_source(["__ACTIVE__"]) lalu "add_percentage_column" agar tabel yang sama dimodifikasi tanpa membuat ulang rekap baru.',
      '5. Jika pengguna meminta mengikuti format file contoh yang di-upload (mis. "Buat format Excel seperti contoh yang saya upload"), gunakan "apply_example_format" dengan exampleFileId mengarah ke file contoh tersebut (jangan gabungkan baris file contoh ke data sumber).',
      '6. Untuk "pivot_table" dan "recap_summary": set includeRowCount=false, includePercentage=false, includeTotalRow=false, includeChart=false KECUALI diminta secara eksplisit oleh pengguna. Gunakan nama kolom persis seperti pada file sumber (jangan selalu mengasumsikan Brand atau ITR Qty jika file memiliki kolom lain seperti Wilayah, Customer, Omzet, Penjualan, dll.).',
      '7. Untuk "group_sum": set includeRowCount=false KECUALI pengguna meminta jumlah baris/COUNTIF. Isi valueColumns hanya dengan kolom angka yang diminta pengguna jika disebut secara spesifik. Jika pengguna meminta "jangan sampai ada kode barang yang dobel, kalau ada kode yang sama jumlahkan Qty-nya", gunakan merge_append lalu group_sum berdasarkan Kode Barang (JANGAN deduplicate sebelum group_sum).',
      '8. Untuk "merge_append": set includeSourceColumn=false KECUALI pengguna meminta kolom sumber data. Jika pengguna hanya meminta "Gabungkan template 1 dan template 2", berhenti di merge_append (JANGAN tambahkan recap_summary atau total row). NAMUN jika pengguna meminta menyatukan pilihan yang dicentang / beberapa template / beberapa file ke dalam 1 file Excel dengan MASING-MASING SHEET terpisah (mis. "menjadi satu file namun masing masing sheet", "per sheet", "beda sheet", "sheet terpisah"), WAJIB gunakan action "combine_sheets" dengan sources berisi seluruh template/file yang dipilih dan set outputSpec.outputType="multi_sheet_excel" (JANGAN gunakan merge_append).',
      '9. Untuk laporan Word dengan kesimpulan ("Ubah data ini menjadi laporan Word dengan tabel dan kesimpulan"), gunakan "excel_to_word" atau "generate_report" dengan includeConclusion=true dan outputSpec.outputType="word_report".',
      '10. Gunakan "exclude_inactive", "split_rows", "save_format", "apply_saved_format", "update_word_doc", "verify_result", "workdays_calc", "find_extreme", "apply_formula_column", "audit_fix_formulas", "text_to_columns", "flash_fill", "configure_excel_features", "generate_chart", "format_dates", dan "formula_compatibility_test" hanya bila sesuai perintah pengguna.',
      '11. Jika instruksi pengguna benar-benar ambigu (misalnya menyuruh "jumlahkan Qty" padahal file memiliki beberapa kolom Qty berbeda seperti Qty Masuk & Qty Keluar tanpa menyebut mana yang dimaksud), isi field clarification dengan pertanyaan singkat + opsi pilihan.',
      '12. FORMAT TANGGAL WORKSPACE (DD.MM.YY): Semua tanggal pada data aplikasi dan Excel mengikuti aturan TANGGAL paling kiri, BULAN di tengah, TAHUN paling kanan (contoh: "10.04.19" berarti tanggal 10, bulan 04 / April, tahun 2019 \u2014 BUKAN 4 Oktober). Jika pengguna menyebut tanggal atau bulan dalam tulisan huruf (mis. "bulan April 2019", "tanggal 10 April 2019", "sepuluh April 2019", "dari 1 April sampai 15 April 2019"), gunakan "filter_rows" dengan column="Tanggal" (atau kolom tanggal spesifik) dan value tulisan huruf tersebut karena mesin otomatis mencocokkannya ke DD.MM.YY. Jika pengguna meminta mengubah tampilan tanggal ke tulisan huruf, gunakan action "format_dates" dengan dateFormatStyle="long_id" (atau "full_weekday_id"/"short_id"/"month_year_id"). Untuk rekap per bulan atau per tahun, gunakan "group_sum" dengan groupBy=["Bulan"] atau ["Tahun"].'
    ].join("\n");
    const userContent = JSON.stringify(
      {
        perintahPengguna: prompt,
        templateDipilihPengguna: selectedTemplateIds,
        daftarTemplateTersedia: templates,
        fileUploadTersedia: uploadedFiles,
        hasilAktifSebelumnya: activeResult,
        memoriPengguna: memoryContext,
        riwayatPercakapanTerakhir: recentHistory
      },
      null,
      2
    );
    try {
      const response = await generateWithRetry(ai, requestedModel, systemInstruction, userContent);
      const rawText = (response.text ?? "").trim();
      if (!rawText) {
        res.status(502).json({ error: "Gemini mengembalikan respons kosong." });
        return;
      }
      const parsed = JSON.parse(rawText);
      const rawSteps = Array.isArray(parsed.steps) ? parsed.steps : [];
      const validatedSteps = rawSteps.filter(
        (s2) => typeof s2.action === "string" && ALLOWED_ACTIONS.has(s2.action)
      );
      const hasClarification = parsed.clarification && typeof parsed.clarification.question === "string" && parsed.clarification.question.trim().length > 0;
      if (validatedSteps.length === 0 && !hasClarification) {
        res.status(422).json({
          error: "Gemini tidak menghasilkan langkah eksekusi yang valid untuk perintah ini. Coba perjelas instruksi atau gunakan Mode Lokal (Gratis)."
        });
        return;
      }
      res.json({
        model: requestedModel,
        plan: {
          intentSummary: typeof parsed.intentSummary === "string" && parsed.intentSummary.trim() ? parsed.intentSummary.trim() : "Rencana eksekusi disusun oleh Gemini AI",
          steps: validatedSteps,
          outputSpec: parsed.outputSpec && typeof parsed.outputSpec === "object" ? parsed.outputSpec : void 0,
          suggestedFollowUps: Array.isArray(parsed.suggestedFollowUps) ? parsed.suggestedFollowUps.filter((x) => typeof x === "string").slice(0, 4) : [],
          clarification: hasClarification ? {
            question: parsed.clarification.question.trim(),
            reason: parsed.clarification?.reason?.trim() || "Diperlukan klarifikasi tambahan.",
            options: Array.isArray(parsed.clarification?.options) ? parsed.clarification.options.filter((o) => typeof o.label === "string" && typeof o.command === "string").slice(0, 4) : []
          } : void 0
        }
      });
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      if (/RESOURCE_EXHAUSTED|429|quota/i.test(msg)) {
        res.status(429).json({
          error: "Kuota Gemini API sedang tercapai (429). Anda dapat meningkatkan kuota API key di panel Settings > Secrets atau beralih ke Mode Lokal (Gratis) untuk memproses Excel & Word tanpa batas."
        });
        return;
      }
      if (/API_KEY_INVALID|PERMISSION_DENIED|403|401/i.test(msg)) {
        res.status(403).json({
          error: "API key Gemini tidak valid atau tidak memiliki izin. Silakan periksa konfigurasi di panel Settings > Secrets, atau gunakan Mode Lokal (Gratis)."
        });
        return;
      }
      if (/NOT_FOUND|404/i.test(msg)) {
        res.status(404).json({
          error: `Model ${requestedModel} tidak ditemukan di endpoint API saat ini. Coba ganti model lain atau gunakan Mode Lokal (Gratis).`
        });
        return;
      }
      res.status(500).json({
        error: `Gagal memproses perintah dengan Gemini AI: ${msg.slice(0, 220)}`
      });
    }
  });
}

// src/types/customization.ts
var DEFAULT_NAV_GROUPS_CONFIG = [
  { id: "Operasional", label: "Operasional" },
  { id: "Laporan", label: "Laporan" },
  { id: "Master Data", label: "Master Data" },
  { id: "Analitik", label: "Analitik" },
  { id: "Asisten", label: "Asisten" }
];
function createDefaultAppCustomization() {
  return {
    brandTitle: "PT. YUNA ASIA",
    brandSubtitle: "ITR \xB7 TOut \xB7 TIn",
    groups: DEFAULT_NAV_GROUPS_CONFIG.map((g) => ({ ...g })),
    navOverrides: {},
    kpiLabels: {},
    columnLabelOverrides: {},
    hiddenColumns: {},
    customTables: [],
    updatedAt: (/* @__PURE__ */ new Date(0)).toISOString()
  };
}
function normalizeAppCustomization(raw) {
  const base = createDefaultAppCustomization();
  if (!raw || typeof raw !== "object") return base;
  const obj = raw;
  const rawBrandTitle = typeof obj.brandTitle === "string" && obj.brandTitle.trim() ? obj.brandTitle.trim().slice(0, 80) : base.brandTitle;
  const brandTitle = rawBrandTitle === "PT. GPD" || rawBrandTitle === "PT. GPS" ? "PT. YUNA ASIA" : rawBrandTitle;
  const brandSubtitle = typeof obj.brandSubtitle === "string" ? obj.brandSubtitle.trim().slice(0, 100) : base.brandSubtitle;
  const rawGroups = Array.isArray(obj.groups) ? obj.groups : [];
  const seenGroupIds = /* @__PURE__ */ new Set();
  const groups = [];
  for (const g of rawGroups) {
    if (!g || typeof g !== "object") continue;
    const id = typeof g.id === "string" ? g.id.trim().slice(0, 60) : "";
    const label = typeof g.label === "string" ? g.label.trim().slice(0, 60) : "";
    if (!id || !label || seenGroupIds.has(id)) continue;
    seenGroupIds.add(id);
    groups.push({ id, label, isCustom: Boolean(g.isCustom) });
  }
  for (const def of DEFAULT_NAV_GROUPS_CONFIG) {
    if (!seenGroupIds.has(def.id)) {
      seenGroupIds.add(def.id);
      groups.push({ ...def });
    }
  }
  const navOverrides = {};
  if (obj.navOverrides && typeof obj.navOverrides === "object") {
    for (const [tabId, ov] of Object.entries(obj.navOverrides)) {
      if (!ov || typeof ov !== "object") continue;
      const clean = {};
      if (typeof ov.label === "string" && ov.label.trim()) clean.label = ov.label.trim().slice(0, 80);
      if (typeof ov.subtitle === "string") clean.subtitle = ov.subtitle.trim().slice(0, 160);
      if (typeof ov.groupId === "string" && seenGroupIds.has(ov.groupId)) clean.groupId = ov.groupId;
      if (typeof ov.hidden === "boolean") clean.hidden = ov.hidden;
      if (typeof ov.order === "number" && Number.isFinite(ov.order)) clean.order = ov.order;
      if (Object.keys(clean).length > 0) navOverrides[tabId] = clean;
    }
  }
  const kpiLabels = {};
  if (obj.kpiLabels && typeof obj.kpiLabels === "object") {
    const validKeys = ["ALL", "Open", "TIn", "Closed", "Cancel Y"];
    for (const k of validKeys) {
      const val = obj.kpiLabels[k];
      if (typeof val === "string" && val.trim()) {
        kpiLabels[k] = val.trim().slice(0, 60);
      }
    }
  }
  const columnLabelOverrides = {};
  if (obj.columnLabelOverrides && typeof obj.columnLabelOverrides === "object") {
    for (const [tblKey, colMap] of Object.entries(obj.columnLabelOverrides)) {
      if (!colMap || typeof colMap !== "object") continue;
      const cleanMap = {};
      for (const [colKey, label] of Object.entries(colMap)) {
        if (typeof label === "string" && label.trim()) {
          cleanMap[colKey] = label.trim().slice(0, 80);
        }
      }
      if (Object.keys(cleanMap).length > 0) columnLabelOverrides[tblKey] = cleanMap;
    }
  }
  const hiddenColumns = {};
  if (obj.hiddenColumns && typeof obj.hiddenColumns === "object") {
    for (const [tblKey, cols] of Object.entries(obj.hiddenColumns)) {
      if (!Array.isArray(cols)) continue;
      const cleanCols = Array.from(
        new Set(cols.filter((c) => typeof c === "string" && c.trim().length > 0))
      );
      if (cleanCols.length > 0) hiddenColumns[tblKey] = cleanCols;
    }
  }
  const customTables = [];
  if (Array.isArray(obj.customTables)) {
    const seenTableIds = /* @__PURE__ */ new Set();
    for (const tbl of obj.customTables) {
      if (!tbl || typeof tbl !== "object") continue;
      const id = typeof tbl.id === "string" ? tbl.id.trim().slice(0, 64) : "";
      const label = typeof tbl.label === "string" ? tbl.label.trim().slice(0, 80) : "";
      if (!id || !label || seenTableIds.has(id)) continue;
      seenTableIds.add(id);
      const cols = [];
      const seenColKeys = /* @__PURE__ */ new Set();
      if (Array.isArray(tbl.columns)) {
        for (const c of tbl.columns) {
          if (!c || typeof c !== "object") continue;
          const key = typeof c.key === "string" ? c.key.trim().slice(0, 64) : "";
          const cLabel = typeof c.label === "string" ? c.label.trim().slice(0, 80) : "";
          if (!key || !cLabel || seenColKeys.has(key)) continue;
          seenColKeys.add(key);
          const type = c.type === "number" || c.type === "decimal" || c.type === "date" || c.type === "status" ? c.type : "text";
          cols.push({
            key,
            label: cLabel,
            type,
            width: typeof c.width === "string" ? c.width : "150px"
          });
        }
      }
      if (cols.length === 0) {
        cols.push({ key: "col_1", label: "Kolom 1", type: "text", width: "160px" });
      }
      const rows = [];
      if (Array.isArray(tbl.rows)) {
        for (let i = 0; i < tbl.rows.length; i += 1) {
          const r = tbl.rows[i];
          if (!r || typeof r !== "object") continue;
          const cleanRow = {
            id: typeof r.id === "string" && r.id ? r.id : `crow-${i + 1}`,
            rowNo: typeof r.rowNo === "number" && Number.isFinite(r.rowNo) ? r.rowNo : i + 1,
            updatedAt: typeof r.updatedAt === "string" && r.updatedAt ? r.updatedAt : (/* @__PURE__ */ new Date()).toISOString()
          };
          for (const col of cols) {
            const v = r[col.key];
            if (col.type === "number" || col.type === "decimal") {
              const num = typeof v === "number" ? v : Number.parseFloat(String(v ?? "").replace(/,/g, ""));
              cleanRow[col.key] = Number.isFinite(num) ? num : 0;
            } else {
              cleanRow[col.key] = v === void 0 || v === null ? "" : String(v);
            }
          }
          rows.push(cleanRow);
        }
      }
      const groupId = typeof tbl.groupId === "string" && seenGroupIds.has(tbl.groupId) ? tbl.groupId : "Laporan";
      customTables.push({
        id,
        label,
        subtitle: typeof tbl.subtitle === "string" ? tbl.subtitle.trim().slice(0, 160) : "Tabel kustom manual",
        groupId,
        columns: cols,
        rows,
        createdAt: typeof tbl.createdAt === "string" ? tbl.createdAt : (/* @__PURE__ */ new Date()).toISOString(),
        updatedAt: typeof tbl.updatedAt === "string" ? tbl.updatedAt : (/* @__PURE__ */ new Date()).toISOString()
      });
    }
  }
  return {
    brandTitle,
    brandSubtitle,
    groups,
    navOverrides,
    kpiLabels,
    columnLabelOverrides,
    hiddenColumns,
    customTables,
    updatedAt: typeof obj.updatedAt === "string" ? obj.updatedAt : (/* @__PURE__ */ new Date()).toISOString()
  };
}

// src/lib/firestoreSanitize.ts
function clampStr(value, maxLength) {
  if (value === null || value === void 0) return "";
  const str = String(value);
  return str.length > maxLength ? str.slice(0, maxLength) : str;
}
function safeNum(value) {
  const num = typeof value === "number" ? value : Number.parseFloat(String(value ?? "0").replace(/,/g, ""));
  return Number.isFinite(num) ? num : 0;
}
function safeStatus(value) {
  const normalized = normalizeStatus(String(value ?? ""));
  if (normalized === "Open" || normalized === "TIn" || normalized === "Closed" || normalized === "Cancel Y" || normalized === "") {
    return normalized;
  }
  return "";
}

// src/lib/tableChunkCodec.ts
var TABLE_KEYS = [
  "itrRecords",
  "itrGpsRecords",
  "itrReportRecords",
  "itrReportGpsRecords",
  "soReportRecords",
  "soGpsReportRecords",
  "soWholesaleYunaRecords",
  "soWholesaleGpsRecords",
  "intercompanyReportRecords",
  "itrListRecords",
  "stores"
];
var TABLE_CHUNK_ENCODING = "tuple-v1";
function s(v, maxLen) {
  return clampStr(v, maxLen);
}
function n(v) {
  return safeNum(v);
}
function decodeItrRow(t) {
  return {
    id: String(t[0] ?? ""),
    rowNo: n(t[1]),
    updatedAt: s(t[2], 40) || (/* @__PURE__ */ new Date(0)).toISOString(),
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
    documentDate: s(t[61], 64)
  };
}
function decodeItrReportRow(t) {
  return {
    id: String(t[0] ?? ""),
    rowNo: n(t[1]),
    updatedAt: s(t[2], 40) || (/* @__PURE__ */ new Date(0)).toISOString(),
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
    toRemarks: s(t[22], 500)
  };
}
function decodePoReportRow(t) {
  return {
    id: String(t[0] ?? ""),
    rowNo: n(t[1]),
    updatedAt: s(t[2], 40) || (/* @__PURE__ */ new Date(0)).toISOString(),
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
    customerVendorCode: s(t[75], 160)
  };
}
function decodeItrListRow(t) {
  return {
    id: String(t[0] ?? ""),
    rowNo: n(t[1]),
    updatedAt: s(t[2], 40) || (/* @__PURE__ */ new Date(0)).toISOString(),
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
    documentStatus: s(t[15], 40)
  };
}
function decodeStoreRow(t) {
  return {
    id: String(t[0] ?? ""),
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
    creationDateHistory: s(t[27], 64)
  };
}
function decodeSoWholesaleRow(t) {
  return {
    id: String(t[0] ?? ""),
    rowNo: n(t[1]),
    updatedAt: s(t[2], 40) || (/* @__PURE__ */ new Date(0)).toISOString(),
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
    remarksDelivery: s(t[18], 500)
  };
}
function decodeTableChunk(tableKey, payload) {
  if (!payload || payload === "[]") return [];
  let parsed;
  try {
    parsed = JSON.parse(payload);
  } catch {
    return [];
  }
  if (!Array.isArray(parsed)) return [];
  const out = new Array(parsed.length);
  switch (tableKey) {
    case "itrRecords":
    case "itrGpsRecords":
      for (let i = 0; i < parsed.length; i += 1) {
        out[i] = decodeItrRow(Array.isArray(parsed[i]) ? parsed[i] : []);
      }
      break;
    case "itrReportRecords":
    case "itrReportGpsRecords":
      for (let i = 0; i < parsed.length; i += 1) {
        out[i] = decodeItrReportRow(Array.isArray(parsed[i]) ? parsed[i] : []);
      }
      break;
    case "soReportRecords":
    case "soGpsReportRecords":
    case "intercompanyReportRecords":
      for (let i = 0; i < parsed.length; i += 1) {
        out[i] = decodePoReportRow(Array.isArray(parsed[i]) ? parsed[i] : []);
      }
      break;
    case "soWholesaleYunaRecords":
    case "soWholesaleGpsRecords":
      for (let i = 0; i < parsed.length; i += 1) {
        out[i] = decodeSoWholesaleRow(Array.isArray(parsed[i]) ? parsed[i] : []);
      }
      break;
    case "itrListRecords":
      for (let i = 0; i < parsed.length; i += 1) {
        out[i] = decodeItrListRow(Array.isArray(parsed[i]) ? parsed[i] : []);
      }
      break;
    case "stores":
      for (let i = 0; i < parsed.length; i += 1) {
        out[i] = decodeStoreRow(Array.isArray(parsed[i]) ? parsed[i] : []);
      }
      break;
  }
  return out;
}

// server.ts
var PORT = 3e3;
var DATA_DIR = path.resolve(process.cwd(), ".data");
var STATE_FILE = path.join(DATA_DIR, "app-state.json");
var CUSTOMIZATION_FILE = path.join(DATA_DIR, "app-customization.json");
function ensureDataDir() {
  if (!fs.existsSync(DATA_DIR)) {
    fs.mkdirSync(DATA_DIR, { recursive: true });
  }
}
function runAllAutoSyncs(state) {
  let itrRecords = applyDeliveryBrandRule(state.itrRecords);
  itrRecords = syncItrListToItr(itrRecords, state.itrListRecords, state.stores).updatedRecords;
  itrRecords = syncStoresToItr(itrRecords, state.stores).updatedRecords;
  itrRecords = syncItrReportToItr(itrRecords, state.itrReportRecords).updatedRecords;
  let itrGpsRecords = applyDeliveryBrandRule(state.itrGpsRecords);
  itrGpsRecords = syncItrListToItr(itrGpsRecords, state.itrListRecords, state.stores).updatedRecords;
  itrGpsRecords = syncStoresToItr(itrGpsRecords, state.stores).updatedRecords;
  itrGpsRecords = syncItrReportToItr(itrGpsRecords, state.itrReportGpsRecords).updatedRecords;
  let soReportRecords = applyDeliveryBrandRule(applyPoGpsFilterRule(state.soReportRecords));
  soReportRecords = syncItrListToPoReport(soReportRecords, state.itrListRecords).updatedRecords;
  soReportRecords = syncSoWholesaleToPoReport(
    soReportRecords,
    state.soWholesaleYunaRecords,
    { matchBySoNumberOnly: true }
  ).updatedRecords;
  soReportRecords = syncStoresToPoReport(soReportRecords, state.stores).updatedRecords;
  soReportRecords = syncIntercompanyToPoReport(
    soReportRecords,
    state.intercompanyReportRecords
  ).updatedRecords;
  soReportRecords = applyDeliveryBrandRule(applyPoGpsFilterRule(soReportRecords));
  let soGpsReportRecords = applyDeliveryBrandRule(applyPoGpsFilterRule(state.soGpsReportRecords));
  soGpsReportRecords = syncItrListToPoReport(soGpsReportRecords, state.itrListRecords).updatedRecords;
  soGpsReportRecords = syncSoWholesaleToPoReport(
    soGpsReportRecords,
    state.soWholesaleGpsRecords
  ).updatedRecords;
  soGpsReportRecords = syncStoresToPoReport(soGpsReportRecords, state.stores).updatedRecords;
  soGpsReportRecords = applyDeliveryBrandRule(applyPoGpsFilterRule(soGpsReportRecords));
  return {
    ...state,
    itrRecords,
    itrGpsRecords,
    soReportRecords,
    soGpsReportRecords
  };
}
function syncItrOnly(state) {
  let itrRecords = applyDeliveryBrandRule(state.itrRecords);
  itrRecords = syncItrListToItr(itrRecords, state.itrListRecords, state.stores).updatedRecords;
  itrRecords = syncStoresToItr(itrRecords, state.stores).updatedRecords;
  itrRecords = syncItrReportToItr(itrRecords, state.itrReportRecords).updatedRecords;
  return itrRecords;
}
function syncItrGpsOnly(state) {
  let itrGpsRecords = applyDeliveryBrandRule(state.itrGpsRecords);
  itrGpsRecords = syncItrListToItr(itrGpsRecords, state.itrListRecords, state.stores).updatedRecords;
  itrGpsRecords = syncStoresToItr(itrGpsRecords, state.stores).updatedRecords;
  itrGpsRecords = syncItrReportToItr(itrGpsRecords, state.itrReportGpsRecords).updatedRecords;
  return itrGpsRecords;
}
function syncSoOnly(state) {
  let soReportRecords = applyDeliveryBrandRule(applyPoGpsFilterRule(state.soReportRecords));
  soReportRecords = syncItrListToPoReport(soReportRecords, state.itrListRecords).updatedRecords;
  soReportRecords = syncSoWholesaleToPoReport(
    soReportRecords,
    state.soWholesaleYunaRecords,
    { matchBySoNumberOnly: true }
  ).updatedRecords;
  soReportRecords = syncStoresToPoReport(soReportRecords, state.stores).updatedRecords;
  soReportRecords = syncIntercompanyToPoReport(
    soReportRecords,
    state.intercompanyReportRecords
  ).updatedRecords;
  soReportRecords = applyDeliveryBrandRule(applyPoGpsFilterRule(soReportRecords));
  return soReportRecords;
}
function syncSoGpsOnly(state) {
  let soGpsReportRecords = applyDeliveryBrandRule(applyPoGpsFilterRule(state.soGpsReportRecords));
  soGpsReportRecords = syncItrListToPoReport(soGpsReportRecords, state.itrListRecords).updatedRecords;
  soGpsReportRecords = syncSoWholesaleToPoReport(
    soGpsReportRecords,
    state.soWholesaleGpsRecords
  ).updatedRecords;
  soGpsReportRecords = syncStoresToPoReport(soGpsReportRecords, state.stores).updatedRecords;
  soGpsReportRecords = applyDeliveryBrandRule(applyPoGpsFilterRule(soGpsReportRecords));
  return soGpsReportRecords;
}
function loadState() {
  ensureDataDir();
  if (!fs.existsSync(STATE_FILE)) {
    const initial = runAllAutoSyncs(structuredClone(INITIAL_APP_STATE));
    fs.writeFileSync(STATE_FILE, JSON.stringify(initial), "utf8");
    return initial;
  }
  try {
    const raw = fs.readFileSync(STATE_FILE, "utf8");
    const parsed = JSON.parse(raw);
    const hydratedItrDefaults = {
      ...EMPTY_DELIVERY_TRACKING_DEFAULTS,
      customerVendorCode: "",
      totalQty: 0,
      creationTimeInclSecs: "",
      updateFullTime: "",
      cancelationDate: "",
      creationDate: "",
      dateOfReporting: "",
      documentDate: ""
    };
    const hydratedPoDefaults = {
      ...EMPTY_DELIVERY_TRACKING_DEFAULTS,
      customerVendorCode: ""
    };
    const hydratedStoreDefaults = {
      block: "",
      zipCode: "",
      county: "",
      country: "",
      defaultBinInternalNumber: "",
      taxOffice: "",
      addressName2: "",
      addressName3: "",
      closeDate1: "",
      closeDate2: "",
      creationDateHistory: ""
    };
    const hydrated = {
      itrRecords: Array.isArray(parsed.itrRecords) ? parsed.itrRecords.map((r) => ({ ...hydratedItrDefaults, ...r })) : structuredClone(SEED_ITR_RECORDS),
      itrGpsRecords: Array.isArray(parsed.itrGpsRecords) ? parsed.itrGpsRecords.map((r) => ({ ...hydratedItrDefaults, ...r })) : structuredClone(SEED_ITR_GPS_RECORDS),
      itrReportRecords: Array.isArray(parsed.itrReportRecords) ? parsed.itrReportRecords : structuredClone(SEED_ITR_REPORT_RECORDS),
      itrReportGpsRecords: Array.isArray(parsed.itrReportGpsRecords) ? parsed.itrReportGpsRecords : structuredClone(SEED_ITR_REPORT_GPS_RECORDS),
      soReportRecords: Array.isArray(parsed.soReportRecords) ? parsed.soReportRecords.map((r) => ({ ...hydratedPoDefaults, ...r })) : structuredClone(SEED_SO_REPORT_RECORDS),
      soGpsReportRecords: Array.isArray(parsed.soGpsReportRecords) ? parsed.soGpsReportRecords.map((r) => ({ ...hydratedPoDefaults, ...r })) : structuredClone(SEED_SO_GPS_REPORT_RECORDS),
      soWholesaleYunaRecords: Array.isArray(parsed.soWholesaleYunaRecords) ? parsed.soWholesaleYunaRecords : structuredClone(SEED_SO_WHOLESALE_YUNA_RECORDS),
      soWholesaleGpsRecords: Array.isArray(parsed.soWholesaleGpsRecords) ? parsed.soWholesaleGpsRecords : structuredClone(SEED_SO_WHOLESALE_GPS_RECORDS),
      intercompanyReportRecords: Array.isArray(parsed.intercompanyReportRecords) ? parsed.intercompanyReportRecords.map((r) => ({ ...hydratedPoDefaults, ...r })) : structuredClone(SEED_INTERCOMPANY_REPORT_RECORDS),
      itrListRecords: Array.isArray(parsed.itrListRecords) ? parsed.itrListRecords : structuredClone(SEED_ITR_LIST_RECORDS),
      stores: Array.isArray(parsed.stores) ? parsed.stores.map((s2) => ({ ...hydratedStoreDefaults, ...s2 })) : structuredClone(SEED_STORES)
    };
    return runAllAutoSyncs(hydrated);
  } catch {
    const fallback = runAllAutoSyncs(structuredClone(INITIAL_APP_STATE));
    fs.writeFileSync(STATE_FILE, JSON.stringify(fallback), "utf8");
    return fallback;
  }
}
var appState = loadState();
var stateRevision = 1;
var persistTimer = null;
var persistInFlight = false;
var persistDirty = false;
async function writeStateAsync() {
  if (persistInFlight) {
    persistDirty = true;
    return;
  }
  persistInFlight = true;
  persistDirty = false;
  try {
    ensureDataDir();
    const tmpFile = `${STATE_FILE}.tmp`;
    const serialized = JSON.stringify(appState);
    await fsp.writeFile(tmpFile, serialized, "utf8");
    await fsp.rename(tmpFile, STATE_FILE);
  } catch (err) {
    console.error("Failed to persist state asynchronously:", err);
  } finally {
    persistInFlight = false;
    if (persistDirty) {
      persistDirty = false;
      void writeStateAsync();
    }
  }
}
var stateEpoch = 1;
var fullStateCache = null;
var tableJsonCache = /* @__PURE__ */ new Map();
function invalidateStateJsonCache() {
  stateEpoch += 1;
  fullStateCache = null;
  tableJsonCache.clear();
}
function gzipJsonBuffer(raw) {
  return zlib.gzipSync(raw, { level: 1 });
}
function sendCachedJson(req, res, cache) {
  const acceptEncoding = req.headers["accept-encoding"] ?? "";
  if (typeof acceptEncoding === "string" && acceptEncoding.includes("gzip")) {
    res.status(200);
    res.setHeader("Content-Type", "application/json; charset=utf-8");
    res.setHeader("Content-Encoding", "gzip");
    res.setHeader("Vary", "Accept-Encoding");
    res.send(cache.gzip);
    return;
  }
  res.status(200).type("application/json").send(cache.raw);
}
function getFullStateCache() {
  if (fullStateCache && fullStateCache.epoch === stateEpoch) return fullStateCache;
  const raw = Buffer.from(
    JSON.stringify({
      state: appState,
      revision: stateRevision,
      activeClients: sseClients.size
    }),
    "utf8"
  );
  fullStateCache = { epoch: stateEpoch, raw, gzip: gzipJsonBuffer(raw) };
  return fullStateCache;
}
function getTableCache(tableKey) {
  const hit = tableJsonCache.get(tableKey);
  if (hit && hit.epoch === stateEpoch) return hit;
  const raw = Buffer.from(
    JSON.stringify({
      key: tableKey,
      rows: appState[tableKey],
      revision: stateRevision
    }),
    "utf8"
  );
  const cached = { epoch: stateEpoch, raw, gzip: gzipJsonBuffer(raw) };
  tableJsonCache.set(tableKey, cached);
  return cached;
}
function schedulePersistState() {
  invalidateStateJsonCache();
  persistDirty = true;
  if (persistTimer) return;
  persistTimer = setTimeout(() => {
    persistTimer = null;
    void writeStateAsync();
  }, 1500);
  persistTimer.unref();
}
function loadCustomization() {
  ensureDataDir();
  if (!fs.existsSync(CUSTOMIZATION_FILE)) {
    return createDefaultAppCustomization();
  }
  try {
    const raw = fs.readFileSync(CUSTOMIZATION_FILE, "utf8");
    return normalizeAppCustomization(JSON.parse(raw));
  } catch {
    return createDefaultAppCustomization();
  }
}
var appCustomization = loadCustomization();
function persistCustomizationSync() {
  try {
    ensureDataDir();
    const tmpFile = `${CUSTOMIZATION_FILE}.tmp`;
    fs.writeFileSync(tmpFile, JSON.stringify(appCustomization), "utf8");
    fs.renameSync(tmpFile, CUSTOMIZATION_FILE);
  } catch (err) {
    console.error("Failed to persist customization:", err);
  }
}
function flushPersistStateSync() {
  if (persistTimer) {
    clearTimeout(persistTimer);
    persistTimer = null;
  }
  if (!persistDirty) return;
  persistDirty = false;
  try {
    ensureDataDir();
    const tmpFile = `${STATE_FILE}.tmp`;
    fs.writeFileSync(tmpFile, JSON.stringify(appState), "utf8");
    fs.renameSync(tmpFile, STATE_FILE);
  } catch (err) {
    console.error("Failed to flush state on shutdown:", err);
  }
}
function sendJson(req, res, payload, status = 200) {
  const json = JSON.stringify(payload);
  const acceptEncoding = req.headers["accept-encoding"] ?? "";
  if (json.length > 1024 && typeof acceptEncoding === "string" && acceptEncoding.includes("gzip")) {
    zlib.gzip(json, { level: 1 }, (err, compressed) => {
      if (err) {
        res.status(status).type("application/json").send(json);
        return;
      }
      res.status(status);
      res.setHeader("Content-Type", "application/json; charset=utf-8");
      res.setHeader("Content-Encoding", "gzip");
      res.setHeader("Vary", "Accept-Encoding");
      res.send(compressed);
    });
    return;
  }
  res.status(status).type("application/json").send(json);
}
var sseClients = /* @__PURE__ */ new Map();
function broadcastClientsCount() {
  const payload = JSON.stringify({ activeClients: sseClients.size });
  for (const res of sseClients.keys()) {
    res.write(`event: clients
data: ${payload}

`);
  }
}
function broadcastStatePatch(reason, patch, sourceClientId) {
  invalidateStateJsonCache();
  stateRevision += 1;
  if (sseClients.size === 0) return;
  let hasRecipients = false;
  for (const clientId of sseClients.values()) {
    if (!sourceClientId || clientId !== sourceClientId) {
      hasRecipients = true;
      break;
    }
  }
  if (!hasRecipients) return;
  const payload = JSON.stringify({
    reason,
    patch,
    revision: stateRevision,
    activeClients: sseClients.size
  });
  for (const [res, clientId] of sseClients.entries()) {
    if (sourceClientId && clientId === sourceClientId) continue;
    res.write(`event: state-update
data: ${payload}

`);
  }
}
function broadcastCustomizationUpdate(customization, sourceClientId) {
  if (sseClients.size === 0) return;
  const payload = JSON.stringify({ customization });
  for (const [res, clientId] of sseClients.entries()) {
    if (sourceClientId && clientId === sourceClientId) continue;
    res.write(`event: customization-update
data: ${payload}

`);
  }
}
function getSourceClientId(req) {
  const header = req.header("x-client-id");
  return typeof header === "string" ? header : "";
}
function todayIsoDate() {
  return (/* @__PURE__ */ new Date()).toISOString().slice(0, 10);
}
var PO_NUMERIC_KEYS = /* @__PURE__ */ new Set([
  "poQty",
  "soQty",
  "doQty",
  "grpoQty",
  "toQty",
  "tiQty",
  "toReturQty",
  "tiReturQty"
]);
function makeFastBatchId(prefix, stamp, idx) {
  return `${prefix}-${stamp}-${idx.toString(36)}`;
}
function resolveCompactImportRows(tableKey, body, fallbackKey) {
  if (body?.encoding === TABLE_CHUNK_ENCODING && typeof body.compactPayload === "string") {
    const decoded = decodeTableChunk(tableKey, body.compactPayload);
    return { rows: decoded, preAssigned: true };
  }
  const raw = Array.isArray(body?.rows) ? body.rows : fallbackKey && Array.isArray(body?.[fallbackKey]) ? body[fallbackKey] : null;
  return { rows: raw, preAssigned: false };
}
function buildImportResponsePatch(tableKey, fullPatch, body, prevLen, preAssigned) {
  const mode = body?.mode === "replace" ? "replace" : "append";
  const expectedBaseLen = typeof body?.expectedBaseLen === "number" ? body.expectedBaseLen : -1;
  if (body?.noEcho === true && preAssigned && (mode === "replace" || expectedBaseLen === prevLen)) {
    const slim = {};
    for (const k of Object.keys(fullPatch)) {
      if (k !== tableKey) {
        slim[k] = fullPatch[k];
      }
    }
    return slim;
  }
  return fullPatch;
}
async function startServer() {
  const app = express();
  const httpServer = http.createServer(app);
  app.use(express.json({ limit: "100mb" }));
  app.get("/api/health", (_req, res) => {
    res.json({ ok: true });
  });
  app.get("/api/events", (req, res) => {
    const clientId = typeof req.query.clientId === "string" ? req.query.clientId : "";
    res.setHeader("Content-Type", "text/event-stream");
    res.setHeader("Cache-Control", "no-cache");
    res.setHeader("Connection", "keep-alive");
    res.flushHeaders();
    sseClients.set(res, clientId);
    res.write(
      `event: connected
data: ${JSON.stringify({
        activeClients: sseClients.size,
        revision: stateRevision
      })}

`
    );
    broadcastClientsCount();
    const heartbeat = setInterval(() => {
      res.write(`: heartbeat

`);
    }, 25e3);
    req.on("close", () => {
      clearInterval(heartbeat);
      sseClients.delete(res);
      broadcastClientsCount();
    });
  });
  app.get("/api/state", (req, res) => {
    sendCachedJson(req, res, getFullStateCache());
  });
  app.get("/api/state/meta", (req, res) => {
    const counts = {};
    for (const key of TABLE_KEYS) {
      counts[key] = appState[key].length;
    }
    sendJson(req, res, {
      revision: stateRevision,
      activeClients: sseClients.size,
      counts
    });
  });
  app.get("/api/tables/:key", (req, res) => {
    const key = req.params.key;
    if (!TABLE_KEYS.includes(key)) {
      res.status(404).json({ error: "Tabel tidak ditemukan." });
      return;
    }
    sendCachedJson(req, res, getTableCache(key));
  });
  app.post("/api/itr", (req, res) => {
    const body = req.body;
    if (!body.itrNumber || !body.itrNumber.trim()) {
      res.status(400).json({ error: "ITR Number wajib diisi." });
      return;
    }
    const now = (/* @__PURE__ */ new Date()).toISOString();
    const today = todayIsoDate();
    const newRec = {
      id: `itr-${crypto2.randomUUID().slice(0, 8)}`,
      rowNo: 1,
      prepare: body.prepare ?? "DRAFT",
      filter: body.filter ?? "YUNA REGULAR",
      storeName: body.storeName ?? "",
      dateCopy: body.dateCopy ?? today,
      datePicking: body.datePicking ?? "",
      postingDate: body.postingDate ?? today,
      dateOfUpdate: body.dateOfUpdate ?? today,
      dueDate: body.dueDate ?? "",
      generationTime: body.generationTime ?? (/* @__PURE__ */ new Date()).toTimeString().slice(0, 5),
      brand: body.brand ?? "",
      ...EMPTY_DELIVERY_TRACKING_DEFAULTS,
      itrNumber: body.itrNumber.trim(),
      itrDate: body.itrDate ?? today,
      reason: body.reason ?? "Replenishment",
      fromWarehouse: body.fromWarehouse ?? "YRG10001",
      toWarehouse: body.toWarehouse || body.storeName || "",
      customerVendorCode: body.customerVendorCode ?? "",
      itrQty: Number(body.itrQty ?? 0),
      totalQty: Number(body.totalQty ?? 0),
      toNumber: body.toNumber ?? "",
      iReapToDocNumber: body.iReapToDocNumber ?? "",
      toStatusCancel: body.toStatusCancel ?? "",
      tOutDate: body.tOutDate ?? "",
      tOutQty: Number(body.tOutQty ?? 0),
      tInNumber: body.tInNumber ?? "",
      iReapTInDocNumber: body.iReapTInDocNumber ?? "",
      tInStatusCancel: body.tInStatusCancel ?? "",
      tInDate: body.tInDate ?? "",
      tInQty: Number(body.tInQty ?? 0),
      status: normalizeStatus(body.status ?? "Open"),
      remarks: body.remarks ?? "",
      toRemarks: body.toRemarks ?? "",
      creationTimeInclSecs: body.creationTimeInclSecs ?? "",
      updateFullTime: body.updateFullTime ?? "",
      cancelationDate: body.cancelationDate ?? "",
      creationDate: body.creationDate ?? "",
      dateOfReporting: body.dateOfReporting ?? "",
      documentDate: body.documentDate ?? "",
      updatedAt: now
    };
    appState.itrRecords = [newRec, ...appState.itrRecords].map((rec, idx) => ({
      ...rec,
      rowNo: idx + 1
    }));
    appState.itrRecords = syncItrOnly(appState);
    const patch = { itrRecords: appState.itrRecords };
    schedulePersistState();
    broadcastStatePatch("ITR baru ditambahkan", patch, getSourceClientId(req));
    sendJson(req, res, { record: newRec, patch, revision: stateRevision }, 201);
  });
  app.patch("/api/itr/:id", (req, res) => {
    const { id } = req.params;
    const bodyPatch = req.body;
    const idx = appState.itrRecords.findIndex((r) => r.id === id);
    if (idx === -1) {
      res.status(404).json({ error: "Dokumen ITR tidak ditemukan." });
      return;
    }
    const existing = appState.itrRecords[idx];
    const draftUpdated = {
      ...existing,
      ...bodyPatch,
      status: bodyPatch.status !== void 0 ? normalizeStatus(bodyPatch.status) : existing.status,
      itrQty: bodyPatch.itrQty !== void 0 ? Number(bodyPatch.itrQty) : existing.itrQty,
      totalQty: bodyPatch.totalQty !== void 0 ? Number(bodyPatch.totalQty) : existing.totalQty,
      tOutQty: bodyPatch.tOutQty !== void 0 ? Number(bodyPatch.tOutQty) : existing.tOutQty,
      tInQty: bodyPatch.tInQty !== void 0 ? Number(bodyPatch.tInQty) : existing.tInQty,
      updatedAt: (/* @__PURE__ */ new Date()).toISOString()
    };
    const updated = syncDeliveryBrandAfterBrandEdit(
      existing,
      draftUpdated,
      bodyPatch.brand !== void 0,
      bodyPatch.deliveryBrand !== void 0
    );
    const nextRows = appState.itrRecords.slice();
    nextRows[idx] = updated;
    appState.itrRecords = nextRows;
    if (bodyPatch.fromWarehouse !== void 0 || bodyPatch.toWarehouse !== void 0) {
      appState.itrRecords = syncStoresToItr(appState.itrRecords, appState.stores).updatedRecords;
    }
    if (bodyPatch.toNumber !== void 0) {
      appState.itrRecords = syncItrReportToItr(
        appState.itrRecords,
        appState.itrReportRecords
      ).updatedRecords;
    }
    const patch = { itrRecords: appState.itrRecords };
    schedulePersistState();
    broadcastStatePatch("Sel ITR diperbarui", patch, getSourceClientId(req));
    sendJson(req, res, { record: appState.itrRecords[idx], patch, revision: stateRevision });
  });
  app.post("/api/itr/bulk-cells", (req, res) => {
    const { updates } = req.body;
    if (!Array.isArray(updates) || updates.length === 0) {
      res.status(400).json({ error: "Daftar pembaruan sel kosong." });
      return;
    }
    const updatesByRow = /* @__PURE__ */ new Map();
    let touchedWh = false;
    let touchedTo = false;
    for (const u of updates) {
      let list = updatesByRow.get(u.rowId);
      if (!list) {
        list = [];
        updatesByRow.set(u.rowId, list);
      }
      list.push({ colKey: u.colKey, value: u.value });
      if (u.colKey === "fromWarehouse" || u.colKey === "toWarehouse") touchedWh = true;
      if (u.colKey === "toNumber") touchedTo = true;
    }
    const now = (/* @__PURE__ */ new Date()).toISOString();
    appState.itrRecords = appState.itrRecords.map((r) => {
      const rowUpdates = updatesByRow.get(r.id);
      if (!rowUpdates) return r;
      const target = { ...r, updatedAt: now };
      let touchedBrand = false;
      let touchedDeliveryBrand = false;
      for (const u of rowUpdates) {
        if (u.colKey === "brand") touchedBrand = true;
        if (u.colKey === "deliveryBrand") touchedDeliveryBrand = true;
        if (u.colKey === "itrQty" || u.colKey === "totalQty" || u.colKey === "tOutQty" || u.colKey === "tInQty") {
          target[u.colKey] = parseDecimal(u.value);
        } else if (u.colKey === "status") {
          target.status = normalizeStatus(u.value);
        } else if (u.colKey !== "id" && u.colKey !== "rowNo" && u.colKey !== "updatedAt") {
          target[u.colKey] = u.value;
        }
      }
      return syncDeliveryBrandAfterBrandEdit(r, target, touchedBrand, touchedDeliveryBrand);
    });
    if (touchedWh) {
      appState.itrRecords = syncStoresToItr(appState.itrRecords, appState.stores).updatedRecords;
    }
    if (touchedTo) {
      appState.itrRecords = syncItrReportToItr(
        appState.itrRecords,
        appState.itrReportRecords
      ).updatedRecords;
    }
    const patch = { itrRecords: appState.itrRecords };
    schedulePersistState();
    broadcastStatePatch(`${updates.length} sel ITR diperbarui`, patch, getSourceClientId(req));
    sendJson(req, res, { patch, revision: stateRevision });
  });
  app.post("/api/itr/bulk-delete", (req, res) => {
    const { ids } = req.body;
    if (!Array.isArray(ids) || ids.length === 0) {
      res.status(400).json({ error: "Tidak ada baris yang dipilih." });
      return;
    }
    const idSet = new Set(ids);
    appState.itrRecords = appState.itrRecords.filter((r) => !idSet.has(r.id)).map((r, idx) => r.rowNo === idx + 1 ? r : { ...r, rowNo: idx + 1 });
    const patch = { itrRecords: appState.itrRecords };
    schedulePersistState();
    broadcastStatePatch(`${ids.length} baris ITR dihapus`, patch, getSourceClientId(req));
    sendJson(req, res, { patch, revision: stateRevision });
  });
  app.post("/api/itr/import", (req, res) => {
    const body = req.body;
    const mode = body?.mode === "replace" ? "replace" : "append";
    const { rows, preAssigned } = resolveCompactImportRows("itrRecords", body);
    if (!Array.isArray(rows) || rows.length === 0) {
      res.status(400).json({ error: "Data import kosong." });
      return;
    }
    const prevLen = appState.itrRecords.length;
    const now = (/* @__PURE__ */ new Date()).toISOString();
    const stamp = Date.now().toString(36);
    const baseLen = mode === "replace" ? 0 : prevLen;
    let withIds;
    if (preAssigned) {
      withIds = rows;
    } else {
      withIds = new Array(rows.length);
      for (let idx = 0; idx < rows.length; idx += 1) {
        const r = rows[idx];
        withIds[idx] = {
          ...r,
          id: makeFastBatchId("itr", stamp, idx),
          rowNo: baseLen + idx + 1,
          status: normalizeStatus(r.status ?? ""),
          updatedAt: now
        };
      }
      let synced = applyDeliveryBrandRule(withIds);
      synced = syncItrListToItr(synced, appState.itrListRecords, appState.stores).updatedRecords;
      synced = syncStoresToItr(synced, appState.stores).updatedRecords;
      synced = syncItrReportToItr(synced, appState.itrReportRecords).updatedRecords;
      withIds = synced;
    }
    appState.itrRecords = mode === "replace" ? withIds : [...appState.itrRecords, ...withIds];
    const patch = { itrRecords: appState.itrRecords };
    schedulePersistState();
    broadcastStatePatch(`${withIds.length} baris ITR diimpor`, patch, getSourceClientId(req));
    const responsePatch = buildImportResponsePatch("itrRecords", patch, body, prevLen, preAssigned);
    sendJson(req, res, { importedCount: withIds.length, patch: responsePatch, revision: stateRevision });
  });
  app.post("/api/itr/sync-to", (req, res) => {
    const { updatedRecords, syncedCount } = syncItrReportToItr(
      appState.itrRecords,
      appState.itrReportRecords
    );
    appState.itrRecords = updatedRecords;
    const patch = { itrRecords: appState.itrRecords };
    if (syncedCount > 0) schedulePersistState();
    broadcastStatePatch(
      syncedCount > 0 ? `Sinkronisasi 1-arah dari Report: ${syncedCount} baris ITR diperbarui` : "Semua TO Number di ITR sudah selaras dengan Report",
      patch,
      getSourceClientId(req)
    );
    sendJson(req, res, { syncedCount, patch, revision: stateRevision });
  });
  app.post("/api/itr/reset", (req, res) => {
    const { action } = req.body;
    if (action === "restore") {
      appState.itrRecords = structuredClone(SEED_ITR_RECORDS);
      appState.itrRecords = syncItrOnly(appState);
      const patch2 = { itrRecords: appState.itrRecords };
      schedulePersistState();
      broadcastStatePatch("Data contoh ITR dipulihkan", patch2, getSourceClientId(req));
      sendJson(req, res, { patch: patch2, revision: stateRevision });
      return;
    }
    appState.itrRecords = [];
    const patch = { itrRecords: appState.itrRecords };
    schedulePersistState();
    broadcastStatePatch("Tabel ITR dikosongkan", patch, getSourceClientId(req));
    sendJson(req, res, { patch, revision: stateRevision });
  });
  app.post("/api/itr-gps", (req, res) => {
    const body = req.body;
    if (!body.itrNumber || !body.itrNumber.trim()) {
      res.status(400).json({ error: "ITR Number wajib diisi." });
      return;
    }
    const now = (/* @__PURE__ */ new Date()).toISOString();
    const today = todayIsoDate();
    const newRec = {
      id: `itr-gps-${crypto2.randomUUID().slice(0, 8)}`,
      rowNo: 1,
      prepare: body.prepare ?? "DRAFT",
      filter: body.filter ?? "",
      storeName: body.storeName ?? "",
      dateCopy: body.dateCopy ?? today,
      datePicking: body.datePicking ?? "",
      postingDate: body.postingDate ?? today,
      dateOfUpdate: body.dateOfUpdate ?? today,
      dueDate: body.dueDate ?? "",
      generationTime: body.generationTime ?? (/* @__PURE__ */ new Date()).toTimeString().slice(0, 5),
      brand: body.brand ?? "",
      ...EMPTY_DELIVERY_TRACKING_DEFAULTS,
      itrNumber: body.itrNumber.trim(),
      itrDate: body.itrDate ?? today,
      reason: body.reason ?? "Replenishment",
      fromWarehouse: body.fromWarehouse ?? "",
      toWarehouse: body.toWarehouse || body.storeName || "",
      customerVendorCode: body.customerVendorCode ?? "",
      itrQty: Number(body.itrQty ?? 0),
      totalQty: Number(body.totalQty ?? 0),
      toNumber: body.toNumber ?? "",
      iReapToDocNumber: body.iReapToDocNumber ?? "",
      toStatusCancel: body.toStatusCancel ?? "",
      tOutDate: body.tOutDate ?? "",
      tOutQty: Number(body.tOutQty ?? 0),
      tInNumber: body.tInNumber ?? "",
      iReapTInDocNumber: body.iReapTInDocNumber ?? "",
      tInStatusCancel: body.tInStatusCancel ?? "",
      tInDate: body.tInDate ?? "",
      tInQty: Number(body.tInQty ?? 0),
      status: normalizeStatus(body.status ?? "Open"),
      remarks: body.remarks ?? "",
      toRemarks: body.toRemarks ?? "",
      creationTimeInclSecs: body.creationTimeInclSecs ?? "",
      updateFullTime: body.updateFullTime ?? "",
      cancelationDate: body.cancelationDate ?? "",
      creationDate: body.creationDate ?? "",
      dateOfReporting: body.dateOfReporting ?? "",
      documentDate: body.documentDate ?? "",
      updatedAt: now
    };
    appState.itrGpsRecords = [newRec, ...appState.itrGpsRecords].map((rec, idx) => ({
      ...rec,
      rowNo: idx + 1
    }));
    appState.itrGpsRecords = syncItrGpsOnly(appState);
    const patch = { itrGpsRecords: appState.itrGpsRecords };
    schedulePersistState();
    broadcastStatePatch("ITR GPS baru ditambahkan", patch, getSourceClientId(req));
    sendJson(req, res, { record: newRec, patch, revision: stateRevision }, 201);
  });
  app.patch("/api/itr-gps/:id", (req, res) => {
    const { id } = req.params;
    const bodyPatch = req.body;
    const idx = appState.itrGpsRecords.findIndex((r) => r.id === id);
    if (idx === -1) {
      res.status(404).json({ error: "Dokumen ITR GPS tidak ditemukan." });
      return;
    }
    const existing = appState.itrGpsRecords[idx];
    const draftUpdated = {
      ...existing,
      ...bodyPatch,
      status: bodyPatch.status !== void 0 ? normalizeStatus(bodyPatch.status) : existing.status,
      itrQty: bodyPatch.itrQty !== void 0 ? Number(bodyPatch.itrQty) : existing.itrQty,
      totalQty: bodyPatch.totalQty !== void 0 ? Number(bodyPatch.totalQty) : existing.totalQty,
      tOutQty: bodyPatch.tOutQty !== void 0 ? Number(bodyPatch.tOutQty) : existing.tOutQty,
      tInQty: bodyPatch.tInQty !== void 0 ? Number(bodyPatch.tInQty) : existing.tInQty,
      updatedAt: (/* @__PURE__ */ new Date()).toISOString()
    };
    const updated = syncDeliveryBrandAfterBrandEdit(
      existing,
      draftUpdated,
      bodyPatch.brand !== void 0,
      bodyPatch.deliveryBrand !== void 0
    );
    const nextRows = appState.itrGpsRecords.slice();
    nextRows[idx] = updated;
    appState.itrGpsRecords = nextRows;
    if (bodyPatch.itrNumber !== void 0) {
      appState.itrGpsRecords = syncItrListToItr(
        appState.itrGpsRecords,
        appState.itrListRecords,
        appState.stores
      ).updatedRecords;
    }
    if (bodyPatch.fromWarehouse !== void 0 || bodyPatch.toWarehouse !== void 0) {
      appState.itrGpsRecords = syncStoresToItr(
        appState.itrGpsRecords,
        appState.stores
      ).updatedRecords;
    }
    if (bodyPatch.toNumber !== void 0) {
      appState.itrGpsRecords = syncItrReportToItr(
        appState.itrGpsRecords,
        appState.itrReportGpsRecords
      ).updatedRecords;
    }
    const patch = { itrGpsRecords: appState.itrGpsRecords };
    schedulePersistState();
    broadcastStatePatch("Sel ITR GPS diperbarui", patch, getSourceClientId(req));
    sendJson(req, res, { record: appState.itrGpsRecords[idx], patch, revision: stateRevision });
  });
  app.post("/api/itr-gps/bulk-cells", (req, res) => {
    const { updates } = req.body;
    if (!Array.isArray(updates) || updates.length === 0) {
      res.status(400).json({ error: "Daftar pembaruan sel kosong." });
      return;
    }
    const updatesByRow = /* @__PURE__ */ new Map();
    let touchedWh = false;
    let touchedTo = false;
    let touchedItr = false;
    for (const u of updates) {
      let list = updatesByRow.get(u.rowId);
      if (!list) {
        list = [];
        updatesByRow.set(u.rowId, list);
      }
      list.push({ colKey: u.colKey, value: u.value });
      if (u.colKey === "fromWarehouse" || u.colKey === "toWarehouse") touchedWh = true;
      if (u.colKey === "toNumber") touchedTo = true;
      if (u.colKey === "itrNumber") touchedItr = true;
    }
    const now = (/* @__PURE__ */ new Date()).toISOString();
    appState.itrGpsRecords = appState.itrGpsRecords.map((r) => {
      const rowUpdates = updatesByRow.get(r.id);
      if (!rowUpdates) return r;
      const target = { ...r, updatedAt: now };
      let touchedBrand = false;
      let touchedDeliveryBrand = false;
      for (const u of rowUpdates) {
        if (u.colKey === "brand") touchedBrand = true;
        if (u.colKey === "deliveryBrand") touchedDeliveryBrand = true;
        if (u.colKey === "itrQty" || u.colKey === "totalQty" || u.colKey === "tOutQty" || u.colKey === "tInQty") {
          target[u.colKey] = parseDecimal(u.value);
        } else if (u.colKey === "status") {
          target.status = normalizeStatus(u.value);
        } else if (u.colKey !== "id" && u.colKey !== "rowNo" && u.colKey !== "updatedAt") {
          target[u.colKey] = u.value;
        }
      }
      return syncDeliveryBrandAfterBrandEdit(r, target, touchedBrand, touchedDeliveryBrand);
    });
    if (touchedItr) {
      appState.itrGpsRecords = syncItrListToItr(
        appState.itrGpsRecords,
        appState.itrListRecords,
        appState.stores
      ).updatedRecords;
    }
    if (touchedWh) {
      appState.itrGpsRecords = syncStoresToItr(
        appState.itrGpsRecords,
        appState.stores
      ).updatedRecords;
    }
    if (touchedTo) {
      appState.itrGpsRecords = syncItrReportToItr(
        appState.itrGpsRecords,
        appState.itrReportGpsRecords
      ).updatedRecords;
    }
    const patch = { itrGpsRecords: appState.itrGpsRecords };
    schedulePersistState();
    broadcastStatePatch(`${updates.length} sel ITR GPS diperbarui`, patch, getSourceClientId(req));
    sendJson(req, res, { patch, revision: stateRevision });
  });
  app.post("/api/itr-gps/bulk-delete", (req, res) => {
    const { ids } = req.body;
    if (!Array.isArray(ids) || ids.length === 0) {
      res.status(400).json({ error: "Tidak ada baris yang dipilih." });
      return;
    }
    const idSet = new Set(ids);
    appState.itrGpsRecords = appState.itrGpsRecords.filter((r) => !idSet.has(r.id)).map((r, idx) => r.rowNo === idx + 1 ? r : { ...r, rowNo: idx + 1 });
    const patch = { itrGpsRecords: appState.itrGpsRecords };
    schedulePersistState();
    broadcastStatePatch(`${ids.length} baris ITR GPS dihapus`, patch, getSourceClientId(req));
    sendJson(req, res, { patch, revision: stateRevision });
  });
  app.post("/api/itr-gps/import", (req, res) => {
    const body = req.body;
    const mode = body?.mode === "replace" ? "replace" : "append";
    const { rows, preAssigned } = resolveCompactImportRows("itrGpsRecords", body);
    if (!Array.isArray(rows) || rows.length === 0) {
      res.status(400).json({ error: "Data import kosong." });
      return;
    }
    const prevLen = appState.itrGpsRecords.length;
    const now = (/* @__PURE__ */ new Date()).toISOString();
    const stamp = Date.now().toString(36);
    const baseLen = mode === "replace" ? 0 : prevLen;
    let withIds;
    if (preAssigned) {
      withIds = rows;
    } else {
      withIds = new Array(rows.length);
      for (let idx = 0; idx < rows.length; idx += 1) {
        const r = rows[idx];
        withIds[idx] = {
          ...r,
          id: makeFastBatchId("itrgps", stamp, idx),
          rowNo: baseLen + idx + 1,
          status: normalizeStatus(r.status ?? ""),
          updatedAt: now
        };
      }
      let synced = applyDeliveryBrandRule(withIds);
      synced = syncItrListToItr(synced, appState.itrListRecords, appState.stores).updatedRecords;
      synced = syncStoresToItr(synced, appState.stores).updatedRecords;
      synced = syncItrReportToItr(synced, appState.itrReportGpsRecords).updatedRecords;
      withIds = synced;
    }
    appState.itrGpsRecords = mode === "replace" ? withIds : [...appState.itrGpsRecords, ...withIds];
    const patch = { itrGpsRecords: appState.itrGpsRecords };
    schedulePersistState();
    broadcastStatePatch(`${withIds.length} baris ITR GPS diimpor`, patch, getSourceClientId(req));
    const responsePatch = buildImportResponsePatch("itrGpsRecords", patch, body, prevLen, preAssigned);
    sendJson(req, res, { importedCount: withIds.length, patch: responsePatch, revision: stateRevision });
  });
  app.post("/api/itr-gps/sync-to", (req, res) => {
    const { updatedRecords, syncedCount } = syncItrReportToItr(
      appState.itrGpsRecords,
      appState.itrReportGpsRecords
    );
    appState.itrGpsRecords = updatedRecords;
    const patch = { itrGpsRecords: appState.itrGpsRecords };
    if (syncedCount > 0) schedulePersistState();
    broadcastStatePatch(
      syncedCount > 0 ? `Sinkronisasi 1-arah dari Report GPS: ${syncedCount} baris ITR GPS diperbarui` : "Semua TO Number di ITR GPS sudah selaras dengan Report GPS",
      patch,
      getSourceClientId(req)
    );
    sendJson(req, res, { syncedCount, patch, revision: stateRevision });
  });
  app.post("/api/itr-gps/reset", (req, res) => {
    const { action } = req.body;
    if (action === "restore") {
      appState.itrGpsRecords = structuredClone(SEED_ITR_GPS_RECORDS);
      appState.itrGpsRecords = syncItrGpsOnly(appState);
      const patch2 = { itrGpsRecords: appState.itrGpsRecords };
      schedulePersistState();
      broadcastStatePatch("Data contoh ITR GPS dipulihkan", patch2, getSourceClientId(req));
      sendJson(req, res, { patch: patch2, revision: stateRevision });
      return;
    }
    appState.itrGpsRecords = [];
    const patch = { itrGpsRecords: appState.itrGpsRecords };
    schedulePersistState();
    broadcastStatePatch("Tabel ITR GPS dikosongkan", patch, getSourceClientId(req));
    sendJson(req, res, { patch, revision: stateRevision });
  });
  app.patch("/api/itr-reports/:id", (req, res) => {
    const { id } = req.params;
    const bodyPatch = req.body;
    const idx = appState.itrReportRecords.findIndex((r) => r.id === id);
    if (idx === -1) {
      res.status(404).json({ error: "Baris Report tidak ditemukan." });
      return;
    }
    const existing = appState.itrReportRecords[idx];
    const updated = {
      ...existing,
      ...bodyPatch,
      itrStatus: bodyPatch.itrStatus !== void 0 ? normalizeStatus(bodyPatch.itrStatus) : existing.itrStatus,
      itrQty: bodyPatch.itrQty !== void 0 ? Number(bodyPatch.itrQty) : existing.itrQty,
      toQty: bodyPatch.toQty !== void 0 ? Number(bodyPatch.toQty) : existing.toQty,
      tInQty: bodyPatch.tInQty !== void 0 ? Number(bodyPatch.tInQty) : existing.tInQty,
      updatedAt: (/* @__PURE__ */ new Date()).toISOString()
    };
    const nextReports = appState.itrReportRecords.slice();
    nextReports[idx] = updated;
    appState.itrReportRecords = nextReports;
    const syncRes = syncItrReportToItr(appState.itrRecords, appState.itrReportRecords);
    const patch = { itrReportRecords: appState.itrReportRecords };
    if (syncRes.syncedCount > 0) {
      appState.itrRecords = syncRes.updatedRecords;
      patch.itrRecords = appState.itrRecords;
    }
    schedulePersistState();
    broadcastStatePatch("ITR - TOut - TIn Report YUNA diperbarui", patch, getSourceClientId(req));
    sendJson(req, res, { record: updated, patch, revision: stateRevision });
  });
  app.post("/api/itr-reports/bulk-cells", (req, res) => {
    const { updates } = req.body;
    if (!Array.isArray(updates) || updates.length === 0) {
      res.status(400).json({ error: "Daftar pembaruan sel kosong." });
      return;
    }
    const updatesByRow = /* @__PURE__ */ new Map();
    for (const u of updates) {
      let list = updatesByRow.get(u.rowId);
      if (!list) {
        list = [];
        updatesByRow.set(u.rowId, list);
      }
      list.push({ colKey: u.colKey, value: u.value });
    }
    const now = (/* @__PURE__ */ new Date()).toISOString();
    appState.itrReportRecords = appState.itrReportRecords.map((r) => {
      const rowUpdates = updatesByRow.get(r.id);
      if (!rowUpdates) return r;
      const target = { ...r, updatedAt: now };
      for (const u of rowUpdates) {
        if (u.colKey === "itrQty" || u.colKey === "toQty" || u.colKey === "tInQty") {
          target[u.colKey] = parseDecimal(u.value);
        } else if (u.colKey === "itrStatus") {
          target.itrStatus = normalizeStatus(u.value);
        } else if (u.colKey !== "id" && u.colKey !== "rowNo" && u.colKey !== "updatedAt") {
          target[u.colKey] = u.value;
        }
      }
      return target;
    });
    const syncRes = syncItrReportToItr(appState.itrRecords, appState.itrReportRecords);
    const patch = { itrReportRecords: appState.itrReportRecords };
    if (syncRes.syncedCount > 0) {
      appState.itrRecords = syncRes.updatedRecords;
      patch.itrRecords = appState.itrRecords;
    }
    schedulePersistState();
    broadcastStatePatch(`${updates.length} sel Report diperbarui`, patch, getSourceClientId(req));
    sendJson(req, res, { patch, revision: stateRevision });
  });
  app.post("/api/itr-reports/bulk-delete", (req, res) => {
    const { ids } = req.body;
    if (!Array.isArray(ids) || ids.length === 0) {
      res.status(400).json({ error: "Tidak ada baris dipilih." });
      return;
    }
    const idSet = new Set(ids);
    appState.itrReportRecords = appState.itrReportRecords.filter((r) => !idSet.has(r.id)).map((r, idx) => r.rowNo === idx + 1 ? r : { ...r, rowNo: idx + 1 });
    const patch = { itrReportRecords: appState.itrReportRecords };
    schedulePersistState();
    broadcastStatePatch(`${ids.length} baris Report dihapus`, patch, getSourceClientId(req));
    sendJson(req, res, { patch, revision: stateRevision });
  });
  app.post("/api/itr-reports/import", (req, res) => {
    const body = req.body;
    const mode = body?.mode === "replace" ? "replace" : "append";
    const { rows, preAssigned } = resolveCompactImportRows("itrReportRecords", body);
    if (!Array.isArray(rows) || rows.length === 0) {
      res.status(400).json({ error: "Data import kosong." });
      return;
    }
    const prevLen = appState.itrReportRecords.length;
    const now = (/* @__PURE__ */ new Date()).toISOString();
    const stamp = Date.now().toString(36);
    const baseLen = mode === "replace" ? 0 : prevLen;
    let withIds;
    if (preAssigned) {
      withIds = rows;
    } else {
      withIds = new Array(rows.length);
      for (let idx = 0; idx < rows.length; idx += 1) {
        const r = rows[idx];
        withIds[idx] = {
          ...r,
          id: makeFastBatchId("rep", stamp, idx),
          rowNo: baseLen + idx + 1,
          itrStatus: normalizeStatus(r.itrStatus ?? ""),
          updatedAt: now
        };
      }
    }
    appState.itrReportRecords = mode === "replace" ? withIds : [...appState.itrReportRecords, ...withIds];
    const syncRes = syncItrReportToItr(appState.itrRecords, appState.itrReportRecords);
    const patch = { itrReportRecords: appState.itrReportRecords };
    if (syncRes.syncedCount > 0) {
      appState.itrRecords = syncRes.updatedRecords;
      patch.itrRecords = appState.itrRecords;
    }
    schedulePersistState();
    broadcastStatePatch(`${withIds.length} baris Report diimpor`, patch, getSourceClientId(req));
    const responsePatch = buildImportResponsePatch("itrReportRecords", patch, body, prevLen, preAssigned);
    sendJson(req, res, { importedCount: withIds.length, patch: responsePatch, revision: stateRevision });
  });
  app.post("/api/itr-reports/reset", (req, res) => {
    const { action } = req.body;
    if (action === "restore") {
      appState.itrReportRecords = structuredClone(SEED_ITR_REPORT_RECORDS);
      const patch2 = { itrReportRecords: appState.itrReportRecords };
      schedulePersistState();
      broadcastStatePatch(
        "Data contoh ITR - TOut - TIn Report YUNA dipulihkan",
        patch2,
        getSourceClientId(req)
      );
      sendJson(req, res, { patch: patch2, revision: stateRevision });
      return;
    }
    appState.itrReportRecords = [];
    const patch = { itrReportRecords: appState.itrReportRecords };
    schedulePersistState();
    broadcastStatePatch(
      "Tabel ITR - TOut - TIn Report YUNA dikosongkan",
      patch,
      getSourceClientId(req)
    );
    sendJson(req, res, { patch, revision: stateRevision });
  });
  app.patch("/api/itr-reports-gps/:id", (req, res) => {
    const { id } = req.params;
    const bodyPatch = req.body;
    const idx = appState.itrReportGpsRecords.findIndex((r) => r.id === id);
    if (idx === -1) {
      res.status(404).json({ error: "Baris Report GPS tidak ditemukan." });
      return;
    }
    const existing = appState.itrReportGpsRecords[idx];
    const updated = {
      ...existing,
      ...bodyPatch,
      itrStatus: bodyPatch.itrStatus !== void 0 ? normalizeStatus(bodyPatch.itrStatus) : existing.itrStatus,
      itrQty: bodyPatch.itrQty !== void 0 ? Number(bodyPatch.itrQty) : existing.itrQty,
      toQty: bodyPatch.toQty !== void 0 ? Number(bodyPatch.toQty) : existing.toQty,
      tInQty: bodyPatch.tInQty !== void 0 ? Number(bodyPatch.tInQty) : existing.tInQty,
      updatedAt: (/* @__PURE__ */ new Date()).toISOString()
    };
    const nextReports = appState.itrReportGpsRecords.slice();
    nextReports[idx] = updated;
    appState.itrReportGpsRecords = nextReports;
    const syncRes = syncItrReportToItr(appState.itrGpsRecords, appState.itrReportGpsRecords);
    const patch = {
      itrReportGpsRecords: appState.itrReportGpsRecords
    };
    if (syncRes.syncedCount > 0) {
      appState.itrGpsRecords = syncRes.updatedRecords;
      patch.itrGpsRecords = appState.itrGpsRecords;
    }
    schedulePersistState();
    broadcastStatePatch("ITR - TOut - TIn Report GPS diperbarui", patch, getSourceClientId(req));
    sendJson(req, res, { record: updated, patch, revision: stateRevision });
  });
  app.post("/api/itr-reports-gps/bulk-cells", (req, res) => {
    const { updates } = req.body;
    if (!Array.isArray(updates) || updates.length === 0) {
      res.status(400).json({ error: "Daftar pembaruan sel kosong." });
      return;
    }
    const updatesByRow = /* @__PURE__ */ new Map();
    for (const u of updates) {
      let list = updatesByRow.get(u.rowId);
      if (!list) {
        list = [];
        updatesByRow.set(u.rowId, list);
      }
      list.push({ colKey: u.colKey, value: u.value });
    }
    const now = (/* @__PURE__ */ new Date()).toISOString();
    appState.itrReportGpsRecords = appState.itrReportGpsRecords.map((r) => {
      const rowUpdates = updatesByRow.get(r.id);
      if (!rowUpdates) return r;
      const target = { ...r, updatedAt: now };
      for (const u of rowUpdates) {
        if (u.colKey === "itrQty" || u.colKey === "toQty" || u.colKey === "tInQty") {
          target[u.colKey] = parseDecimal(u.value);
        } else if (u.colKey === "itrStatus") {
          target.itrStatus = normalizeStatus(u.value);
        } else if (u.colKey !== "id" && u.colKey !== "rowNo" && u.colKey !== "updatedAt") {
          target[u.colKey] = u.value;
        }
      }
      return target;
    });
    const syncRes = syncItrReportToItr(appState.itrGpsRecords, appState.itrReportGpsRecords);
    const patch = {
      itrReportGpsRecords: appState.itrReportGpsRecords
    };
    if (syncRes.syncedCount > 0) {
      appState.itrGpsRecords = syncRes.updatedRecords;
      patch.itrGpsRecords = appState.itrGpsRecords;
    }
    schedulePersistState();
    broadcastStatePatch(`${updates.length} sel Report GPS diperbarui`, patch, getSourceClientId(req));
    sendJson(req, res, { patch, revision: stateRevision });
  });
  app.post("/api/itr-reports-gps/bulk-delete", (req, res) => {
    const { ids } = req.body;
    if (!Array.isArray(ids) || ids.length === 0) {
      res.status(400).json({ error: "Tidak ada baris dipilih." });
      return;
    }
    const idSet = new Set(ids);
    appState.itrReportGpsRecords = appState.itrReportGpsRecords.filter((r) => !idSet.has(r.id)).map((r, idx) => r.rowNo === idx + 1 ? r : { ...r, rowNo: idx + 1 });
    const patch = {
      itrReportGpsRecords: appState.itrReportGpsRecords
    };
    schedulePersistState();
    broadcastStatePatch(`${ids.length} baris Report GPS dihapus`, patch, getSourceClientId(req));
    sendJson(req, res, { patch, revision: stateRevision });
  });
  app.post("/api/itr-reports-gps/import", (req, res) => {
    const body = req.body;
    const mode = body?.mode === "replace" ? "replace" : "append";
    const { rows, preAssigned } = resolveCompactImportRows("itrReportGpsRecords", body);
    if (!Array.isArray(rows) || rows.length === 0) {
      res.status(400).json({ error: "Data import kosong." });
      return;
    }
    const prevLen = appState.itrReportGpsRecords.length;
    const now = (/* @__PURE__ */ new Date()).toISOString();
    const stamp = Date.now().toString(36);
    const baseLen = mode === "replace" ? 0 : prevLen;
    let withIds;
    if (preAssigned) {
      withIds = rows;
    } else {
      withIds = new Array(rows.length);
      for (let idx = 0; idx < rows.length; idx += 1) {
        const r = rows[idx];
        withIds[idx] = {
          ...r,
          id: makeFastBatchId("repgps", stamp, idx),
          rowNo: baseLen + idx + 1,
          itrStatus: normalizeStatus(r.itrStatus ?? ""),
          updatedAt: now
        };
      }
    }
    appState.itrReportGpsRecords = mode === "replace" ? withIds : [...appState.itrReportGpsRecords, ...withIds];
    const syncRes = syncItrReportToItr(appState.itrGpsRecords, appState.itrReportGpsRecords);
    const patch = {
      itrReportGpsRecords: appState.itrReportGpsRecords
    };
    if (syncRes.syncedCount > 0) {
      appState.itrGpsRecords = syncRes.updatedRecords;
      patch.itrGpsRecords = appState.itrGpsRecords;
    }
    schedulePersistState();
    broadcastStatePatch(`${withIds.length} baris Report GPS diimpor`, patch, getSourceClientId(req));
    const responsePatch = buildImportResponsePatch("itrReportGpsRecords", patch, body, prevLen, preAssigned);
    sendJson(req, res, { importedCount: withIds.length, patch: responsePatch, revision: stateRevision });
  });
  app.post("/api/itr-reports-gps/reset", (req, res) => {
    const { action } = req.body;
    if (action === "restore") {
      appState.itrReportGpsRecords = structuredClone(SEED_ITR_REPORT_GPS_RECORDS);
      const syncRes = syncItrReportToItr(appState.itrGpsRecords, appState.itrReportGpsRecords);
      const patch2 = {
        itrReportGpsRecords: appState.itrReportGpsRecords
      };
      if (syncRes.syncedCount > 0) {
        appState.itrGpsRecords = syncRes.updatedRecords;
        patch2.itrGpsRecords = appState.itrGpsRecords;
      }
      schedulePersistState();
      broadcastStatePatch(
        "Data contoh ITR - TOut - TIn Report GPS dipulihkan",
        patch2,
        getSourceClientId(req)
      );
      sendJson(req, res, { patch: patch2, revision: stateRevision });
      return;
    }
    appState.itrReportGpsRecords = [];
    const patch = {
      itrReportGpsRecords: appState.itrReportGpsRecords
    };
    schedulePersistState();
    broadcastStatePatch(
      "Tabel ITR - TOut - TIn Report GPS dikosongkan",
      patch,
      getSourceClientId(req)
    );
    sendJson(req, res, { patch, revision: stateRevision });
  });
  const registerSoWholesaleRoutes = (basePath, stateKey, label, idPrefix, seedRecords) => {
    app.patch(`${basePath}/:id`, (req, res) => {
      const { id } = req.params;
      const bodyPatch = req.body;
      const list = appState[stateKey];
      const idx = list.findIndex((r) => r.id === id);
      if (idx === -1) {
        res.status(404).json({ error: `Baris ${label} tidak ditemukan.` });
        return;
      }
      const existing = list[idx];
      const updated = {
        ...existing,
        ...bodyPatch,
        soStatus: bodyPatch.soStatus !== void 0 ? normalizeStatus(bodyPatch.soStatus) : existing.soStatus,
        doStatus: bodyPatch.doStatus !== void 0 ? normalizeStatus(bodyPatch.doStatus) : existing.doStatus,
        soQty: bodyPatch.soQty !== void 0 ? Number(bodyPatch.soQty) : existing.soQty,
        doQty: bodyPatch.doQty !== void 0 ? Number(bodyPatch.doQty) : existing.doQty,
        updatedAt: (/* @__PURE__ */ new Date()).toISOString()
      };
      const nextRows = list.slice();
      nextRows[idx] = updated;
      appState[stateKey] = nextRows;
      const patch = { [stateKey]: nextRows };
      if (stateKey === "soWholesaleYunaRecords") {
        const syncRes = syncSoWholesaleToPoReport(appState.soReportRecords, nextRows, {
          matchBySoNumberOnly: true
        });
        if (syncRes.syncedCount > 0) {
          appState.soReportRecords = applyDeliveryBrandRule(
            applyPoGpsFilterRule(syncRes.updatedRecords)
          );
          patch.soReportRecords = appState.soReportRecords;
        }
      } else if (stateKey === "soWholesaleGpsRecords") {
        const syncRes = syncSoWholesaleToPoReport(appState.soGpsReportRecords, nextRows);
        if (syncRes.syncedCount > 0) {
          appState.soGpsReportRecords = applyDeliveryBrandRule(
            applyPoGpsFilterRule(syncRes.updatedRecords)
          );
          patch.soGpsReportRecords = appState.soGpsReportRecords;
        }
      }
      schedulePersistState();
      broadcastStatePatch(`${label} diperbarui`, patch, getSourceClientId(req));
      sendJson(req, res, { record: updated, patch, revision: stateRevision });
    });
    app.post(`${basePath}/bulk-cells`, (req, res) => {
      const { updates } = req.body;
      if (!Array.isArray(updates) || updates.length === 0) {
        res.status(400).json({ error: "Daftar pembaruan sel kosong." });
        return;
      }
      const updatesByRow = /* @__PURE__ */ new Map();
      for (const u of updates) {
        let bucket = updatesByRow.get(u.rowId);
        if (!bucket) {
          bucket = [];
          updatesByRow.set(u.rowId, bucket);
        }
        bucket.push({ colKey: u.colKey, value: u.value });
      }
      const now = (/* @__PURE__ */ new Date()).toISOString();
      const nextRows = appState[stateKey].map((r) => {
        const rowUpdates = updatesByRow.get(r.id);
        if (!rowUpdates) return r;
        const target = { ...r, updatedAt: now };
        for (const u of rowUpdates) {
          if (u.colKey === "soQty" || u.colKey === "doQty") {
            target[u.colKey] = parseDecimal(u.value);
          } else if (u.colKey === "soStatus" || u.colKey === "doStatus") {
            target[u.colKey] = normalizeStatus(u.value);
          } else if (u.colKey !== "id" && u.colKey !== "rowNo" && u.colKey !== "updatedAt") {
            target[u.colKey] = u.value;
          }
        }
        return target;
      });
      appState[stateKey] = nextRows;
      const patch = { [stateKey]: nextRows };
      if (stateKey === "soWholesaleYunaRecords") {
        const syncRes = syncSoWholesaleToPoReport(appState.soReportRecords, nextRows, {
          matchBySoNumberOnly: true
        });
        if (syncRes.syncedCount > 0) {
          appState.soReportRecords = applyDeliveryBrandRule(
            applyPoGpsFilterRule(syncRes.updatedRecords)
          );
          patch.soReportRecords = appState.soReportRecords;
        }
      } else if (stateKey === "soWholesaleGpsRecords") {
        const syncRes = syncSoWholesaleToPoReport(appState.soGpsReportRecords, nextRows);
        if (syncRes.syncedCount > 0) {
          appState.soGpsReportRecords = applyDeliveryBrandRule(
            applyPoGpsFilterRule(syncRes.updatedRecords)
          );
          patch.soGpsReportRecords = appState.soGpsReportRecords;
        }
      }
      schedulePersistState();
      broadcastStatePatch(`${updates.length} sel ${label} diperbarui`, patch, getSourceClientId(req));
      sendJson(req, res, { patch, revision: stateRevision });
    });
    app.post(`${basePath}/bulk-delete`, (req, res) => {
      const { ids } = req.body;
      if (!Array.isArray(ids) || ids.length === 0) {
        res.status(400).json({ error: "Tidak ada baris dipilih." });
        return;
      }
      const idSet = new Set(ids);
      const nextRows = appState[stateKey].filter((r) => !idSet.has(r.id)).map((r, idx) => r.rowNo === idx + 1 ? r : { ...r, rowNo: idx + 1 });
      appState[stateKey] = nextRows;
      const patch = { [stateKey]: nextRows };
      schedulePersistState();
      broadcastStatePatch(`${ids.length} baris ${label} dihapus`, patch, getSourceClientId(req));
      sendJson(req, res, { patch, revision: stateRevision });
    });
    app.post(`${basePath}/import`, (req, res) => {
      const body = req.body;
      const mode = body?.mode === "replace" ? "replace" : "append";
      const { rows, preAssigned } = resolveCompactImportRows(stateKey, body);
      if (!Array.isArray(rows) || rows.length === 0) {
        res.status(400).json({ error: "Data import kosong." });
        return;
      }
      const prevLen = appState[stateKey].length;
      const now = (/* @__PURE__ */ new Date()).toISOString();
      const stamp = Date.now().toString(36);
      const baseLen = mode === "replace" ? 0 : prevLen;
      let withIds;
      if (preAssigned) {
        withIds = rows;
      } else {
        withIds = new Array(rows.length);
        for (let idx = 0; idx < rows.length; idx += 1) {
          const r = rows[idx];
          withIds[idx] = {
            ...r,
            id: makeFastBatchId(idPrefix, stamp, idx),
            rowNo: baseLen + idx + 1,
            soStatus: normalizeStatus(r.soStatus ?? ""),
            doStatus: normalizeStatus(r.doStatus ?? ""),
            updatedAt: now
          };
        }
      }
      const nextRows = mode === "replace" ? withIds : [...appState[stateKey], ...withIds];
      appState[stateKey] = nextRows;
      const patch = { [stateKey]: nextRows };
      if (stateKey === "soWholesaleYunaRecords") {
        const syncRes = syncSoWholesaleToPoReport(appState.soReportRecords, nextRows, {
          matchBySoNumberOnly: true
        });
        if (syncRes.syncedCount > 0) {
          appState.soReportRecords = applyDeliveryBrandRule(
            applyPoGpsFilterRule(syncRes.updatedRecords)
          );
          patch.soReportRecords = appState.soReportRecords;
        }
      } else if (stateKey === "soWholesaleGpsRecords") {
        const syncRes = syncSoWholesaleToPoReport(appState.soGpsReportRecords, nextRows);
        if (syncRes.syncedCount > 0) {
          appState.soGpsReportRecords = applyDeliveryBrandRule(
            applyPoGpsFilterRule(syncRes.updatedRecords)
          );
          patch.soGpsReportRecords = appState.soGpsReportRecords;
        }
      }
      schedulePersistState();
      broadcastStatePatch(`${withIds.length} baris ${label} diimpor`, patch, getSourceClientId(req));
      const responsePatch = buildImportResponsePatch(stateKey, patch, body, prevLen, preAssigned);
      sendJson(req, res, { importedCount: withIds.length, patch: responsePatch, revision: stateRevision });
    });
    app.post(`${basePath}/reset`, (req, res) => {
      const { action } = req.body;
      const nextRows = action === "restore" ? structuredClone(seedRecords) : [];
      appState[stateKey] = nextRows;
      const patch = { [stateKey]: nextRows };
      if (action === "restore" && stateKey === "soWholesaleYunaRecords") {
        const syncRes = syncSoWholesaleToPoReport(appState.soReportRecords, nextRows, {
          matchBySoNumberOnly: true
        });
        if (syncRes.syncedCount > 0) {
          appState.soReportRecords = applyDeliveryBrandRule(
            applyPoGpsFilterRule(syncRes.updatedRecords)
          );
          patch.soReportRecords = appState.soReportRecords;
        }
      } else if (action === "restore" && stateKey === "soWholesaleGpsRecords") {
        const syncRes = syncSoWholesaleToPoReport(appState.soGpsReportRecords, nextRows);
        if (syncRes.syncedCount > 0) {
          appState.soGpsReportRecords = applyDeliveryBrandRule(
            applyPoGpsFilterRule(syncRes.updatedRecords)
          );
          patch.soGpsReportRecords = appState.soGpsReportRecords;
        }
      }
      schedulePersistState();
      broadcastStatePatch(
        action === "restore" ? `Data contoh ${label} dipulihkan` : `Tabel ${label} dikosongkan`,
        patch,
        getSourceClientId(req)
      );
      sendJson(req, res, { patch, revision: stateRevision });
    });
  };
  registerSoWholesaleRoutes(
    "/api/so-wholesale-yuna",
    "soWholesaleYunaRecords",
    "SO WHOLESALE YUNA",
    "sow-yuna",
    SEED_SO_WHOLESALE_YUNA_RECORDS
  );
  registerSoWholesaleRoutes(
    "/api/so-wholesale-gps",
    "soWholesaleGpsRecords",
    "SO WHOLESALE GPS",
    "sow-gps",
    SEED_SO_WHOLESALE_GPS_RECORDS
  );
  app.patch("/api/po-reports/:id", (req, res) => {
    const { id } = req.params;
    const bodyPatch = req.body;
    const idx = appState.soReportRecords.findIndex((r) => r.id === id);
    if (idx === -1) {
      res.status(404).json({ error: "Baris SO tidak ditemukan." });
      return;
    }
    const existingSo = appState.soReportRecords[idx];
    const draftSo = {
      ...existingSo,
      ...bodyPatch,
      updatedAt: (/* @__PURE__ */ new Date()).toISOString()
    };
    const nextRows = appState.soReportRecords.slice();
    nextRows[idx] = syncDeliveryBrandAfterBrandEdit(
      existingSo,
      draftSo,
      bodyPatch.brand !== void 0,
      bodyPatch.deliveryBrand !== void 0
    );
    appState.soReportRecords = nextRows;
    appState.soReportRecords = syncSoOnly(appState);
    const patch = { soReportRecords: appState.soReportRecords };
    schedulePersistState();
    broadcastStatePatch("Data SO diperbarui", patch, getSourceClientId(req));
    sendJson(req, res, { patch, revision: stateRevision });
  });
  app.post("/api/po-reports/bulk-cells", (req, res) => {
    const { updates } = req.body;
    if (!Array.isArray(updates) || updates.length === 0) {
      res.status(400).json({ error: "Daftar pembaruan sel kosong." });
      return;
    }
    const updatesByRow = /* @__PURE__ */ new Map();
    for (const u of updates) {
      let list = updatesByRow.get(u.rowId);
      if (!list) {
        list = [];
        updatesByRow.set(u.rowId, list);
      }
      list.push({ colKey: u.colKey, value: u.value });
    }
    const now = (/* @__PURE__ */ new Date()).toISOString();
    appState.soReportRecords = appState.soReportRecords.map((r) => {
      const rowUpdates = updatesByRow.get(r.id);
      if (!rowUpdates) return r;
      const target = { ...r, updatedAt: now };
      let touchedBrand = false;
      let touchedDeliveryBrand = false;
      for (const u of rowUpdates) {
        if (u.colKey === "brand") touchedBrand = true;
        if (u.colKey === "deliveryBrand") touchedDeliveryBrand = true;
        if (PO_NUMERIC_KEYS.has(u.colKey)) {
          target[u.colKey] = parseDecimal(u.value);
        } else if (u.colKey !== "id" && u.colKey !== "rowNo" && u.colKey !== "updatedAt") {
          target[u.colKey] = u.value;
        }
      }
      return syncDeliveryBrandAfterBrandEdit(r, target, touchedBrand, touchedDeliveryBrand);
    });
    appState.soReportRecords = syncSoOnly(appState);
    const patch = { soReportRecords: appState.soReportRecords };
    schedulePersistState();
    broadcastStatePatch(`${updates.length} sel SO diperbarui`, patch, getSourceClientId(req));
    sendJson(req, res, { patch, revision: stateRevision });
  });
  app.post("/api/po-reports/bulk-delete", (req, res) => {
    const { ids } = req.body;
    if (!Array.isArray(ids) || ids.length === 0) {
      res.status(400).json({ error: "Tidak ada baris dipilih." });
      return;
    }
    const idSet = new Set(ids);
    appState.soReportRecords = appState.soReportRecords.filter((r) => !idSet.has(r.id)).map((r, idx) => r.rowNo === idx + 1 ? r : { ...r, rowNo: idx + 1 });
    const patch = { soReportRecords: appState.soReportRecords };
    schedulePersistState();
    broadcastStatePatch(`${ids.length} baris SO dihapus`, patch, getSourceClientId(req));
    sendJson(req, res, { patch, revision: stateRevision });
  });
  app.post("/api/po-reports/import", (req, res) => {
    const body = req.body;
    const mode = body?.mode === "replace" ? "replace" : "append";
    const { rows, preAssigned } = resolveCompactImportRows("soReportRecords", body);
    if (!Array.isArray(rows) || rows.length === 0) {
      res.status(400).json({ error: "Data import SO kosong." });
      return;
    }
    const prevLen = appState.soReportRecords.length;
    const now = (/* @__PURE__ */ new Date()).toISOString();
    const stamp = Date.now().toString(36);
    const baseLen = mode === "replace" ? 0 : prevLen;
    let withIds;
    if (preAssigned) {
      withIds = rows;
    } else {
      withIds = new Array(rows.length);
      for (let idx = 0; idx < rows.length; idx += 1) {
        withIds[idx] = {
          ...rows[idx],
          id: makeFastBatchId("so", stamp, idx),
          rowNo: baseLen + idx + 1,
          updatedAt: now
        };
      }
      let synced = applyDeliveryBrandRule(applyPoGpsFilterRule(withIds));
      synced = syncItrListToPoReport(synced, appState.itrListRecords).updatedRecords;
      synced = syncSoWholesaleToPoReport(synced, appState.soWholesaleYunaRecords, {
        matchBySoNumberOnly: true
      }).updatedRecords;
      synced = syncStoresToPoReport(synced, appState.stores).updatedRecords;
      synced = syncIntercompanyToPoReport(synced, appState.intercompanyReportRecords).updatedRecords;
      withIds = applyDeliveryBrandRule(applyPoGpsFilterRule(synced));
    }
    appState.soReportRecords = mode === "replace" ? withIds : [...appState.soReportRecords, ...withIds];
    const patch = { soReportRecords: appState.soReportRecords };
    schedulePersistState();
    broadcastStatePatch(`${withIds.length} baris SO diimpor`, patch, getSourceClientId(req));
    const responsePatch = buildImportResponsePatch("soReportRecords", patch, body, prevLen, preAssigned);
    sendJson(req, res, { importedCount: withIds.length, patch: responsePatch, revision: stateRevision });
  });
  app.post("/api/po-reports/sync-itr-stores", (req, res) => {
    const listRes = syncItrListToPoReport(appState.soReportRecords, appState.itrListRecords);
    const storeRes = syncStoresToPoReport(listRes.updatedRecords, appState.stores);
    appState.soReportRecords = applyPoGpsFilterRule(storeRes.updatedRecords);
    const syncedCount = listRes.syncedCount + storeRes.syncedCount;
    const patch = { soReportRecords: appState.soReportRecords };
    if (syncedCount > 0) schedulePersistState();
    broadcastStatePatch(
      `Sinkronisasi SO selesai (${syncedCount} pembaruan)`,
      patch,
      getSourceClientId(req)
    );
    sendJson(req, res, { syncedCount, patch, revision: stateRevision });
  });
  app.post("/api/po-reports/sync-intercompany", (req, res) => {
    const icRes = syncIntercompanyToPoReport(
      appState.soReportRecords,
      appState.intercompanyReportRecords
    );
    appState.soReportRecords = applyPoGpsFilterRule(icRes.updatedRecords);
    const patch = { soReportRecords: appState.soReportRecords };
    if (icRes.syncedCount > 0) schedulePersistState();
    broadcastStatePatch(
      `Sinkronisasi Intercompany ke SO: ${icRes.syncedCount} baris disesuaikan`,
      patch,
      getSourceClientId(req)
    );
    sendJson(req, res, { syncedCount: icRes.syncedCount, patch, revision: stateRevision });
  });
  app.post("/api/po-reports/sync-so-wholesale-yuna", (req, res) => {
    const wsRes = syncSoWholesaleToPoReport(
      appState.soReportRecords,
      appState.soWholesaleYunaRecords,
      { matchBySoNumberOnly: true }
    );
    appState.soReportRecords = applyDeliveryBrandRule(applyPoGpsFilterRule(wsRes.updatedRecords));
    const patch = { soReportRecords: appState.soReportRecords };
    if (wsRes.syncedCount > 0) schedulePersistState();
    broadcastStatePatch(
      `Sinkronisasi SO WHOLESALE YUNA ke SO: ${wsRes.syncedCount} baris disesuaikan`,
      patch,
      getSourceClientId(req)
    );
    sendJson(req, res, { syncedCount: wsRes.syncedCount, patch, revision: stateRevision });
  });
  app.post("/api/po-reports/reset", (req, res) => {
    const { action } = req.body;
    if (action === "restore") {
      appState.soReportRecords = structuredClone(SEED_SO_REPORT_RECORDS);
      appState.soReportRecords = syncSoOnly(appState);
      const patch2 = { soReportRecords: appState.soReportRecords };
      schedulePersistState();
      broadcastStatePatch("Data contoh SO dipulihkan", patch2, getSourceClientId(req));
      sendJson(req, res, { patch: patch2, revision: stateRevision });
      return;
    }
    appState.soReportRecords = [];
    const patch = { soReportRecords: appState.soReportRecords };
    schedulePersistState();
    broadcastStatePatch("Tabel SO dikosongkan", patch, getSourceClientId(req));
    sendJson(req, res, { patch, revision: stateRevision });
  });
  app.patch("/api/po-reports-gps/:id", (req, res) => {
    const { id } = req.params;
    const bodyPatch = req.body;
    const idx = appState.soGpsReportRecords.findIndex((r) => r.id === id);
    if (idx === -1) {
      res.status(404).json({ error: "Baris SO GPS tidak ditemukan." });
      return;
    }
    const existingSo = appState.soGpsReportRecords[idx];
    const draftSo = {
      ...existingSo,
      ...bodyPatch,
      updatedAt: (/* @__PURE__ */ new Date()).toISOString()
    };
    const nextRows = appState.soGpsReportRecords.slice();
    nextRows[idx] = syncDeliveryBrandAfterBrandEdit(
      existingSo,
      draftSo,
      bodyPatch.brand !== void 0,
      bodyPatch.deliveryBrand !== void 0
    );
    appState.soGpsReportRecords = nextRows;
    appState.soGpsReportRecords = syncSoGpsOnly(appState);
    const patch = { soGpsReportRecords: appState.soGpsReportRecords };
    schedulePersistState();
    broadcastStatePatch("Data SO GPS diperbarui", patch, getSourceClientId(req));
    sendJson(req, res, { patch, revision: stateRevision });
  });
  app.post("/api/po-reports-gps/bulk-cells", (req, res) => {
    const { updates } = req.body;
    if (!Array.isArray(updates) || updates.length === 0) {
      res.status(400).json({ error: "Daftar pembaruan sel kosong." });
      return;
    }
    const updatesByRow = /* @__PURE__ */ new Map();
    for (const u of updates) {
      let list = updatesByRow.get(u.rowId);
      if (!list) {
        list = [];
        updatesByRow.set(u.rowId, list);
      }
      list.push({ colKey: u.colKey, value: u.value });
    }
    const now = (/* @__PURE__ */ new Date()).toISOString();
    appState.soGpsReportRecords = appState.soGpsReportRecords.map((r) => {
      const rowUpdates = updatesByRow.get(r.id);
      if (!rowUpdates) return r;
      const target = { ...r, updatedAt: now };
      let touchedBrand = false;
      let touchedDeliveryBrand = false;
      for (const u of rowUpdates) {
        if (u.colKey === "brand") touchedBrand = true;
        if (u.colKey === "deliveryBrand") touchedDeliveryBrand = true;
        if (PO_NUMERIC_KEYS.has(u.colKey)) {
          target[u.colKey] = parseDecimal(u.value);
        } else if (u.colKey !== "id" && u.colKey !== "rowNo" && u.colKey !== "updatedAt") {
          target[u.colKey] = u.value;
        }
      }
      return syncDeliveryBrandAfterBrandEdit(r, target, touchedBrand, touchedDeliveryBrand);
    });
    appState.soGpsReportRecords = syncSoGpsOnly(appState);
    const patch = { soGpsReportRecords: appState.soGpsReportRecords };
    schedulePersistState();
    broadcastStatePatch(`${updates.length} sel SO GPS diperbarui`, patch, getSourceClientId(req));
    sendJson(req, res, { patch, revision: stateRevision });
  });
  app.post("/api/po-reports-gps/bulk-delete", (req, res) => {
    const { ids } = req.body;
    if (!Array.isArray(ids) || ids.length === 0) {
      res.status(400).json({ error: "Tidak ada baris dipilih." });
      return;
    }
    const idSet = new Set(ids);
    appState.soGpsReportRecords = appState.soGpsReportRecords.filter((r) => !idSet.has(r.id)).map((r, idx) => r.rowNo === idx + 1 ? r : { ...r, rowNo: idx + 1 });
    const patch = { soGpsReportRecords: appState.soGpsReportRecords };
    schedulePersistState();
    broadcastStatePatch(`${ids.length} baris SO GPS dihapus`, patch, getSourceClientId(req));
    sendJson(req, res, { patch, revision: stateRevision });
  });
  app.post("/api/po-reports-gps/import", (req, res) => {
    const body = req.body;
    const mode = body?.mode === "replace" ? "replace" : "append";
    const { rows, preAssigned } = resolveCompactImportRows("soGpsReportRecords", body);
    if (!Array.isArray(rows) || rows.length === 0) {
      res.status(400).json({ error: "Data import SO GPS kosong." });
      return;
    }
    const prevLen = appState.soGpsReportRecords.length;
    const now = (/* @__PURE__ */ new Date()).toISOString();
    const stamp = Date.now().toString(36);
    const baseLen = mode === "replace" ? 0 : prevLen;
    let withIds;
    if (preAssigned) {
      withIds = rows;
    } else {
      withIds = new Array(rows.length);
      for (let idx = 0; idx < rows.length; idx += 1) {
        withIds[idx] = {
          ...rows[idx],
          id: makeFastBatchId("sogps", stamp, idx),
          rowNo: baseLen + idx + 1,
          updatedAt: now
        };
      }
      let synced = applyDeliveryBrandRule(applyPoGpsFilterRule(withIds));
      synced = syncItrListToPoReport(synced, appState.itrListRecords).updatedRecords;
      synced = syncSoWholesaleToPoReport(synced, appState.soWholesaleGpsRecords).updatedRecords;
      synced = syncStoresToPoReport(synced, appState.stores).updatedRecords;
      withIds = applyDeliveryBrandRule(applyPoGpsFilterRule(synced));
    }
    appState.soGpsReportRecords = mode === "replace" ? withIds : [...appState.soGpsReportRecords, ...withIds];
    const patch = { soGpsReportRecords: appState.soGpsReportRecords };
    schedulePersistState();
    broadcastStatePatch(`${withIds.length} baris SO GPS diimpor`, patch, getSourceClientId(req));
    const responsePatch = buildImportResponsePatch("soGpsReportRecords", patch, body, prevLen, preAssigned);
    sendJson(req, res, { importedCount: withIds.length, patch: responsePatch, revision: stateRevision });
  });
  app.post("/api/po-reports-gps/sync-itr-stores", (req, res) => {
    const listRes = syncItrListToPoReport(appState.soGpsReportRecords, appState.itrListRecords);
    const storeRes = syncStoresToPoReport(listRes.updatedRecords, appState.stores);
    appState.soGpsReportRecords = applyDeliveryBrandRule(
      applyPoGpsFilterRule(storeRes.updatedRecords)
    );
    const syncedCount = listRes.syncedCount + storeRes.syncedCount;
    const patch = { soGpsReportRecords: appState.soGpsReportRecords };
    if (syncedCount > 0) schedulePersistState();
    broadcastStatePatch(
      `Sinkronisasi SO GPS selesai (${syncedCount} pembaruan)`,
      patch,
      getSourceClientId(req)
    );
    sendJson(req, res, { syncedCount, patch, revision: stateRevision });
  });
  app.post("/api/po-reports-gps/sync-so-wholesale-gps", (req, res) => {
    const wsRes = syncSoWholesaleToPoReport(
      appState.soGpsReportRecords,
      appState.soWholesaleGpsRecords
    );
    appState.soGpsReportRecords = applyDeliveryBrandRule(
      applyPoGpsFilterRule(wsRes.updatedRecords)
    );
    const patch = { soGpsReportRecords: appState.soGpsReportRecords };
    if (wsRes.syncedCount > 0) schedulePersistState();
    broadcastStatePatch(
      `Sinkronisasi SO WHOLESALE GPS ke SO GPS: ${wsRes.syncedCount} baris disesuaikan`,
      patch,
      getSourceClientId(req)
    );
    sendJson(req, res, { syncedCount: wsRes.syncedCount, patch, revision: stateRevision });
  });
  app.post("/api/po-reports-gps/reset", (req, res) => {
    const { action } = req.body;
    if (action === "restore") {
      appState.soGpsReportRecords = structuredClone(SEED_SO_GPS_REPORT_RECORDS);
      appState.soGpsReportRecords = syncSoGpsOnly(appState);
      const patch2 = { soGpsReportRecords: appState.soGpsReportRecords };
      schedulePersistState();
      broadcastStatePatch("Data contoh SO GPS dipulihkan", patch2, getSourceClientId(req));
      sendJson(req, res, { patch: patch2, revision: stateRevision });
      return;
    }
    appState.soGpsReportRecords = [];
    const patch = { soGpsReportRecords: appState.soGpsReportRecords };
    schedulePersistState();
    broadcastStatePatch("Tabel SO GPS dikosongkan", patch, getSourceClientId(req));
    sendJson(req, res, { patch, revision: stateRevision });
  });
  app.patch("/api/intercompany-reports/:id", (req, res) => {
    const { id } = req.params;
    const bodyPatch = req.body;
    const idx = appState.intercompanyReportRecords.findIndex((r) => r.id === id);
    if (idx === -1) {
      res.status(404).json({ error: "Baris Intercompany tidak ditemukan." });
      return;
    }
    const nextRows = appState.intercompanyReportRecords.slice();
    nextRows[idx] = {
      ...nextRows[idx],
      ...bodyPatch,
      updatedAt: (/* @__PURE__ */ new Date()).toISOString()
    };
    appState.intercompanyReportRecords = nextRows;
    const syncRes = syncIntercompanyToPoReport(
      appState.soReportRecords,
      appState.intercompanyReportRecords
    );
    const patch = {
      intercompanyReportRecords: appState.intercompanyReportRecords
    };
    if (syncRes.syncedCount > 0) {
      appState.soReportRecords = syncRes.updatedRecords;
      patch.soReportRecords = appState.soReportRecords;
    }
    schedulePersistState();
    broadcastStatePatch("Intercompany Report diperbarui", patch, getSourceClientId(req));
    sendJson(req, res, { patch, revision: stateRevision });
  });
  app.post("/api/intercompany-reports/bulk-cells", (req, res) => {
    const { updates } = req.body;
    if (!Array.isArray(updates) || updates.length === 0) {
      res.status(400).json({ error: "Daftar pembaruan sel kosong." });
      return;
    }
    const updatesByRow = /* @__PURE__ */ new Map();
    for (const u of updates) {
      let list = updatesByRow.get(u.rowId);
      if (!list) {
        list = [];
        updatesByRow.set(u.rowId, list);
      }
      list.push({ colKey: u.colKey, value: u.value });
    }
    const now = (/* @__PURE__ */ new Date()).toISOString();
    appState.intercompanyReportRecords = appState.intercompanyReportRecords.map((r) => {
      const rowUpdates = updatesByRow.get(r.id);
      if (!rowUpdates) return r;
      const target = { ...r, updatedAt: now };
      for (const u of rowUpdates) {
        if (PO_NUMERIC_KEYS.has(u.colKey)) {
          target[u.colKey] = parseDecimal(u.value);
        } else if (u.colKey !== "id" && u.colKey !== "rowNo" && u.colKey !== "updatedAt") {
          target[u.colKey] = u.value;
        }
      }
      return target;
    });
    const syncRes = syncIntercompanyToPoReport(
      appState.soReportRecords,
      appState.intercompanyReportRecords
    );
    const patch = {
      intercompanyReportRecords: appState.intercompanyReportRecords
    };
    if (syncRes.syncedCount > 0) {
      appState.soReportRecords = syncRes.updatedRecords;
      patch.soReportRecords = appState.soReportRecords;
    }
    schedulePersistState();
    broadcastStatePatch(
      `${updates.length} sel Intercompany diperbarui`,
      patch,
      getSourceClientId(req)
    );
    sendJson(req, res, { patch, revision: stateRevision });
  });
  app.post("/api/intercompany-reports/bulk-delete", (req, res) => {
    const { ids } = req.body;
    if (!Array.isArray(ids) || ids.length === 0) {
      res.status(400).json({ error: "Tidak ada baris dipilih." });
      return;
    }
    const idSet = new Set(ids);
    appState.intercompanyReportRecords = appState.intercompanyReportRecords.filter((r) => !idSet.has(r.id)).map((r, idx) => r.rowNo === idx + 1 ? r : { ...r, rowNo: idx + 1 });
    const patch = {
      intercompanyReportRecords: appState.intercompanyReportRecords
    };
    schedulePersistState();
    broadcastStatePatch(
      `${ids.length} baris Intercompany dihapus`,
      patch,
      getSourceClientId(req)
    );
    sendJson(req, res, { patch, revision: stateRevision });
  });
  app.post("/api/intercompany-reports/import", (req, res) => {
    const body = req.body;
    const mode = body?.mode === "replace" ? "replace" : "append";
    const { rows, preAssigned } = resolveCompactImportRows("intercompanyReportRecords", body);
    if (!Array.isArray(rows) || rows.length === 0) {
      res.status(400).json({ error: "Data import kosong." });
      return;
    }
    const prevLen = appState.intercompanyReportRecords.length;
    const now = (/* @__PURE__ */ new Date()).toISOString();
    const stamp = Date.now().toString(36);
    const baseLen = mode === "replace" ? 0 : prevLen;
    let withIds;
    if (preAssigned) {
      withIds = rows;
    } else {
      withIds = new Array(rows.length);
      for (let idx = 0; idx < rows.length; idx += 1) {
        withIds[idx] = {
          ...rows[idx],
          id: makeFastBatchId("ic", stamp, idx),
          rowNo: baseLen + idx + 1,
          updatedAt: now
        };
      }
    }
    appState.intercompanyReportRecords = mode === "replace" ? withIds : [...appState.intercompanyReportRecords, ...withIds];
    const syncRes = syncIntercompanyToPoReport(
      appState.soReportRecords,
      appState.intercompanyReportRecords
    );
    const patch = {
      intercompanyReportRecords: appState.intercompanyReportRecords
    };
    if (syncRes.syncedCount > 0) {
      appState.soReportRecords = syncRes.updatedRecords;
      patch.soReportRecords = appState.soReportRecords;
    }
    schedulePersistState();
    broadcastStatePatch(
      `${withIds.length} baris Intercompany diimpor`,
      patch,
      getSourceClientId(req)
    );
    const responsePatch = buildImportResponsePatch("intercompanyReportRecords", patch, body, prevLen, preAssigned);
    sendJson(req, res, { importedCount: withIds.length, patch: responsePatch, revision: stateRevision });
  });
  app.post("/api/intercompany-reports/reset", (req, res) => {
    const { action } = req.body;
    if (action === "restore") {
      appState.intercompanyReportRecords = structuredClone(SEED_INTERCOMPANY_REPORT_RECORDS);
      const syncRes = syncIntercompanyToPoReport(
        appState.soReportRecords,
        appState.intercompanyReportRecords
      );
      const patch2 = {
        intercompanyReportRecords: appState.intercompanyReportRecords
      };
      if (syncRes.syncedCount > 0) {
        appState.soReportRecords = syncRes.updatedRecords;
        patch2.soReportRecords = appState.soReportRecords;
      }
      schedulePersistState();
      broadcastStatePatch("Data contoh Intercompany dipulihkan", patch2, getSourceClientId(req));
      sendJson(req, res, { patch: patch2, revision: stateRevision });
      return;
    }
    appState.intercompanyReportRecords = [];
    const patch = {
      intercompanyReportRecords: appState.intercompanyReportRecords
    };
    schedulePersistState();
    broadcastStatePatch("Tabel Intercompany Report dikosongkan", patch, getSourceClientId(req));
    sendJson(req, res, { patch, revision: stateRevision });
  });
  app.patch("/api/itr-list/:id", (req, res) => {
    const { id } = req.params;
    const bodyPatch = req.body;
    const idx = appState.itrListRecords.findIndex((r) => r.id === id);
    if (idx === -1) {
      res.status(404).json({ error: "Baris List of SO / ITR tidak ditemukan." });
      return;
    }
    const nextRows = appState.itrListRecords.slice();
    nextRows[idx] = {
      ...nextRows[idx],
      ...bodyPatch,
      updatedAt: (/* @__PURE__ */ new Date()).toISOString()
    };
    appState.itrListRecords = nextRows;
    const itrRes = syncItrListToItr(appState.itrRecords, appState.itrListRecords, appState.stores);
    const itrGpsRes = syncItrListToItr(appState.itrGpsRecords, appState.itrListRecords, appState.stores);
    const soRes = syncItrListToPoReport(appState.soReportRecords, appState.itrListRecords);
    const soGpsRes = syncItrListToPoReport(appState.soGpsReportRecords, appState.itrListRecords);
    const patch = { itrListRecords: appState.itrListRecords };
    if (itrRes.syncedCount > 0) {
      appState.itrRecords = itrRes.updatedRecords;
      patch.itrRecords = appState.itrRecords;
    }
    if (itrGpsRes.syncedCount > 0) {
      appState.itrGpsRecords = itrGpsRes.updatedRecords;
      patch.itrGpsRecords = appState.itrGpsRecords;
    }
    if (soRes.syncedCount > 0) {
      appState.soReportRecords = applyPoGpsFilterRule(soRes.updatedRecords);
      patch.soReportRecords = appState.soReportRecords;
    }
    if (soGpsRes.syncedCount > 0) {
      appState.soGpsReportRecords = applyPoGpsFilterRule(soGpsRes.updatedRecords);
      patch.soGpsReportRecords = appState.soGpsReportRecords;
    }
    schedulePersistState();
    broadcastStatePatch("List of SO / ITR diperbarui", patch, getSourceClientId(req));
    sendJson(req, res, { patch, revision: stateRevision });
  });
  app.post("/api/itr-list/bulk-cells", (req, res) => {
    const { updates } = req.body;
    if (!Array.isArray(updates) || updates.length === 0) {
      res.status(400).json({ error: "Daftar pembaruan sel kosong." });
      return;
    }
    const updatesByRow = /* @__PURE__ */ new Map();
    for (const u of updates) {
      let list = updatesByRow.get(u.rowId);
      if (!list) {
        list = [];
        updatesByRow.set(u.rowId, list);
      }
      list.push({ colKey: u.colKey, value: u.value });
    }
    const now = (/* @__PURE__ */ new Date()).toISOString();
    appState.itrListRecords = appState.itrListRecords.map((r) => {
      const rowUpdates = updatesByRow.get(r.id);
      if (!rowUpdates) return r;
      const target = { ...r, updatedAt: now };
      for (const u of rowUpdates) {
        if (u.colKey === "totalQuantity") {
          target.totalQuantity = parseDecimal(u.value);
        } else if (u.colKey !== "id" && u.colKey !== "rowNo" && u.colKey !== "updatedAt") {
          target[u.colKey] = u.value;
        }
      }
      return target;
    });
    const itrRes = syncItrListToItr(appState.itrRecords, appState.itrListRecords, appState.stores);
    const itrGpsRes = syncItrListToItr(appState.itrGpsRecords, appState.itrListRecords, appState.stores);
    const soRes = syncItrListToPoReport(appState.soReportRecords, appState.itrListRecords);
    const soGpsRes = syncItrListToPoReport(appState.soGpsReportRecords, appState.itrListRecords);
    const patch = { itrListRecords: appState.itrListRecords };
    if (itrRes.syncedCount > 0) {
      appState.itrRecords = itrRes.updatedRecords;
      patch.itrRecords = appState.itrRecords;
    }
    if (itrGpsRes.syncedCount > 0) {
      appState.itrGpsRecords = itrGpsRes.updatedRecords;
      patch.itrGpsRecords = appState.itrGpsRecords;
    }
    if (soRes.syncedCount > 0) {
      appState.soReportRecords = applyPoGpsFilterRule(soRes.updatedRecords);
      patch.soReportRecords = appState.soReportRecords;
    }
    if (soGpsRes.syncedCount > 0) {
      appState.soGpsReportRecords = applyPoGpsFilterRule(soGpsRes.updatedRecords);
      patch.soGpsReportRecords = appState.soGpsReportRecords;
    }
    schedulePersistState();
    broadcastStatePatch(
      `${updates.length} sel List of SO / ITR diperbarui`,
      patch,
      getSourceClientId(req)
    );
    sendJson(req, res, { patch, revision: stateRevision });
  });
  app.post("/api/itr-list/bulk-delete", (req, res) => {
    const { ids } = req.body;
    if (!Array.isArray(ids) || ids.length === 0) {
      res.status(400).json({ error: "Tidak ada baris dipilih." });
      return;
    }
    const idSet = new Set(ids);
    appState.itrListRecords = appState.itrListRecords.filter((r) => !idSet.has(r.id)).map((r, idx) => r.rowNo === idx + 1 ? r : { ...r, rowNo: idx + 1 });
    const patch = { itrListRecords: appState.itrListRecords };
    schedulePersistState();
    broadcastStatePatch(
      `${ids.length} baris List of SO / ITR dihapus`,
      patch,
      getSourceClientId(req)
    );
    sendJson(req, res, { patch, revision: stateRevision });
  });
  app.post("/api/itr-list/import", (req, res) => {
    const body = req.body;
    const mode = body?.mode === "replace" ? "replace" : "append";
    const { rows, preAssigned } = resolveCompactImportRows("itrListRecords", body);
    if (!Array.isArray(rows) || rows.length === 0) {
      res.status(400).json({ error: "Data import kosong." });
      return;
    }
    const prevLen = appState.itrListRecords.length;
    const now = (/* @__PURE__ */ new Date()).toISOString();
    const stamp = Date.now().toString(36);
    const baseLen = mode === "replace" ? 0 : prevLen;
    let withIds;
    if (preAssigned) {
      withIds = rows;
    } else {
      withIds = new Array(rows.length);
      for (let idx = 0; idx < rows.length; idx += 1) {
        withIds[idx] = {
          ...rows[idx],
          id: makeFastBatchId("lst", stamp, idx),
          rowNo: baseLen + idx + 1,
          updatedAt: now
        };
      }
    }
    appState.itrListRecords = mode === "replace" ? withIds : [...appState.itrListRecords, ...withIds];
    const itrRes = syncItrListToItr(appState.itrRecords, appState.itrListRecords, appState.stores);
    const itrGpsRes = syncItrListToItr(appState.itrGpsRecords, appState.itrListRecords, appState.stores);
    const soRes = syncItrListToPoReport(appState.soReportRecords, appState.itrListRecords);
    const soGpsRes = syncItrListToPoReport(appState.soGpsReportRecords, appState.itrListRecords);
    const patch = { itrListRecords: appState.itrListRecords };
    if (itrRes.syncedCount > 0) {
      appState.itrRecords = itrRes.updatedRecords;
      patch.itrRecords = appState.itrRecords;
    }
    if (itrGpsRes.syncedCount > 0) {
      appState.itrGpsRecords = itrGpsRes.updatedRecords;
      patch.itrGpsRecords = appState.itrGpsRecords;
    }
    if (soRes.syncedCount > 0) {
      appState.soReportRecords = applyPoGpsFilterRule(soRes.updatedRecords);
      patch.soReportRecords = appState.soReportRecords;
    }
    if (soGpsRes.syncedCount > 0) {
      appState.soGpsReportRecords = applyPoGpsFilterRule(soGpsRes.updatedRecords);
      patch.soGpsReportRecords = appState.soGpsReportRecords;
    }
    schedulePersistState();
    broadcastStatePatch(
      `${withIds.length} baris List of SO / ITR diimpor`,
      patch,
      getSourceClientId(req)
    );
    const responsePatch = buildImportResponsePatch("itrListRecords", patch, body, prevLen, preAssigned);
    sendJson(req, res, { importedCount: withIds.length, patch: responsePatch, revision: stateRevision });
  });
  app.post("/api/itr-list/sync", (req, res) => {
    const itrRes = syncItrListToItr(appState.itrRecords, appState.itrListRecords, appState.stores);
    const itrGpsRes = syncItrListToItr(appState.itrGpsRecords, appState.itrListRecords, appState.stores);
    const soRes = syncItrListToPoReport(appState.soReportRecords, appState.itrListRecords);
    const soGpsRes = syncItrListToPoReport(appState.soGpsReportRecords, appState.itrListRecords);
    const patch = {};
    if (itrRes.syncedCount > 0) {
      appState.itrRecords = itrRes.updatedRecords;
      patch.itrRecords = appState.itrRecords;
    }
    if (itrGpsRes.syncedCount > 0) {
      appState.itrGpsRecords = itrGpsRes.updatedRecords;
      patch.itrGpsRecords = appState.itrGpsRecords;
    }
    if (soRes.syncedCount > 0) {
      appState.soReportRecords = applyPoGpsFilterRule(soRes.updatedRecords);
      patch.soReportRecords = appState.soReportRecords;
    }
    if (soGpsRes.syncedCount > 0) {
      appState.soGpsReportRecords = applyPoGpsFilterRule(soGpsRes.updatedRecords);
      patch.soGpsReportRecords = appState.soGpsReportRecords;
    }
    const syncedCount = itrRes.syncedCount + itrGpsRes.syncedCount + soRes.syncedCount + soGpsRes.syncedCount;
    if (syncedCount > 0) schedulePersistState();
    broadcastStatePatch(
      `Sinkronisasi List of SO / ITR: ${syncedCount} baris diperbarui`,
      patch,
      getSourceClientId(req)
    );
    sendJson(req, res, { syncedCount, patch, revision: stateRevision });
  });
  app.post("/api/itr-list/reset", (req, res) => {
    const { action } = req.body;
    if (action === "restore") {
      appState.itrListRecords = structuredClone(SEED_ITR_LIST_RECORDS);
      const itrRes = syncItrListToItr(appState.itrRecords, appState.itrListRecords, appState.stores);
      const itrGpsRes = syncItrListToItr(appState.itrGpsRecords, appState.itrListRecords, appState.stores);
      const soRes = syncItrListToPoReport(appState.soReportRecords, appState.itrListRecords);
      const soGpsRes = syncItrListToPoReport(appState.soGpsReportRecords, appState.itrListRecords);
      const patch2 = { itrListRecords: appState.itrListRecords };
      if (itrRes.syncedCount > 0) {
        appState.itrRecords = itrRes.updatedRecords;
        patch2.itrRecords = appState.itrRecords;
      }
      if (itrGpsRes.syncedCount > 0) {
        appState.itrGpsRecords = itrGpsRes.updatedRecords;
        patch2.itrGpsRecords = appState.itrGpsRecords;
      }
      if (soRes.syncedCount > 0) {
        appState.soReportRecords = applyPoGpsFilterRule(soRes.updatedRecords);
        patch2.soReportRecords = appState.soReportRecords;
      }
      if (soGpsRes.syncedCount > 0) {
        appState.soGpsReportRecords = applyPoGpsFilterRule(soGpsRes.updatedRecords);
        patch2.soGpsReportRecords = appState.soGpsReportRecords;
      }
      schedulePersistState();
      broadcastStatePatch(
        "Data contoh List of SO / ITR dipulihkan",
        patch2,
        getSourceClientId(req)
      );
      sendJson(req, res, { patch: patch2, revision: stateRevision });
      return;
    }
    appState.itrListRecords = [];
    const patch = { itrListRecords: appState.itrListRecords };
    schedulePersistState();
    broadcastStatePatch("Tabel List of SO / ITR dikosongkan", patch, getSourceClientId(req));
    sendJson(req, res, { patch, revision: stateRevision });
  });
  app.post("/api/stores", (req, res) => {
    const body = req.body;
    if (!body.warehouseName?.trim()) {
      res.status(400).json({ error: "Warehouse Name wajib diisi." });
      return;
    }
    const newStore = {
      id: `str-${crypto2.randomUUID().slice(0, 8)}`,
      warehouseCode: body.warehouseCode?.trim() || `WH-${String(appState.stores.length + 1).padStart(3, "0")}`,
      warehouseName: body.warehouseName.trim(),
      street: body.street ?? "",
      block: body.block ?? "",
      zipCode: body.zipCode ?? "",
      city: body.city ?? "",
      county: body.county ?? "",
      country: body.country ?? "",
      state: body.state ?? "",
      location: body.location ?? "",
      buildingFloorRoom: body.buildingFloorRoom ?? "",
      defaultBinInternalNumber: body.defaultBinInternalNumber ?? "",
      inactive: body.inactive ?? "N",
      warehouseType: body.warehouseType ?? "Retail Store",
      taxOffice: body.taxOffice ?? "",
      addressName2: body.addressName2 ?? "",
      addressName3: body.addressName3 ?? "",
      businessPartnerCode: body.businessPartnerCode ?? "",
      storePhoneNumber: body.storePhoneNumber ?? "",
      closeDate1: body.closeDate1 ?? "",
      closeDate2: body.closeDate2 ?? "",
      sqm: body.sqm ?? "",
      staff: body.staff ?? "",
      openStore: body.openStore ?? "",
      conceptStore: body.conceptStore ?? "",
      channel: body.channel ?? "SIS",
      creationDateHistory: body.creationDateHistory ?? ""
    };
    appState.stores = [newStore, ...appState.stores];
    const itrRes = syncStoresToItr(appState.itrRecords, appState.stores);
    const itrGpsRes = syncStoresToItr(appState.itrGpsRecords, appState.stores);
    const soRes = syncStoresToPoReport(appState.soReportRecords, appState.stores);
    const soGpsRes = syncStoresToPoReport(appState.soGpsReportRecords, appState.stores);
    const patch = { stores: appState.stores };
    if (itrRes.syncedCount > 0) {
      appState.itrRecords = itrRes.updatedRecords;
      patch.itrRecords = appState.itrRecords;
    }
    if (itrGpsRes.syncedCount > 0) {
      appState.itrGpsRecords = itrGpsRes.updatedRecords;
      patch.itrGpsRecords = appState.itrGpsRecords;
    }
    if (soRes.syncedCount > 0) {
      appState.soReportRecords = soRes.updatedRecords;
      patch.soReportRecords = appState.soReportRecords;
    }
    if (soGpsRes.syncedCount > 0) {
      appState.soGpsReportRecords = soGpsRes.updatedRecords;
      patch.soGpsReportRecords = appState.soGpsReportRecords;
    }
    schedulePersistState();
    broadcastStatePatch("Store Name ditambahkan", patch, getSourceClientId(req));
    sendJson(req, res, { store: newStore, patch, revision: stateRevision }, 201);
  });
  app.patch("/api/stores/:id", (req, res) => {
    const { id } = req.params;
    const idx = appState.stores.findIndex((s2) => s2.id === id);
    if (idx === -1) {
      res.status(404).json({ error: "Store Name tidak ditemukan." });
      return;
    }
    const nextStores = appState.stores.slice();
    nextStores[idx] = { ...nextStores[idx], ...req.body };
    appState.stores = nextStores;
    const itrRes = syncStoresToItr(appState.itrRecords, appState.stores);
    const itrGpsRes = syncStoresToItr(appState.itrGpsRecords, appState.stores);
    const soRes = syncStoresToPoReport(appState.soReportRecords, appState.stores);
    const soGpsRes = syncStoresToPoReport(appState.soGpsReportRecords, appState.stores);
    const patch = { stores: appState.stores };
    if (itrRes.syncedCount > 0) {
      appState.itrRecords = itrRes.updatedRecords;
      patch.itrRecords = appState.itrRecords;
    }
    if (itrGpsRes.syncedCount > 0) {
      appState.itrGpsRecords = itrGpsRes.updatedRecords;
      patch.itrGpsRecords = appState.itrGpsRecords;
    }
    if (soRes.syncedCount > 0) {
      appState.soReportRecords = soRes.updatedRecords;
      patch.soReportRecords = appState.soReportRecords;
    }
    if (soGpsRes.syncedCount > 0) {
      appState.soGpsReportRecords = soGpsRes.updatedRecords;
      patch.soGpsReportRecords = appState.soGpsReportRecords;
    }
    schedulePersistState();
    broadcastStatePatch("Store Name diperbarui", patch, getSourceClientId(req));
    sendJson(req, res, { store: appState.stores[idx], patch, revision: stateRevision });
  });
  app.post("/api/stores/bulk-cells", (req, res) => {
    const { updates } = req.body;
    if (!Array.isArray(updates) || updates.length === 0) {
      res.status(400).json({ error: "Daftar pembaruan sel kosong." });
      return;
    }
    const updatesByRow = /* @__PURE__ */ new Map();
    for (const u of updates) {
      let list = updatesByRow.get(u.rowId);
      if (!list) {
        list = [];
        updatesByRow.set(u.rowId, list);
      }
      list.push({ colKey: u.colKey, value: u.value });
    }
    appState.stores = appState.stores.map((s2) => {
      const rowUpdates = updatesByRow.get(s2.id);
      if (!rowUpdates) return s2;
      const target = { ...s2 };
      for (const u of rowUpdates) {
        if (u.colKey === "id") continue;
        target[u.colKey] = u.value;
      }
      return target;
    });
    const itrRes = syncStoresToItr(appState.itrRecords, appState.stores);
    const itrGpsRes = syncStoresToItr(appState.itrGpsRecords, appState.stores);
    const soRes = syncStoresToPoReport(appState.soReportRecords, appState.stores);
    const soGpsRes = syncStoresToPoReport(appState.soGpsReportRecords, appState.stores);
    const patch = { stores: appState.stores };
    if (itrRes.syncedCount > 0) {
      appState.itrRecords = itrRes.updatedRecords;
      patch.itrRecords = appState.itrRecords;
    }
    if (itrGpsRes.syncedCount > 0) {
      appState.itrGpsRecords = itrGpsRes.updatedRecords;
      patch.itrGpsRecords = appState.itrGpsRecords;
    }
    if (soRes.syncedCount > 0) {
      appState.soReportRecords = soRes.updatedRecords;
      patch.soReportRecords = appState.soReportRecords;
    }
    if (soGpsRes.syncedCount > 0) {
      appState.soGpsReportRecords = soGpsRes.updatedRecords;
      patch.soGpsReportRecords = appState.soGpsReportRecords;
    }
    schedulePersistState();
    broadcastStatePatch(
      `${updates.length} sel Store Name diperbarui`,
      patch,
      getSourceClientId(req)
    );
    sendJson(req, res, { patch, revision: stateRevision });
  });
  app.post("/api/stores/bulk-delete", (req, res) => {
    const { ids } = req.body;
    if (!Array.isArray(ids) || ids.length === 0) {
      res.status(400).json({ error: "Tidak ada baris dipilih." });
      return;
    }
    const idSet = new Set(ids);
    appState.stores = appState.stores.filter((s2) => !idSet.has(s2.id));
    const patch = { stores: appState.stores };
    schedulePersistState();
    broadcastStatePatch(`${ids.length} baris Store Name dihapus`, patch, getSourceClientId(req));
    sendJson(req, res, { patch, revision: stateRevision });
  });
  app.post("/api/stores/import", (req, res) => {
    const body = req.body;
    const mode = body?.mode === "replace" ? "replace" : "append";
    const { rows: incoming, preAssigned } = resolveCompactImportRows("stores", body, "stores");
    if (!Array.isArray(incoming) || incoming.length === 0) {
      res.status(400).json({ error: "Data Store Name kosong." });
      return;
    }
    const prevLen = appState.stores.length;
    const stamp = Date.now().toString(36);
    let created;
    if (preAssigned) {
      created = incoming;
    } else {
      created = new Array(incoming.length);
      for (let idx = 0; idx < incoming.length; idx += 1) {
        created[idx] = {
          ...incoming[idx],
          id: makeFastBatchId("str", stamp, idx)
        };
      }
    }
    appState.stores = mode === "replace" ? created : [...appState.stores, ...created];
    const itrRes = syncStoresToItr(appState.itrRecords, appState.stores);
    const itrGpsRes = syncStoresToItr(appState.itrGpsRecords, appState.stores);
    const soRes = syncStoresToPoReport(appState.soReportRecords, appState.stores);
    const soGpsRes = syncStoresToPoReport(appState.soGpsReportRecords, appState.stores);
    const patch = { stores: appState.stores };
    if (itrRes.syncedCount > 0) {
      appState.itrRecords = itrRes.updatedRecords;
      patch.itrRecords = appState.itrRecords;
    }
    if (itrGpsRes.syncedCount > 0) {
      appState.itrGpsRecords = itrGpsRes.updatedRecords;
      patch.itrGpsRecords = appState.itrGpsRecords;
    }
    if (soRes.syncedCount > 0) {
      appState.soReportRecords = soRes.updatedRecords;
      patch.soReportRecords = appState.soReportRecords;
    }
    if (soGpsRes.syncedCount > 0) {
      appState.soGpsReportRecords = soGpsRes.updatedRecords;
      patch.soGpsReportRecords = appState.soGpsReportRecords;
    }
    schedulePersistState();
    broadcastStatePatch(`${created.length} Store Name diimpor`, patch, getSourceClientId(req));
    const responsePatch = buildImportResponsePatch("stores", patch, body, prevLen, preAssigned);
    sendJson(req, res, { importedCount: created.length, patch: responsePatch, revision: stateRevision });
  });
  app.post("/api/stores/sync", (req, res) => {
    const itrRes = syncStoresToItr(appState.itrRecords, appState.stores);
    const itrGpsRes = syncStoresToItr(appState.itrGpsRecords, appState.stores);
    const soRes = syncStoresToPoReport(appState.soReportRecords, appState.stores);
    const soGpsRes = syncStoresToPoReport(appState.soGpsReportRecords, appState.stores);
    const patch = {};
    if (itrRes.syncedCount > 0) {
      appState.itrRecords = itrRes.updatedRecords;
      patch.itrRecords = appState.itrRecords;
    }
    if (itrGpsRes.syncedCount > 0) {
      appState.itrGpsRecords = itrGpsRes.updatedRecords;
      patch.itrGpsRecords = appState.itrGpsRecords;
    }
    if (soRes.syncedCount > 0) {
      appState.soReportRecords = soRes.updatedRecords;
      patch.soReportRecords = appState.soReportRecords;
    }
    if (soGpsRes.syncedCount > 0) {
      appState.soGpsReportRecords = soGpsRes.updatedRecords;
      patch.soGpsReportRecords = appState.soGpsReportRecords;
    }
    const syncedCount = itrRes.syncedCount + itrGpsRes.syncedCount + soRes.syncedCount + soGpsRes.syncedCount;
    if (syncedCount > 0) schedulePersistState();
    broadcastStatePatch(
      `Sinkronisasi Store Name selesai (${syncedCount} baris diperbarui)`,
      patch,
      getSourceClientId(req)
    );
    sendJson(req, res, { syncedCount, patch, revision: stateRevision });
  });
  app.post("/api/stores/reset", (req, res) => {
    const { action } = req.body;
    if (action === "restore") {
      appState.stores = structuredClone(SEED_STORES);
      const itrRes = syncStoresToItr(appState.itrRecords, appState.stores);
      const itrGpsRes = syncStoresToItr(appState.itrGpsRecords, appState.stores);
      const soRes = syncStoresToPoReport(appState.soReportRecords, appState.stores);
      const soGpsRes = syncStoresToPoReport(appState.soGpsReportRecords, appState.stores);
      const patch2 = { stores: appState.stores };
      if (itrRes.syncedCount > 0) {
        appState.itrRecords = itrRes.updatedRecords;
        patch2.itrRecords = appState.itrRecords;
      }
      if (itrGpsRes.syncedCount > 0) {
        appState.itrGpsRecords = itrGpsRes.updatedRecords;
        patch2.itrGpsRecords = appState.itrGpsRecords;
      }
      if (soRes.syncedCount > 0) {
        appState.soReportRecords = soRes.updatedRecords;
        patch2.soReportRecords = appState.soReportRecords;
      }
      if (soGpsRes.syncedCount > 0) {
        appState.soGpsReportRecords = soGpsRes.updatedRecords;
        patch2.soGpsReportRecords = appState.soGpsReportRecords;
      }
      schedulePersistState();
      broadcastStatePatch("Data contoh Store Name dipulihkan", patch2, getSourceClientId(req));
      sendJson(req, res, { patch: patch2, revision: stateRevision });
      return;
    }
    appState.stores = [];
    const patch = { stores: appState.stores };
    schedulePersistState();
    broadcastStatePatch("Tabel Store Name dikosongkan", patch, getSourceClientId(req));
    sendJson(req, res, { patch, revision: stateRevision });
  });
  app.get("/api/customization", (req, res) => {
    sendJson(req, res, { customization: appCustomization });
  });
  app.put("/api/customization", (req, res) => {
    const incoming = req.body?.customization ?? req.body;
    const normalized = normalizeAppCustomization(incoming);
    normalized.updatedAt = (/* @__PURE__ */ new Date()).toISOString();
    appCustomization = normalized;
    persistCustomizationSync();
    broadcastCustomizationUpdate(appCustomization, getSourceClientId(req));
    sendJson(req, res, { customization: appCustomization });
  });
  registerAiRoutes(app);
  let viteInstance = null;
  if (process.env.NODE_ENV !== "production") {
    let viteMiddleware = null;
    let viteError = null;
    const hmrDisabled = process.env.DISABLE_HMR === "true";
    const viteReady = import("vite").then(
      ({ createServer: createViteServer }) => createViteServer({
        server: {
          middlewareMode: true,
          allowedHosts: true,
          ws: hmrDisabled ? false : { server: httpServer }
        },
        appType: "spa"
      })
    ).then((vite) => {
      viteInstance = vite;
      viteMiddleware = vite.middlewares;
    }).catch((err) => {
      viteError = err instanceof Error ? err : new Error(String(err));
      console.error("Failed to initialize Vite dev middleware:", viteError);
    });
    app.use(async (req, res, next) => {
      if (!viteMiddleware && !viteError) {
        await viteReady;
      }
      if (viteError) {
        res.status(500).send("Vite initialization failed");
        return;
      }
      viteMiddleware(req, res, next);
    });
  } else {
    const distDir = path.resolve(process.cwd(), "dist");
    app.use(express.static(distDir));
    app.get("*", (_req, res) => {
      res.sendFile(path.join(distDir, "index.html"));
    });
  }
  httpServer.listen(PORT, "0.0.0.0", () => {
    console.log(`Server running on http://0.0.0.0:${PORT}`);
    setImmediate(() => {
      try {
        getFullStateCache();
      } catch (err) {
        console.error("Failed to warm state cache:", err);
      }
    });
  });
  const shutdown = () => {
    flushPersistStateSync();
    for (const res of sseClients.keys()) {
      res.end();
    }
    sseClients.clear();
    void Promise.resolve(viteInstance?.close()).finally(() => {
      httpServer.close(() => {
        process.exit(0);
      });
      setTimeout(() => process.exit(0), 1e3).unref();
    });
  };
  process.once("SIGTERM", shutdown);
  process.once("SIGINT", shutdown);
}
startServer();
