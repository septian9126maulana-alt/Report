import fs from 'node:fs';
import fsp from 'node:fs/promises';
import http from 'node:http';
import path from 'node:path';
import crypto from 'node:crypto';
import zlib from 'node:zlib';
import express, { type Request, type Response } from 'express';
import {
  INITIAL_APP_STATE,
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
} from './src/data/seedData';
import {
  applyDeliveryBrandRule,
  applyPoGpsFilterRule,
  EMPTY_DELIVERY_TRACKING_DEFAULTS,
  normalizeStatus,
  parseDecimal,
  syncDeliveryBrandAfterBrandEdit,
  syncIntercompanyToPoReport,
  syncItrListToItr,
  syncItrListToPoReport,
  syncItrReportToItr,
  syncSoWholesaleToPoReport,
  syncStoresToItr,
  syncStoresToPoReport,
} from './src/utils/transferLogic';
import type {
  AppStatePayload,
  ITRRecord,
  ITRReportRecord,
  ItrListRecord,
  PoReportRecord,
  SoWholesaleRecord,
  StoreItem,
} from './src/types/transfer';
import { normalizeRecordsScientificNumbers } from './src/utils/excelNumberText';
import { registerAiRoutes } from './serverAi';
import {
  createDefaultAppCustomization,
  normalizeAppCustomization,
  type AppCustomization,
} from './src/types/customization';
import {
  decodeTableChunk,
  TABLE_CHUNK_ENCODING,
  TABLE_KEYS,
  type TableKey,
} from './src/lib/tableChunkCodec';

const PORT = 3000;
const DATA_DIR = path.resolve(process.cwd(), '.data');
const STATE_FILE = path.join(DATA_DIR, 'app-state.json');
const CUSTOMIZATION_FILE = path.join(DATA_DIR, 'app-customization.json');

function ensureDataDir() {
  if (!fs.existsSync(DATA_DIR)) {
    fs.mkdirSync(DATA_DIR, { recursive: true });
  }
}

function runAllAutoSyncs(state: AppStatePayload): AppStatePayload {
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
    soGpsReportRecords,
  };
}

function syncItrOnly(state: AppStatePayload): ITRRecord[] {
  let itrRecords = applyDeliveryBrandRule(state.itrRecords);
  itrRecords = syncItrListToItr(itrRecords, state.itrListRecords, state.stores).updatedRecords;
  itrRecords = syncStoresToItr(itrRecords, state.stores).updatedRecords;
  itrRecords = syncItrReportToItr(itrRecords, state.itrReportRecords).updatedRecords;
  return itrRecords;
}

function syncItrGpsOnly(state: AppStatePayload): ITRRecord[] {
  let itrGpsRecords = applyDeliveryBrandRule(state.itrGpsRecords);
  itrGpsRecords = syncItrListToItr(itrGpsRecords, state.itrListRecords, state.stores).updatedRecords;
  itrGpsRecords = syncStoresToItr(itrGpsRecords, state.stores).updatedRecords;
  itrGpsRecords = syncItrReportToItr(itrGpsRecords, state.itrReportGpsRecords).updatedRecords;
  return itrGpsRecords;
}

function syncSoOnly(state: AppStatePayload): PoReportRecord[] {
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

function syncSoGpsOnly(state: AppStatePayload): PoReportRecord[] {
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

function loadState(): AppStatePayload {
  ensureDataDir();
  if (!fs.existsSync(STATE_FILE)) {
    const initial = runAllAutoSyncs(structuredClone(INITIAL_APP_STATE));
    fs.writeFileSync(STATE_FILE, JSON.stringify(initial), 'utf8');
    return initial;
  }
  try {
    const raw = fs.readFileSync(STATE_FILE, 'utf8');
    const parsed = JSON.parse(raw) as Partial<AppStatePayload>;
    const hydratedItrDefaults = {
      ...EMPTY_DELIVERY_TRACKING_DEFAULTS,
      customerVendorCode: '',
      totalQty: 0,
      creationTimeInclSecs: '',
      updateFullTime: '',
      cancelationDate: '',
      creationDate: '',
      dateOfReporting: '',
      documentDate: '',
    };
    const hydratedPoDefaults = {
      ...EMPTY_DELIVERY_TRACKING_DEFAULTS,
      customerVendorCode: '',
    };
    const hydratedStoreDefaults = {
      block: '',
      zipCode: '',
      county: '',
      country: '',
      defaultBinInternalNumber: '',
      taxOffice: '',
      addressName2: '',
      addressName3: '',
      closeDate1: '',
      closeDate2: '',
      creationDateHistory: '',
    };
    const hydrated: AppStatePayload = {
      itrRecords: Array.isArray(parsed.itrRecords)
        ? parsed.itrRecords.map((r) => ({ ...hydratedItrDefaults, ...r }))
        : structuredClone(SEED_ITR_RECORDS),
      itrGpsRecords: Array.isArray(parsed.itrGpsRecords)
        ? parsed.itrGpsRecords.map((r) => ({ ...hydratedItrDefaults, ...r }))
        : structuredClone(SEED_ITR_GPS_RECORDS),
      itrReportRecords: Array.isArray(parsed.itrReportRecords)
        ? parsed.itrReportRecords
        : structuredClone(SEED_ITR_REPORT_RECORDS),
      itrReportGpsRecords: Array.isArray(parsed.itrReportGpsRecords)
        ? parsed.itrReportGpsRecords
        : structuredClone(SEED_ITR_REPORT_GPS_RECORDS),
      soReportRecords: Array.isArray(parsed.soReportRecords)
        ? parsed.soReportRecords.map((r) => ({ ...hydratedPoDefaults, ...r }))
        : structuredClone(SEED_SO_REPORT_RECORDS),
      soGpsReportRecords: Array.isArray(parsed.soGpsReportRecords)
        ? parsed.soGpsReportRecords.map((r) => ({ ...hydratedPoDefaults, ...r }))
        : structuredClone(SEED_SO_GPS_REPORT_RECORDS),
      soWholesaleYunaRecords: Array.isArray(parsed.soWholesaleYunaRecords)
        ? parsed.soWholesaleYunaRecords
        : structuredClone(SEED_SO_WHOLESALE_YUNA_RECORDS),
      soWholesaleGpsRecords: Array.isArray(parsed.soWholesaleGpsRecords)
        ? parsed.soWholesaleGpsRecords
        : structuredClone(SEED_SO_WHOLESALE_GPS_RECORDS),
      intercompanyReportRecords: Array.isArray(parsed.intercompanyReportRecords)
        ? parsed.intercompanyReportRecords.map((r) => ({ ...hydratedPoDefaults, ...r }))
        : structuredClone(SEED_INTERCOMPANY_REPORT_RECORDS),
      itrListRecords: Array.isArray(parsed.itrListRecords)
        ? parsed.itrListRecords
        : structuredClone(SEED_ITR_LIST_RECORDS),
      stores: Array.isArray(parsed.stores)
        ? parsed.stores.map((s) => ({ ...hydratedStoreDefaults, ...s }))
        : structuredClone(SEED_STORES),
    };
    return runAllAutoSyncs(hydrated);
  } catch {
    const fallback = runAllAutoSyncs(structuredClone(INITIAL_APP_STATE));
    fs.writeFileSync(STATE_FILE, JSON.stringify(fallback), 'utf8');
    return fallback;
  }
}

let appState: AppStatePayload = loadState();
let stateRevision = 1;

function normalizeLoadedScientificNumbers(state: AppStatePayload): boolean {
  let changed = false;
  for (const rows of Object.values(state)) {
    if (Array.isArray(rows) && normalizeRecordsScientificNumbers(rows as Array<Record<string, unknown>>)) {
      changed = true;
    }
  }
  return changed;
}

if (normalizeLoadedScientificNumbers(appState)) {
  fs.writeFileSync(STATE_FILE, JSON.stringify(appState), 'utf8');
}

// Debounced async disk persistence (0ms stall on mutations, coalesced writes, guaranteed flush on exit)
let persistTimer: ReturnType<typeof setTimeout> | null = null;
let persistInFlight = false;
let persistDirty = false;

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
    await fsp.writeFile(tmpFile, serialized, 'utf8');
    await fsp.rename(tmpFile, STATE_FILE);
  } catch (err) {
    console.error('Failed to persist state asynchronously:', err);
  } finally {
    persistInFlight = false;
    if (persistDirty) {
      persistDirty = false;
      void writeStateAsync();
    }
  }
}

let stateEpoch = 1;
type CachedJsonPayload = { epoch: number; raw: Buffer; gzip: Buffer };
let fullStateCache: CachedJsonPayload | null = null;
const tableJsonCache = new Map<TableKey, CachedJsonPayload>();

function invalidateStateJsonCache() {
  stateEpoch += 1;
  fullStateCache = null;
  tableJsonCache.clear();
}

function gzipJsonBuffer(raw: Buffer): Buffer {
  return zlib.gzipSync(raw, { level: 1 });
}

function sendCachedJson(req: Request, res: Response, cache: CachedJsonPayload) {
  const acceptEncoding = req.headers['accept-encoding'] ?? '';
  if (typeof acceptEncoding === 'string' && acceptEncoding.includes('gzip')) {
    res.status(200);
    res.setHeader('Content-Type', 'application/json; charset=utf-8');
    res.setHeader('Content-Encoding', 'gzip');
    res.setHeader('Vary', 'Accept-Encoding');
    res.send(cache.gzip);
    return;
  }
  res.status(200).type('application/json').send(cache.raw);
}

function getFullStateCache(): CachedJsonPayload {
  if (fullStateCache && fullStateCache.epoch === stateEpoch) return fullStateCache;
  const raw = Buffer.from(
    JSON.stringify({
      state: appState,
      revision: stateRevision,
      activeClients: sseClients.size,
    }),
    'utf8'
  );
  fullStateCache = { epoch: stateEpoch, raw, gzip: gzipJsonBuffer(raw) };
  return fullStateCache;
}

function getTableCache(tableKey: TableKey): CachedJsonPayload {
  const hit = tableJsonCache.get(tableKey);
  if (hit && hit.epoch === stateEpoch) return hit;
  const raw = Buffer.from(
    JSON.stringify({
      key: tableKey,
      rows: appState[tableKey],
      revision: stateRevision,
    }),
    'utf8'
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

function loadCustomization(): AppCustomization {
  ensureDataDir();
  if (!fs.existsSync(CUSTOMIZATION_FILE)) {
    return createDefaultAppCustomization();
  }
  try {
    const raw = fs.readFileSync(CUSTOMIZATION_FILE, 'utf8');
    return normalizeAppCustomization(JSON.parse(raw));
  } catch {
    return createDefaultAppCustomization();
  }
}

let appCustomization: AppCustomization = loadCustomization();

function persistCustomizationSync() {
  try {
    ensureDataDir();
    const tmpFile = `${CUSTOMIZATION_FILE}.tmp`;
    fs.writeFileSync(tmpFile, JSON.stringify(appCustomization), 'utf8');
    fs.renameSync(tmpFile, CUSTOMIZATION_FILE);
  } catch (err) {
    console.error('Failed to persist customization:', err);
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
    fs.writeFileSync(tmpFile, JSON.stringify(appState), 'utf8');
    fs.renameSync(tmpFile, STATE_FILE);
  } catch (err) {
    console.error('Failed to flush state on shutdown:', err);
  }
}

// Fast gzip JSON responder (shrinks large 38,000+ row payloads by ~90%)
function sendJson(req: Request, res: Response, payload: unknown, status = 200) {
  const json = JSON.stringify(payload);
  const acceptEncoding = req.headers['accept-encoding'] ?? '';
  if (json.length > 1024 && typeof acceptEncoding === 'string' && acceptEncoding.includes('gzip')) {
    zlib.gzip(json, { level: 1 }, (err, compressed) => {
      if (err) {
        res.status(status).type('application/json').send(json);
        return;
      }
      res.status(status);
      res.setHeader('Content-Type', 'application/json; charset=utf-8');
      res.setHeader('Content-Encoding', 'gzip');
      res.setHeader('Vary', 'Accept-Encoding');
      res.send(compressed);
    });
    return;
  }
  res.status(status).type('application/json').send(json);
}

// Map SSE Response -> clientId so we never echo a client's own mutation back over SSE
const sseClients = new Map<Response, string>();

function broadcastClientsCount() {
  const payload = JSON.stringify({ activeClients: sseClients.size });
  for (const res of sseClients.keys()) {
    res.write(`event: clients\ndata: ${payload}\n\n`);
  }
}

function broadcastStatePatch(
  reason: string,
  patch: Partial<AppStatePayload>,
  sourceClientId?: string
) {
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
    activeClients: sseClients.size,
  });
  for (const [res, clientId] of sseClients.entries()) {
    if (sourceClientId && clientId === sourceClientId) continue;
    res.write(`event: state-update\ndata: ${payload}\n\n`);
  }
}

function broadcastCustomizationUpdate(customization: AppCustomization, sourceClientId?: string) {
  if (sseClients.size === 0) return;
  const payload = JSON.stringify({ customization });
  for (const [res, clientId] of sseClients.entries()) {
    if (sourceClientId && clientId === sourceClientId) continue;
    res.write(`event: customization-update\ndata: ${payload}\n\n`);
  }
}

function getSourceClientId(req: Request): string {
  const header = req.header('x-client-id');
  return typeof header === 'string' ? header : '';
}

function todayIsoDate(): string {
  return new Date().toISOString().slice(0, 10);
}

const PO_NUMERIC_KEYS = new Set<keyof PoReportRecord>([
  'poQty',
  'soQty',
  'doQty',
  'grpoQty',
  'toQty',
  'tiQty',
  'toReturQty',
  'tiReturQty',
]);

interface CompactImportBody<T> {
  rows?: T[];
  stores?: T[];
  compactPayload?: string;
  encoding?: string;
  mode?: 'append' | 'replace';
  noEcho?: boolean;
  expectedBaseLen?: number;
}

function makeFastBatchId(prefix: string, stamp: string, idx: number): string {
  return `${prefix}-${stamp}-${idx.toString(36)}`;
}

function resolveCompactImportRows<K extends TableKey>(
  tableKey: K,
  body: CompactImportBody<unknown>,
  fallbackKey?: 'stores'
): { rows: AppStatePayload[K] | null; preAssigned: boolean } {
  if (body?.encoding === TABLE_CHUNK_ENCODING && typeof body.compactPayload === 'string') {
    const decoded = decodeTableChunk(tableKey, body.compactPayload);
    return { rows: decoded, preAssigned: true };
  }
  const raw = Array.isArray(body?.rows)
    ? body.rows
    : fallbackKey && Array.isArray(body?.[fallbackKey])
      ? body[fallbackKey]
      : null;
  return { rows: raw as AppStatePayload[K] | null, preAssigned: false };
}

function buildImportResponsePatch<K extends TableKey>(
  tableKey: K,
  fullPatch: Partial<AppStatePayload>,
  body: CompactImportBody<unknown>,
  prevLen: number,
  preAssigned: boolean
): Partial<AppStatePayload> {
  const mode = body?.mode === 'replace' ? 'replace' : 'append';
  const expectedBaseLen =
    typeof body?.expectedBaseLen === 'number' ? body.expectedBaseLen : -1;
  if (
    body?.noEcho === true &&
    preAssigned &&
    (mode === 'replace' || expectedBaseLen === prevLen)
  ) {
    const slim: Partial<AppStatePayload> = {};
    for (const k of Object.keys(fullPatch) as Array<keyof AppStatePayload>) {
      if (k !== tableKey) {
        (slim as Record<string, unknown>)[k] = fullPatch[k];
      }
    }
    return slim;
  }
  return fullPatch;
}

async function startServer() {
  const app = express();
  const httpServer = http.createServer(app);
  // Support 100,000+ row imports cleanly (express.json also natively inflates Content-Encoding: gzip)
  app.use(express.json({ limit: '100mb' }));

  app.get('/api/health', (_req: Request, res: Response) => {
    res.json({ ok: true });
  });

  app.get('/api/events', (req: Request, res: Response) => {
    const clientId = typeof req.query.clientId === 'string' ? req.query.clientId : '';
    res.setHeader('Content-Type', 'text/event-stream');
    res.setHeader('Cache-Control', 'no-cache');
    res.setHeader('Connection', 'keep-alive');
    res.flushHeaders();

    sseClients.set(res, clientId);
    res.write(
      `event: connected\ndata: ${JSON.stringify({
        activeClients: sseClients.size,
        revision: stateRevision,
      })}\n\n`
    );
    broadcastClientsCount();

    const heartbeat = setInterval(() => {
      res.write(`: heartbeat\n\n`);
    }, 25000);

    req.on('close', () => {
      clearInterval(heartbeat);
      sseClients.delete(res);
      broadcastClientsCount();
    });
  });

  app.get('/api/state', (req: Request, res: Response) => {
    sendCachedJson(req, res, getFullStateCache());
  });

  app.get('/api/state/meta', (req: Request, res: Response) => {
    const counts = {} as Record<TableKey, number>;
    for (const key of TABLE_KEYS) {
      counts[key] = appState[key].length;
    }
    sendJson(req, res, {
      revision: stateRevision,
      activeClients: sseClients.size,
      counts,
    });
  });

  app.get('/api/tables/:key', (req: Request, res: Response) => {
    const key = req.params.key as TableKey;
    if (!TABLE_KEYS.includes(key)) {
      res.status(404).json({ error: 'Tabel tidak ditemukan.' });
      return;
    }
    sendCachedJson(req, res, getTableCache(key));
  });

  // ==========================================================================
  // 1. ITR (/api/itr/*) — independent from ITR - TOut - TIn Report
  // ==========================================================================
  app.post('/api/itr', (req: Request, res: Response) => {
    const body = req.body as Partial<ITRRecord>;
    if (!body.itrNumber || !body.itrNumber.trim()) {
      res.status(400).json({ error: 'ITR Number wajib diisi.' });
      return;
    }

    const now = new Date().toISOString();
    const today = todayIsoDate();

    const newRec: ITRRecord = {
      id: `itr-${crypto.randomUUID().slice(0, 8)}`,
      rowNo: 1,
      prepare: body.prepare ?? 'DRAFT',
      filter: body.filter ?? 'YUNA REGULAR',
      storeName: body.storeName ?? '',
      dateCopy: body.dateCopy ?? today,
      datePicking: body.datePicking ?? '',
      postingDate: body.postingDate ?? today,
      dateOfUpdate: body.dateOfUpdate ?? today,
      dueDate: body.dueDate ?? '',
      generationTime: body.generationTime ?? new Date().toTimeString().slice(0, 5),
      brand: body.brand ?? '',
      ...EMPTY_DELIVERY_TRACKING_DEFAULTS,
      itrNumber: body.itrNumber.trim(),
      itrDate: body.itrDate ?? today,
      reason: body.reason ?? 'Replenishment',
      fromWarehouse: body.fromWarehouse ?? 'YRG10001',
      toWarehouse: body.toWarehouse || body.storeName || '',
      customerVendorCode: body.customerVendorCode ?? '',
      itrQty: Number(body.itrQty ?? 0),
      totalQty: Number(body.totalQty ?? 0),
      toNumber: body.toNumber ?? '',
      iReapToDocNumber: body.iReapToDocNumber ?? '',
      toStatusCancel: body.toStatusCancel ?? '',
      tOutDate: body.tOutDate ?? '',
      tOutQty: Number(body.tOutQty ?? 0),
      tInNumber: body.tInNumber ?? '',
      iReapTInDocNumber: body.iReapTInDocNumber ?? '',
      tInStatusCancel: body.tInStatusCancel ?? '',
      tInDate: body.tInDate ?? '',
      tInQty: Number(body.tInQty ?? 0),
      status: normalizeStatus(body.status ?? 'Open'),
      remarks: body.remarks ?? '',
      toRemarks: body.toRemarks ?? '',
      creationTimeInclSecs: body.creationTimeInclSecs ?? '',
      updateFullTime: body.updateFullTime ?? '',
      cancelationDate: body.cancelationDate ?? '',
      creationDate: body.creationDate ?? '',
      dateOfReporting: body.dateOfReporting ?? '',
      documentDate: body.documentDate ?? '',
      updatedAt: now,
    };

    appState.itrRecords = [newRec, ...appState.itrRecords].map((rec, idx) => ({
      ...rec,
      rowNo: idx + 1,
    }));
    appState.itrRecords = syncItrOnly(appState);
    const patch: Partial<AppStatePayload> = { itrRecords: appState.itrRecords };
    schedulePersistState();
    broadcastStatePatch('ITR baru ditambahkan', patch, getSourceClientId(req));
    sendJson(req, res, { record: newRec, patch, revision: stateRevision }, 201);
  });

  app.patch('/api/itr/:id', (req: Request, res: Response) => {
    const { id } = req.params;
    const bodyPatch = req.body as Partial<ITRRecord>;
    const idx = appState.itrRecords.findIndex((r) => r.id === id);
    if (idx === -1) {
      res.status(404).json({ error: 'Dokumen ITR tidak ditemukan.' });
      return;
    }

    const existing = appState.itrRecords[idx];
    const draftUpdated: ITRRecord = {
      ...existing,
      ...bodyPatch,
      status: bodyPatch.status !== undefined ? normalizeStatus(bodyPatch.status) : existing.status,
      itrQty: bodyPatch.itrQty !== undefined ? Number(bodyPatch.itrQty) : existing.itrQty,
      totalQty: bodyPatch.totalQty !== undefined ? Number(bodyPatch.totalQty) : existing.totalQty,
      tOutQty: bodyPatch.tOutQty !== undefined ? Number(bodyPatch.tOutQty) : existing.tOutQty,
      tInQty: bodyPatch.tInQty !== undefined ? Number(bodyPatch.tInQty) : existing.tInQty,
      updatedAt: new Date().toISOString(),
    };
    const updated = syncDeliveryBrandAfterBrandEdit(
      existing,
      draftUpdated,
      bodyPatch.brand !== undefined,
      bodyPatch.deliveryBrand !== undefined
    );

    const nextRows = appState.itrRecords.slice();
    nextRows[idx] = updated;
    appState.itrRecords = nextRows;

    if (bodyPatch.fromWarehouse !== undefined || bodyPatch.toWarehouse !== undefined) {
      appState.itrRecords = syncStoresToItr(appState.itrRecords, appState.stores).updatedRecords;
    }
    if (bodyPatch.toNumber !== undefined) {
      appState.itrRecords = syncItrReportToItr(
        appState.itrRecords,
        appState.itrReportRecords
      ).updatedRecords;
    }

    const patch: Partial<AppStatePayload> = { itrRecords: appState.itrRecords };
    schedulePersistState();
    broadcastStatePatch('Sel ITR diperbarui', patch, getSourceClientId(req));
    sendJson(req, res, { record: appState.itrRecords[idx], patch, revision: stateRevision });
  });

  app.post('/api/itr/bulk-cells', (req: Request, res: Response) => {
    const { updates } = req.body as {
      updates?: Array<{ rowId: string; colKey: keyof ITRRecord; value: string }>;
    };
    if (!Array.isArray(updates) || updates.length === 0) {
      res.status(400).json({ error: 'Daftar pembaruan sel kosong.' });
      return;
    }

    const updatesByRow = new Map<string, Array<{ colKey: keyof ITRRecord; value: string }>>();
    let touchedWh = false;
    let touchedTo = false;
    for (const u of updates) {
      let list = updatesByRow.get(u.rowId);
      if (!list) {
        list = [];
        updatesByRow.set(u.rowId, list);
      }
      list.push({ colKey: u.colKey, value: u.value });
      if (u.colKey === 'fromWarehouse' || u.colKey === 'toWarehouse') touchedWh = true;
      if (u.colKey === 'toNumber') touchedTo = true;
    }

    const now = new Date().toISOString();
    appState.itrRecords = appState.itrRecords.map((r) => {
      const rowUpdates = updatesByRow.get(r.id);
      if (!rowUpdates) return r;
      const target: ITRRecord = { ...r, updatedAt: now };
      let touchedBrand = false;
      let touchedDeliveryBrand = false;
      for (const u of rowUpdates) {
        if (u.colKey === 'brand') touchedBrand = true;
        if (u.colKey === 'deliveryBrand') touchedDeliveryBrand = true;
        if (
          u.colKey === 'itrQty' ||
          u.colKey === 'totalQty' ||
          u.colKey === 'tOutQty' ||
          u.colKey === 'tInQty'
        ) {
          target[u.colKey] = parseDecimal(u.value);
        } else if (u.colKey === 'status') {
          target.status = normalizeStatus(u.value);
        } else if (u.colKey !== 'id' && u.colKey !== 'rowNo' && u.colKey !== 'updatedAt') {
          (target as unknown as Record<string, unknown>)[u.colKey] = u.value;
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

    const patch: Partial<AppStatePayload> = { itrRecords: appState.itrRecords };
    schedulePersistState();
    broadcastStatePatch(`${updates.length} sel ITR diperbarui`, patch, getSourceClientId(req));
    sendJson(req, res, { patch, revision: stateRevision });
  });

  app.post('/api/itr/bulk-delete', (req: Request, res: Response) => {
    const { ids } = req.body as { ids?: string[] };
    if (!Array.isArray(ids) || ids.length === 0) {
      res.status(400).json({ error: 'Tidak ada baris yang dipilih.' });
      return;
    }
    const idSet = new Set(ids);
    appState.itrRecords = appState.itrRecords
      .filter((r) => !idSet.has(r.id))
      .map((r, idx) => (r.rowNo === idx + 1 ? r : { ...r, rowNo: idx + 1 }));
    const patch: Partial<AppStatePayload> = { itrRecords: appState.itrRecords };
    schedulePersistState();
    broadcastStatePatch(`${ids.length} baris ITR dihapus`, patch, getSourceClientId(req));
    sendJson(req, res, { patch, revision: stateRevision });
  });

  app.post('/api/itr/import', (req: Request, res: Response) => {
    const body = req.body as CompactImportBody<Omit<ITRRecord, 'id'>>;
    const mode = body?.mode === 'replace' ? 'replace' : 'append';
    const { rows, preAssigned } = resolveCompactImportRows('itrRecords', body);
    if (!Array.isArray(rows) || rows.length === 0) {
      res.status(400).json({ error: 'Data import kosong.' });
      return;
    }

    const prevLen = appState.itrRecords.length;
    const now = new Date().toISOString();
    const stamp = Date.now().toString(36);
    const baseLen = mode === 'replace' ? 0 : prevLen;
    let withIds: ITRRecord[];
    if (preAssigned) {
      withIds = rows;
    } else {
      withIds = new Array(rows.length);
      for (let idx = 0; idx < rows.length; idx += 1) {
        const r = rows[idx];
        withIds[idx] = {
          ...r,
          id: makeFastBatchId('itr', stamp, idx),
          rowNo: baseLen + idx + 1,
          status: normalizeStatus(r.status ?? ''),
          updatedAt: now,
        };
      }
      let synced = applyDeliveryBrandRule(withIds);
      synced = syncItrListToItr(synced, appState.itrListRecords, appState.stores).updatedRecords;
      synced = syncStoresToItr(synced, appState.stores).updatedRecords;
      synced = syncItrReportToItr(synced, appState.itrReportRecords).updatedRecords;
      withIds = synced;
    }

    appState.itrRecords = mode === 'replace' ? withIds : [...appState.itrRecords, ...withIds];

    const patch: Partial<AppStatePayload> = { itrRecords: appState.itrRecords };
    schedulePersistState();
    broadcastStatePatch(`${withIds.length} baris ITR diimpor`, patch, getSourceClientId(req));
    const responsePatch = buildImportResponsePatch('itrRecords', patch, body, prevLen, preAssigned);
    sendJson(req, res, { importedCount: withIds.length, patch: responsePatch, revision: stateRevision });
  });

  app.post('/api/itr/sync-to', (req: Request, res: Response) => {
    const { updatedRecords, syncedCount } = syncItrReportToItr(
      appState.itrRecords,
      appState.itrReportRecords
    );
    appState.itrRecords = updatedRecords;
    const patch: Partial<AppStatePayload> = { itrRecords: appState.itrRecords };
    if (syncedCount > 0) schedulePersistState();
    broadcastStatePatch(
      syncedCount > 0
        ? `Sinkronisasi 1-arah dari Report: ${syncedCount} baris ITR diperbarui`
        : 'Semua TO Number di ITR sudah selaras dengan Report',
      patch,
      getSourceClientId(req)
    );
    sendJson(req, res, { syncedCount, patch, revision: stateRevision });
  });

  app.post('/api/itr/reset', (req: Request, res: Response) => {
    const { action } = req.body as { action?: 'empty' | 'restore' };
    if (action === 'restore') {
      appState.itrRecords = structuredClone(SEED_ITR_RECORDS);
      appState.itrRecords = syncItrOnly(appState);
      const patch: Partial<AppStatePayload> = { itrRecords: appState.itrRecords };
      schedulePersistState();
      broadcastStatePatch('Data contoh ITR dipulihkan', patch, getSourceClientId(req));
      sendJson(req, res, { patch, revision: stateRevision });
      return;
    }
    appState.itrRecords = [];
    const patch: Partial<AppStatePayload> = { itrRecords: appState.itrRecords };
    schedulePersistState();
    broadcastStatePatch('Tabel ITR dikosongkan', patch, getSourceClientId(req));
    sendJson(req, res, { patch, revision: stateRevision });
  });

  // ==========================================================================
  // 1b. ITR GPS (/api/itr-gps/*) — linked 1-way to ITR-TOut-TIn Report GPS
  // ==========================================================================
  app.post('/api/itr-gps', (req: Request, res: Response) => {
    const body = req.body as Partial<ITRRecord>;
    if (!body.itrNumber || !body.itrNumber.trim()) {
      res.status(400).json({ error: 'ITR Number wajib diisi.' });
      return;
    }

    const now = new Date().toISOString();
    const today = todayIsoDate();

    const newRec: ITRRecord = {
      id: `itr-gps-${crypto.randomUUID().slice(0, 8)}`,
      rowNo: 1,
      prepare: body.prepare ?? 'DRAFT',
      filter: body.filter ?? '',
      storeName: body.storeName ?? '',
      dateCopy: body.dateCopy ?? today,
      datePicking: body.datePicking ?? '',
      postingDate: body.postingDate ?? today,
      dateOfUpdate: body.dateOfUpdate ?? today,
      dueDate: body.dueDate ?? '',
      generationTime: body.generationTime ?? new Date().toTimeString().slice(0, 5),
      brand: body.brand ?? '',
      ...EMPTY_DELIVERY_TRACKING_DEFAULTS,
      itrNumber: body.itrNumber.trim(),
      itrDate: body.itrDate ?? today,
      reason: body.reason ?? 'Replenishment',
      fromWarehouse: body.fromWarehouse ?? '',
      toWarehouse: body.toWarehouse || body.storeName || '',
      customerVendorCode: body.customerVendorCode ?? '',
      itrQty: Number(body.itrQty ?? 0),
      totalQty: Number(body.totalQty ?? 0),
      toNumber: body.toNumber ?? '',
      iReapToDocNumber: body.iReapToDocNumber ?? '',
      toStatusCancel: body.toStatusCancel ?? '',
      tOutDate: body.tOutDate ?? '',
      tOutQty: Number(body.tOutQty ?? 0),
      tInNumber: body.tInNumber ?? '',
      iReapTInDocNumber: body.iReapTInDocNumber ?? '',
      tInStatusCancel: body.tInStatusCancel ?? '',
      tInDate: body.tInDate ?? '',
      tInQty: Number(body.tInQty ?? 0),
      status: normalizeStatus(body.status ?? 'Open'),
      remarks: body.remarks ?? '',
      toRemarks: body.toRemarks ?? '',
      creationTimeInclSecs: body.creationTimeInclSecs ?? '',
      updateFullTime: body.updateFullTime ?? '',
      cancelationDate: body.cancelationDate ?? '',
      creationDate: body.creationDate ?? '',
      dateOfReporting: body.dateOfReporting ?? '',
      documentDate: body.documentDate ?? '',
      updatedAt: now,
    };

    appState.itrGpsRecords = [newRec, ...appState.itrGpsRecords].map((rec, idx) => ({
      ...rec,
      rowNo: idx + 1,
    }));
    appState.itrGpsRecords = syncItrGpsOnly(appState);
    const patch: Partial<AppStatePayload> = { itrGpsRecords: appState.itrGpsRecords };
    schedulePersistState();
    broadcastStatePatch('ITR GPS baru ditambahkan', patch, getSourceClientId(req));
    sendJson(req, res, { record: newRec, patch, revision: stateRevision }, 201);
  });

  app.patch('/api/itr-gps/:id', (req: Request, res: Response) => {
    const { id } = req.params;
    const bodyPatch = req.body as Partial<ITRRecord>;
    const idx = appState.itrGpsRecords.findIndex((r) => r.id === id);
    if (idx === -1) {
      res.status(404).json({ error: 'Dokumen ITR GPS tidak ditemukan.' });
      return;
    }

    const existing = appState.itrGpsRecords[idx];
    const draftUpdated: ITRRecord = {
      ...existing,
      ...bodyPatch,
      status: bodyPatch.status !== undefined ? normalizeStatus(bodyPatch.status) : existing.status,
      itrQty: bodyPatch.itrQty !== undefined ? Number(bodyPatch.itrQty) : existing.itrQty,
      totalQty: bodyPatch.totalQty !== undefined ? Number(bodyPatch.totalQty) : existing.totalQty,
      tOutQty: bodyPatch.tOutQty !== undefined ? Number(bodyPatch.tOutQty) : existing.tOutQty,
      tInQty: bodyPatch.tInQty !== undefined ? Number(bodyPatch.tInQty) : existing.tInQty,
      updatedAt: new Date().toISOString(),
    };
    const updated = syncDeliveryBrandAfterBrandEdit(
      existing,
      draftUpdated,
      bodyPatch.brand !== undefined,
      bodyPatch.deliveryBrand !== undefined
    );

    const nextRows = appState.itrGpsRecords.slice();
    nextRows[idx] = updated;
    appState.itrGpsRecords = nextRows;

    if (bodyPatch.itrNumber !== undefined) {
      appState.itrGpsRecords = syncItrListToItr(
        appState.itrGpsRecords,
        appState.itrListRecords,
        appState.stores
      ).updatedRecords;
    }
    if (bodyPatch.fromWarehouse !== undefined || bodyPatch.toWarehouse !== undefined) {
      appState.itrGpsRecords = syncStoresToItr(
        appState.itrGpsRecords,
        appState.stores
      ).updatedRecords;
    }
    if (bodyPatch.toNumber !== undefined) {
      appState.itrGpsRecords = syncItrReportToItr(
        appState.itrGpsRecords,
        appState.itrReportGpsRecords
      ).updatedRecords;
    }

    const patch: Partial<AppStatePayload> = { itrGpsRecords: appState.itrGpsRecords };
    schedulePersistState();
    broadcastStatePatch('Sel ITR GPS diperbarui', patch, getSourceClientId(req));
    sendJson(req, res, { record: appState.itrGpsRecords[idx], patch, revision: stateRevision });
  });

  app.post('/api/itr-gps/bulk-cells', (req: Request, res: Response) => {
    const { updates } = req.body as {
      updates?: Array<{ rowId: string; colKey: keyof ITRRecord; value: string }>;
    };
    if (!Array.isArray(updates) || updates.length === 0) {
      res.status(400).json({ error: 'Daftar pembaruan sel kosong.' });
      return;
    }

    const updatesByRow = new Map<string, Array<{ colKey: keyof ITRRecord; value: string }>>();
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
      if (u.colKey === 'fromWarehouse' || u.colKey === 'toWarehouse') touchedWh = true;
      if (u.colKey === 'toNumber') touchedTo = true;
      if (u.colKey === 'itrNumber') touchedItr = true;
    }

    const now = new Date().toISOString();
    appState.itrGpsRecords = appState.itrGpsRecords.map((r) => {
      const rowUpdates = updatesByRow.get(r.id);
      if (!rowUpdates) return r;
      const target: ITRRecord = { ...r, updatedAt: now };
      let touchedBrand = false;
      let touchedDeliveryBrand = false;
      for (const u of rowUpdates) {
        if (u.colKey === 'brand') touchedBrand = true;
        if (u.colKey === 'deliveryBrand') touchedDeliveryBrand = true;
        if (
          u.colKey === 'itrQty' ||
          u.colKey === 'totalQty' ||
          u.colKey === 'tOutQty' ||
          u.colKey === 'tInQty'
        ) {
          target[u.colKey] = parseDecimal(u.value);
        } else if (u.colKey === 'status') {
          target.status = normalizeStatus(u.value);
        } else if (u.colKey !== 'id' && u.colKey !== 'rowNo' && u.colKey !== 'updatedAt') {
          (target as unknown as Record<string, unknown>)[u.colKey] = u.value;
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

    const patch: Partial<AppStatePayload> = { itrGpsRecords: appState.itrGpsRecords };
    schedulePersistState();
    broadcastStatePatch(`${updates.length} sel ITR GPS diperbarui`, patch, getSourceClientId(req));
    sendJson(req, res, { patch, revision: stateRevision });
  });

  app.post('/api/itr-gps/bulk-delete', (req: Request, res: Response) => {
    const { ids } = req.body as { ids?: string[] };
    if (!Array.isArray(ids) || ids.length === 0) {
      res.status(400).json({ error: 'Tidak ada baris yang dipilih.' });
      return;
    }
    const idSet = new Set(ids);
    appState.itrGpsRecords = appState.itrGpsRecords
      .filter((r) => !idSet.has(r.id))
      .map((r, idx) => (r.rowNo === idx + 1 ? r : { ...r, rowNo: idx + 1 }));
    const patch: Partial<AppStatePayload> = { itrGpsRecords: appState.itrGpsRecords };
    schedulePersistState();
    broadcastStatePatch(`${ids.length} baris ITR GPS dihapus`, patch, getSourceClientId(req));
    sendJson(req, res, { patch, revision: stateRevision });
  });

  app.post('/api/itr-gps/import', (req: Request, res: Response) => {
    const body = req.body as CompactImportBody<Omit<ITRRecord, 'id'>>;
    const mode = body?.mode === 'replace' ? 'replace' : 'append';
    const { rows, preAssigned } = resolveCompactImportRows('itrGpsRecords', body);
    if (!Array.isArray(rows) || rows.length === 0) {
      res.status(400).json({ error: 'Data import kosong.' });
      return;
    }

    const prevLen = appState.itrGpsRecords.length;
    const now = new Date().toISOString();
    const stamp = Date.now().toString(36);
    const baseLen = mode === 'replace' ? 0 : prevLen;
    let withIds: ITRRecord[];
    if (preAssigned) {
      withIds = rows;
    } else {
      withIds = new Array(rows.length);
      for (let idx = 0; idx < rows.length; idx += 1) {
        const r = rows[idx];
        withIds[idx] = {
          ...r,
          id: makeFastBatchId('itrgps', stamp, idx),
          rowNo: baseLen + idx + 1,
          status: normalizeStatus(r.status ?? ''),
          updatedAt: now,
        };
      }
      let synced = applyDeliveryBrandRule(withIds);
      synced = syncItrListToItr(synced, appState.itrListRecords, appState.stores).updatedRecords;
      synced = syncStoresToItr(synced, appState.stores).updatedRecords;
      synced = syncItrReportToItr(synced, appState.itrReportGpsRecords).updatedRecords;
      withIds = synced;
    }

    appState.itrGpsRecords = mode === 'replace' ? withIds : [...appState.itrGpsRecords, ...withIds];

    const patch: Partial<AppStatePayload> = { itrGpsRecords: appState.itrGpsRecords };
    schedulePersistState();
    broadcastStatePatch(`${withIds.length} baris ITR GPS diimpor`, patch, getSourceClientId(req));
    const responsePatch = buildImportResponsePatch('itrGpsRecords', patch, body, prevLen, preAssigned);
    sendJson(req, res, { importedCount: withIds.length, patch: responsePatch, revision: stateRevision });
  });

  app.post('/api/itr-gps/sync-to', (req: Request, res: Response) => {
    const { updatedRecords, syncedCount } = syncItrReportToItr(
      appState.itrGpsRecords,
      appState.itrReportGpsRecords
    );
    appState.itrGpsRecords = updatedRecords;
    const patch: Partial<AppStatePayload> = { itrGpsRecords: appState.itrGpsRecords };
    if (syncedCount > 0) schedulePersistState();
    broadcastStatePatch(
      syncedCount > 0
        ? `Sinkronisasi 1-arah dari Report GPS: ${syncedCount} baris ITR GPS diperbarui`
        : 'Semua TO Number di ITR GPS sudah selaras dengan Report GPS',
      patch,
      getSourceClientId(req)
    );
    sendJson(req, res, { syncedCount, patch, revision: stateRevision });
  });

  app.post('/api/itr-gps/reset', (req: Request, res: Response) => {
    const { action } = req.body as { action?: 'empty' | 'restore' };
    if (action === 'restore') {
      appState.itrGpsRecords = structuredClone(SEED_ITR_GPS_RECORDS);
      appState.itrGpsRecords = syncItrGpsOnly(appState);
      const patch: Partial<AppStatePayload> = { itrGpsRecords: appState.itrGpsRecords };
      schedulePersistState();
      broadcastStatePatch('Data contoh ITR GPS dipulihkan', patch, getSourceClientId(req));
      sendJson(req, res, { patch, revision: stateRevision });
      return;
    }
    appState.itrGpsRecords = [];
    const patch: Partial<AppStatePayload> = { itrGpsRecords: appState.itrGpsRecords };
    schedulePersistState();
    broadcastStatePatch('Tabel ITR GPS dikosongkan', patch, getSourceClientId(req));
    sendJson(req, res, { patch, revision: stateRevision });
  });

  // ==========================================================================
  // 2. ITR - TOut - TIn Report (/api/itr-reports/*)
  // ==========================================================================
  app.patch('/api/itr-reports/:id', (req: Request, res: Response) => {
    const { id } = req.params;
    const bodyPatch = req.body as Partial<ITRReportRecord>;
    const idx = appState.itrReportRecords.findIndex((r) => r.id === id);
    if (idx === -1) {
      res.status(404).json({ error: 'Baris Report tidak ditemukan.' });
      return;
    }
    const existing = appState.itrReportRecords[idx];
    const updated: ITRReportRecord = {
      ...existing,
      ...bodyPatch,
      itrStatus:
        bodyPatch.itrStatus !== undefined ? normalizeStatus(bodyPatch.itrStatus) : existing.itrStatus,
      itrQty: bodyPatch.itrQty !== undefined ? Number(bodyPatch.itrQty) : existing.itrQty,
      toQty: bodyPatch.toQty !== undefined ? Number(bodyPatch.toQty) : existing.toQty,
      tInQty: bodyPatch.tInQty !== undefined ? Number(bodyPatch.tInQty) : existing.tInQty,
      updatedAt: new Date().toISOString(),
    };
    const nextReports = appState.itrReportRecords.slice();
    nextReports[idx] = updated;
    appState.itrReportRecords = nextReports;

    const syncRes = syncItrReportToItr(appState.itrRecords, appState.itrReportRecords);
    const patch: Partial<AppStatePayload> = { itrReportRecords: appState.itrReportRecords };
    if (syncRes.syncedCount > 0) {
      appState.itrRecords = syncRes.updatedRecords;
      patch.itrRecords = appState.itrRecords;
    }

    schedulePersistState();
    broadcastStatePatch('ITR - TOut - TIn Report YUNA diperbarui', patch, getSourceClientId(req));
    sendJson(req, res, { record: updated, patch, revision: stateRevision });
  });

  app.post('/api/itr-reports/bulk-cells', (req: Request, res: Response) => {
    const { updates } = req.body as {
      updates?: Array<{ rowId: string; colKey: keyof ITRReportRecord; value: string }>;
    };
    if (!Array.isArray(updates) || updates.length === 0) {
      res.status(400).json({ error: 'Daftar pembaruan sel kosong.' });
      return;
    }

    const updatesByRow = new Map<string, Array<{ colKey: keyof ITRReportRecord; value: string }>>();
    for (const u of updates) {
      let list = updatesByRow.get(u.rowId);
      if (!list) {
        list = [];
        updatesByRow.set(u.rowId, list);
      }
      list.push({ colKey: u.colKey, value: u.value });
    }

    const now = new Date().toISOString();
    appState.itrReportRecords = appState.itrReportRecords.map((r) => {
      const rowUpdates = updatesByRow.get(r.id);
      if (!rowUpdates) return r;
      const target: ITRReportRecord = { ...r, updatedAt: now };
      for (const u of rowUpdates) {
        if (u.colKey === 'itrQty' || u.colKey === 'toQty' || u.colKey === 'tInQty') {
          target[u.colKey] = parseDecimal(u.value);
        } else if (u.colKey === 'itrStatus') {
          target.itrStatus = normalizeStatus(u.value);
        } else if (u.colKey !== 'id' && u.colKey !== 'rowNo' && u.colKey !== 'updatedAt') {
          (target as unknown as Record<string, unknown>)[u.colKey] = u.value;
        }
      }
      return target;
    });

    const syncRes = syncItrReportToItr(appState.itrRecords, appState.itrReportRecords);
    const patch: Partial<AppStatePayload> = { itrReportRecords: appState.itrReportRecords };
    if (syncRes.syncedCount > 0) {
      appState.itrRecords = syncRes.updatedRecords;
      patch.itrRecords = appState.itrRecords;
    }

    schedulePersistState();
    broadcastStatePatch(`${updates.length} sel Report diperbarui`, patch, getSourceClientId(req));
    sendJson(req, res, { patch, revision: stateRevision });
  });

  app.post('/api/itr-reports/bulk-delete', (req: Request, res: Response) => {
    const { ids } = req.body as { ids?: string[] };
    if (!Array.isArray(ids) || ids.length === 0) {
      res.status(400).json({ error: 'Tidak ada baris dipilih.' });
      return;
    }
    const idSet = new Set(ids);
    appState.itrReportRecords = appState.itrReportRecords
      .filter((r) => !idSet.has(r.id))
      .map((r, idx) => (r.rowNo === idx + 1 ? r : { ...r, rowNo: idx + 1 }));
    const patch: Partial<AppStatePayload> = { itrReportRecords: appState.itrReportRecords };
    schedulePersistState();
    broadcastStatePatch(`${ids.length} baris Report dihapus`, patch, getSourceClientId(req));
    sendJson(req, res, { patch, revision: stateRevision });
  });

  app.post('/api/itr-reports/import', (req: Request, res: Response) => {
    const body = req.body as CompactImportBody<Omit<ITRReportRecord, 'id'>>;
    const mode = body?.mode === 'replace' ? 'replace' : 'append';
    const { rows, preAssigned } = resolveCompactImportRows('itrReportRecords', body);
    if (!Array.isArray(rows) || rows.length === 0) {
      res.status(400).json({ error: 'Data import kosong.' });
      return;
    }
    const prevLen = appState.itrReportRecords.length;
    const now = new Date().toISOString();
    const stamp = Date.now().toString(36);
    const baseLen = mode === 'replace' ? 0 : prevLen;
    let withIds: ITRReportRecord[];
    if (preAssigned) {
      withIds = rows;
    } else {
      withIds = new Array(rows.length);
      for (let idx = 0; idx < rows.length; idx += 1) {
        const r = rows[idx];
        withIds[idx] = {
          ...r,
          id: makeFastBatchId('rep', stamp, idx),
          rowNo: baseLen + idx + 1,
          itrStatus: normalizeStatus(r.itrStatus ?? ''),
          updatedAt: now,
        };
      }
    }
    appState.itrReportRecords =
      mode === 'replace' ? withIds : [...appState.itrReportRecords, ...withIds];

    const syncRes = syncItrReportToItr(appState.itrRecords, appState.itrReportRecords);
    const patch: Partial<AppStatePayload> = { itrReportRecords: appState.itrReportRecords };
    if (syncRes.syncedCount > 0) {
      appState.itrRecords = syncRes.updatedRecords;
      patch.itrRecords = appState.itrRecords;
    }
    schedulePersistState();
    broadcastStatePatch(`${withIds.length} baris Report diimpor`, patch, getSourceClientId(req));
    const responsePatch = buildImportResponsePatch('itrReportRecords', patch, body, prevLen, preAssigned);
    sendJson(req, res, { importedCount: withIds.length, patch: responsePatch, revision: stateRevision });
  });

  app.post('/api/itr-reports/reset', (req: Request, res: Response) => {
    const { action } = req.body as { action?: 'empty' | 'restore' };
    if (action === 'restore') {
      appState.itrReportRecords = structuredClone(SEED_ITR_REPORT_RECORDS);
      const patch: Partial<AppStatePayload> = { itrReportRecords: appState.itrReportRecords };
      schedulePersistState();
      broadcastStatePatch(
        'Data contoh ITR - TOut - TIn Report YUNA dipulihkan',
        patch,
        getSourceClientId(req)
      );
      sendJson(req, res, { patch, revision: stateRevision });
      return;
    }
    appState.itrReportRecords = [];
    const patch: Partial<AppStatePayload> = { itrReportRecords: appState.itrReportRecords };
    schedulePersistState();
    broadcastStatePatch(
      'Tabel ITR - TOut - TIn Report YUNA dikosongkan',
      patch,
      getSourceClientId(req)
    );
    sendJson(req, res, { patch, revision: stateRevision });
  });

  // ==========================================================================
  // 2b. ITR-TOut-TIn Report GPS (/api/itr-reports-gps/*) — independent GPS report
  // ==========================================================================
  app.patch('/api/itr-reports-gps/:id', (req: Request, res: Response) => {
    const { id } = req.params;
    const bodyPatch = req.body as Partial<ITRReportRecord>;
    const idx = appState.itrReportGpsRecords.findIndex((r) => r.id === id);
    if (idx === -1) {
      res.status(404).json({ error: 'Baris Report GPS tidak ditemukan.' });
      return;
    }
    const existing = appState.itrReportGpsRecords[idx];
    const updated: ITRReportRecord = {
      ...existing,
      ...bodyPatch,
      itrStatus:
        bodyPatch.itrStatus !== undefined ? normalizeStatus(bodyPatch.itrStatus) : existing.itrStatus,
      itrQty: bodyPatch.itrQty !== undefined ? Number(bodyPatch.itrQty) : existing.itrQty,
      toQty: bodyPatch.toQty !== undefined ? Number(bodyPatch.toQty) : existing.toQty,
      tInQty: bodyPatch.tInQty !== undefined ? Number(bodyPatch.tInQty) : existing.tInQty,
      updatedAt: new Date().toISOString(),
    };
    const nextReports = appState.itrReportGpsRecords.slice();
    nextReports[idx] = updated;
    appState.itrReportGpsRecords = nextReports;

    const syncRes = syncItrReportToItr(appState.itrGpsRecords, appState.itrReportGpsRecords);
    const patch: Partial<AppStatePayload> = {
      itrReportGpsRecords: appState.itrReportGpsRecords,
    };
    if (syncRes.syncedCount > 0) {
      appState.itrGpsRecords = syncRes.updatedRecords;
      patch.itrGpsRecords = appState.itrGpsRecords;
    }
    schedulePersistState();
    broadcastStatePatch('ITR - TOut - TIn Report GPS diperbarui', patch, getSourceClientId(req));
    sendJson(req, res, { record: updated, patch, revision: stateRevision });
  });

  app.post('/api/itr-reports-gps/bulk-cells', (req: Request, res: Response) => {
    const { updates } = req.body as {
      updates?: Array<{ rowId: string; colKey: keyof ITRReportRecord; value: string }>;
    };
    if (!Array.isArray(updates) || updates.length === 0) {
      res.status(400).json({ error: 'Daftar pembaruan sel kosong.' });
      return;
    }

    const updatesByRow = new Map<string, Array<{ colKey: keyof ITRReportRecord; value: string }>>();
    for (const u of updates) {
      let list = updatesByRow.get(u.rowId);
      if (!list) {
        list = [];
        updatesByRow.set(u.rowId, list);
      }
      list.push({ colKey: u.colKey, value: u.value });
    }

    const now = new Date().toISOString();
    appState.itrReportGpsRecords = appState.itrReportGpsRecords.map((r) => {
      const rowUpdates = updatesByRow.get(r.id);
      if (!rowUpdates) return r;
      const target: ITRReportRecord = { ...r, updatedAt: now };
      for (const u of rowUpdates) {
        if (u.colKey === 'itrQty' || u.colKey === 'toQty' || u.colKey === 'tInQty') {
          target[u.colKey] = parseDecimal(u.value);
        } else if (u.colKey === 'itrStatus') {
          target.itrStatus = normalizeStatus(u.value);
        } else if (u.colKey !== 'id' && u.colKey !== 'rowNo' && u.colKey !== 'updatedAt') {
          (target as unknown as Record<string, unknown>)[u.colKey] = u.value;
        }
      }
      return target;
    });

    const syncRes = syncItrReportToItr(appState.itrGpsRecords, appState.itrReportGpsRecords);
    const patch: Partial<AppStatePayload> = {
      itrReportGpsRecords: appState.itrReportGpsRecords,
    };
    if (syncRes.syncedCount > 0) {
      appState.itrGpsRecords = syncRes.updatedRecords;
      patch.itrGpsRecords = appState.itrGpsRecords;
    }
    schedulePersistState();
    broadcastStatePatch(`${updates.length} sel Report GPS diperbarui`, patch, getSourceClientId(req));
    sendJson(req, res, { patch, revision: stateRevision });
  });

  app.post('/api/itr-reports-gps/bulk-delete', (req: Request, res: Response) => {
    const { ids } = req.body as { ids?: string[] };
    if (!Array.isArray(ids) || ids.length === 0) {
      res.status(400).json({ error: 'Tidak ada baris dipilih.' });
      return;
    }
    const idSet = new Set(ids);
    appState.itrReportGpsRecords = appState.itrReportGpsRecords
      .filter((r) => !idSet.has(r.id))
      .map((r, idx) => (r.rowNo === idx + 1 ? r : { ...r, rowNo: idx + 1 }));
    const patch: Partial<AppStatePayload> = {
      itrReportGpsRecords: appState.itrReportGpsRecords,
    };
    schedulePersistState();
    broadcastStatePatch(`${ids.length} baris Report GPS dihapus`, patch, getSourceClientId(req));
    sendJson(req, res, { patch, revision: stateRevision });
  });

  app.post('/api/itr-reports-gps/import', (req: Request, res: Response) => {
    const body = req.body as CompactImportBody<Omit<ITRReportRecord, 'id'>>;
    const mode = body?.mode === 'replace' ? 'replace' : 'append';
    const { rows, preAssigned } = resolveCompactImportRows('itrReportGpsRecords', body);
    if (!Array.isArray(rows) || rows.length === 0) {
      res.status(400).json({ error: 'Data import kosong.' });
      return;
    }
    const prevLen = appState.itrReportGpsRecords.length;
    const now = new Date().toISOString();
    const stamp = Date.now().toString(36);
    const baseLen = mode === 'replace' ? 0 : prevLen;
    let withIds: ITRReportRecord[];
    if (preAssigned) {
      withIds = rows;
    } else {
      withIds = new Array(rows.length);
      for (let idx = 0; idx < rows.length; idx += 1) {
        const r = rows[idx];
        withIds[idx] = {
          ...r,
          id: makeFastBatchId('repgps', stamp, idx),
          rowNo: baseLen + idx + 1,
          itrStatus: normalizeStatus(r.itrStatus ?? ''),
          updatedAt: now,
        };
      }
    }
    appState.itrReportGpsRecords =
      mode === 'replace' ? withIds : [...appState.itrReportGpsRecords, ...withIds];

    const syncRes = syncItrReportToItr(appState.itrGpsRecords, appState.itrReportGpsRecords);
    const patch: Partial<AppStatePayload> = {
      itrReportGpsRecords: appState.itrReportGpsRecords,
    };
    if (syncRes.syncedCount > 0) {
      appState.itrGpsRecords = syncRes.updatedRecords;
      patch.itrGpsRecords = appState.itrGpsRecords;
    }
    schedulePersistState();
    broadcastStatePatch(`${withIds.length} baris Report GPS diimpor`, patch, getSourceClientId(req));
    const responsePatch = buildImportResponsePatch('itrReportGpsRecords', patch, body, prevLen, preAssigned);
    sendJson(req, res, { importedCount: withIds.length, patch: responsePatch, revision: stateRevision });
  });

  app.post('/api/itr-reports-gps/reset', (req: Request, res: Response) => {
    const { action } = req.body as { action?: 'empty' | 'restore' };
    if (action === 'restore') {
      appState.itrReportGpsRecords = structuredClone(SEED_ITR_REPORT_GPS_RECORDS);
      const syncRes = syncItrReportToItr(appState.itrGpsRecords, appState.itrReportGpsRecords);
      const patch: Partial<AppStatePayload> = {
        itrReportGpsRecords: appState.itrReportGpsRecords,
      };
      if (syncRes.syncedCount > 0) {
        appState.itrGpsRecords = syncRes.updatedRecords;
        patch.itrGpsRecords = appState.itrGpsRecords;
      }
      schedulePersistState();
      broadcastStatePatch(
        'Data contoh ITR - TOut - TIn Report GPS dipulihkan',
        patch,
        getSourceClientId(req)
      );
      sendJson(req, res, { patch, revision: stateRevision });
      return;
    }
    appState.itrReportGpsRecords = [];
    const patch: Partial<AppStatePayload> = {
      itrReportGpsRecords: appState.itrReportGpsRecords,
    };
    schedulePersistState();
    broadcastStatePatch(
      'Tabel ITR - TOut - TIn Report GPS dikosongkan',
      patch,
      getSourceClientId(req)
    );
    sendJson(req, res, { patch, revision: stateRevision });
  });

  // ==========================================================================
  // 2c & 2d. SO WHOLESALE YUNA & SO WHOLESALE GPS (/api/so-wholesale-yuna/* & /api/so-wholesale-gps/*)
  // ==========================================================================
  const registerSoWholesaleRoutes = (
    basePath: string,
    stateKey: 'soWholesaleYunaRecords' | 'soWholesaleGpsRecords',
    label: string,
    idPrefix: string,
    seedRecords: SoWholesaleRecord[]
  ) => {
    app.patch(`${basePath}/:id`, (req: Request, res: Response) => {
      const { id } = req.params;
      const bodyPatch = req.body as Partial<SoWholesaleRecord>;
      const list = appState[stateKey];
      const idx = list.findIndex((r) => r.id === id);
      if (idx === -1) {
        res.status(404).json({ error: `Baris ${label} tidak ditemukan.` });
        return;
      }
      const existing = list[idx];
      const updated: SoWholesaleRecord = {
        ...existing,
        ...bodyPatch,
        soStatus:
          bodyPatch.soStatus !== undefined ? normalizeStatus(bodyPatch.soStatus) : existing.soStatus,
        doStatus:
          bodyPatch.doStatus !== undefined ? normalizeStatus(bodyPatch.doStatus) : existing.doStatus,
        soQty: bodyPatch.soQty !== undefined ? Number(bodyPatch.soQty) : existing.soQty,
        doQty: bodyPatch.doQty !== undefined ? Number(bodyPatch.doQty) : existing.doQty,
        updatedAt: new Date().toISOString(),
      };
      const nextRows = list.slice();
      nextRows[idx] = updated;
      appState[stateKey] = nextRows;

      const patch: Partial<AppStatePayload> = { [stateKey]: nextRows };
      if (stateKey === 'soWholesaleYunaRecords') {
        const syncRes = syncSoWholesaleToPoReport(appState.soReportRecords, nextRows, {
          matchBySoNumberOnly: true,
        });
        if (syncRes.syncedCount > 0) {
          appState.soReportRecords = applyDeliveryBrandRule(
            applyPoGpsFilterRule(syncRes.updatedRecords)
          );
          patch.soReportRecords = appState.soReportRecords;
        }
      } else if (stateKey === 'soWholesaleGpsRecords') {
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

    app.post(`${basePath}/bulk-cells`, (req: Request, res: Response) => {
      const { updates } = req.body as {
        updates?: Array<{ rowId: string; colKey: keyof SoWholesaleRecord; value: string }>;
      };
      if (!Array.isArray(updates) || updates.length === 0) {
        res.status(400).json({ error: 'Daftar pembaruan sel kosong.' });
        return;
      }

      const updatesByRow = new Map<
        string,
        Array<{ colKey: keyof SoWholesaleRecord; value: string }>
      >();
      for (const u of updates) {
        let bucket = updatesByRow.get(u.rowId);
        if (!bucket) {
          bucket = [];
          updatesByRow.set(u.rowId, bucket);
        }
        bucket.push({ colKey: u.colKey, value: u.value });
      }

      const now = new Date().toISOString();
      const nextRows = appState[stateKey].map((r) => {
        const rowUpdates = updatesByRow.get(r.id);
        if (!rowUpdates) return r;
        const target: SoWholesaleRecord = { ...r, updatedAt: now };
        for (const u of rowUpdates) {
          if (u.colKey === 'soQty' || u.colKey === 'doQty') {
            target[u.colKey] = parseDecimal(u.value);
          } else if (u.colKey === 'soStatus' || u.colKey === 'doStatus') {
            target[u.colKey] = normalizeStatus(u.value);
          } else if (u.colKey !== 'id' && u.colKey !== 'rowNo' && u.colKey !== 'updatedAt') {
            (target as unknown as Record<string, unknown>)[u.colKey] = u.value;
          }
        }
        return target;
      });
      appState[stateKey] = nextRows;

      const patch: Partial<AppStatePayload> = { [stateKey]: nextRows };
      if (stateKey === 'soWholesaleYunaRecords') {
        const syncRes = syncSoWholesaleToPoReport(appState.soReportRecords, nextRows, {
          matchBySoNumberOnly: true,
        });
        if (syncRes.syncedCount > 0) {
          appState.soReportRecords = applyDeliveryBrandRule(
            applyPoGpsFilterRule(syncRes.updatedRecords)
          );
          patch.soReportRecords = appState.soReportRecords;
        }
      } else if (stateKey === 'soWholesaleGpsRecords') {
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

    app.post(`${basePath}/bulk-delete`, (req: Request, res: Response) => {
      const { ids } = req.body as { ids?: string[] };
      if (!Array.isArray(ids) || ids.length === 0) {
        res.status(400).json({ error: 'Tidak ada baris dipilih.' });
        return;
      }
      const idSet = new Set(ids);
      const nextRows = appState[stateKey]
        .filter((r) => !idSet.has(r.id))
        .map((r, idx) => (r.rowNo === idx + 1 ? r : { ...r, rowNo: idx + 1 }));
      appState[stateKey] = nextRows;
      const patch: Partial<AppStatePayload> = { [stateKey]: nextRows };
      schedulePersistState();
      broadcastStatePatch(`${ids.length} baris ${label} dihapus`, patch, getSourceClientId(req));
      sendJson(req, res, { patch, revision: stateRevision });
    });

    app.post(`${basePath}/import`, (req: Request, res: Response) => {
      const body = req.body as CompactImportBody<Omit<SoWholesaleRecord, 'id'>>;
      const mode = body?.mode === 'replace' ? 'replace' : 'append';
      const { rows, preAssigned } = resolveCompactImportRows(stateKey, body);
      if (!Array.isArray(rows) || rows.length === 0) {
        res.status(400).json({ error: 'Data import kosong.' });
        return;
      }
      const prevLen = appState[stateKey].length;
      const now = new Date().toISOString();
      const stamp = Date.now().toString(36);
      const baseLen = mode === 'replace' ? 0 : prevLen;
      let withIds: SoWholesaleRecord[];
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
            soStatus: normalizeStatus(r.soStatus ?? ''),
            doStatus: normalizeStatus(r.doStatus ?? ''),
            updatedAt: now,
          };
        }
      }
      const nextRows = mode === 'replace' ? withIds : [...appState[stateKey], ...withIds];
      appState[stateKey] = nextRows;

      const patch: Partial<AppStatePayload> = { [stateKey]: nextRows };
      if (stateKey === 'soWholesaleYunaRecords') {
        const syncRes = syncSoWholesaleToPoReport(appState.soReportRecords, nextRows, {
          matchBySoNumberOnly: true,
        });
        if (syncRes.syncedCount > 0) {
          appState.soReportRecords = applyDeliveryBrandRule(
            applyPoGpsFilterRule(syncRes.updatedRecords)
          );
          patch.soReportRecords = appState.soReportRecords;
        }
      } else if (stateKey === 'soWholesaleGpsRecords') {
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

    app.post(`${basePath}/reset`, (req: Request, res: Response) => {
      const { action } = req.body as { action?: 'empty' | 'restore' };
      const nextRows = action === 'restore' ? structuredClone(seedRecords) : [];
      appState[stateKey] = nextRows;
      const patch: Partial<AppStatePayload> = { [stateKey]: nextRows };
      if (action === 'restore' && stateKey === 'soWholesaleYunaRecords') {
        const syncRes = syncSoWholesaleToPoReport(appState.soReportRecords, nextRows, {
          matchBySoNumberOnly: true,
        });
        if (syncRes.syncedCount > 0) {
          appState.soReportRecords = applyDeliveryBrandRule(
            applyPoGpsFilterRule(syncRes.updatedRecords)
          );
          patch.soReportRecords = appState.soReportRecords;
        }
      } else if (action === 'restore' && stateKey === 'soWholesaleGpsRecords') {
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
        action === 'restore'
          ? `Data contoh ${label} dipulihkan`
          : `Tabel ${label} dikosongkan`,
        patch,
        getSourceClientId(req)
      );
      sendJson(req, res, { patch, revision: stateRevision });
    });
  };

  registerSoWholesaleRoutes(
    '/api/so-wholesale-yuna',
    'soWholesaleYunaRecords',
    'SO WHOLESALE YUNA',
    'sow-yuna',
    SEED_SO_WHOLESALE_YUNA_RECORDS
  );
  registerSoWholesaleRoutes(
    '/api/so-wholesale-gps',
    'soWholesaleGpsRecords',
    'SO WHOLESALE GPS',
    'sow-gps',
    SEED_SO_WHOLESALE_GPS_RECORDS
  );

  // ==========================================================================
  // 3. SO (/api/po-reports/*) — 50 cols with PO GPS -> Filter & Sync Rules
  // ==========================================================================
  app.patch('/api/po-reports/:id', (req: Request, res: Response) => {
    const { id } = req.params;
    const bodyPatch = req.body as Partial<PoReportRecord>;
    const idx = appState.soReportRecords.findIndex((r) => r.id === id);
    if (idx === -1) {
      res.status(404).json({ error: 'Baris SO tidak ditemukan.' });
      return;
    }
    const existingSo = appState.soReportRecords[idx];
    const draftSo: PoReportRecord = {
      ...existingSo,
      ...bodyPatch,
      updatedAt: new Date().toISOString(),
    };
    const nextRows = appState.soReportRecords.slice();
    nextRows[idx] = syncDeliveryBrandAfterBrandEdit(
      existingSo,
      draftSo,
      bodyPatch.brand !== undefined,
      bodyPatch.deliveryBrand !== undefined
    );
    appState.soReportRecords = nextRows;
    appState.soReportRecords = syncSoOnly(appState);

    const patch: Partial<AppStatePayload> = { soReportRecords: appState.soReportRecords };
    schedulePersistState();
    broadcastStatePatch('Data SO diperbarui', patch, getSourceClientId(req));
    sendJson(req, res, { patch, revision: stateRevision });
  });

  app.post('/api/po-reports/bulk-cells', (req: Request, res: Response) => {
    const { updates } = req.body as {
      updates?: Array<{ rowId: string; colKey: keyof PoReportRecord; value: string }>;
    };
    if (!Array.isArray(updates) || updates.length === 0) {
      res.status(400).json({ error: 'Daftar pembaruan sel kosong.' });
      return;
    }

    const updatesByRow = new Map<string, Array<{ colKey: keyof PoReportRecord; value: string }>>();
    for (const u of updates) {
      let list = updatesByRow.get(u.rowId);
      if (!list) {
        list = [];
        updatesByRow.set(u.rowId, list);
      }
      list.push({ colKey: u.colKey, value: u.value });
    }

    const now = new Date().toISOString();
    appState.soReportRecords = appState.soReportRecords.map((r) => {
      const rowUpdates = updatesByRow.get(r.id);
      if (!rowUpdates) return r;
      const target: PoReportRecord = { ...r, updatedAt: now };
      let touchedBrand = false;
      let touchedDeliveryBrand = false;
      for (const u of rowUpdates) {
        if (u.colKey === 'brand') touchedBrand = true;
        if (u.colKey === 'deliveryBrand') touchedDeliveryBrand = true;
        if (PO_NUMERIC_KEYS.has(u.colKey)) {
          (target as unknown as Record<string, unknown>)[u.colKey] = parseDecimal(u.value);
        } else if (u.colKey !== 'id' && u.colKey !== 'rowNo' && u.colKey !== 'updatedAt') {
          (target as unknown as Record<string, unknown>)[u.colKey] = u.value;
        }
      }
      return syncDeliveryBrandAfterBrandEdit(r, target, touchedBrand, touchedDeliveryBrand);
    });

    appState.soReportRecords = syncSoOnly(appState);
    const patch: Partial<AppStatePayload> = { soReportRecords: appState.soReportRecords };
    schedulePersistState();
    broadcastStatePatch(`${updates.length} sel SO diperbarui`, patch, getSourceClientId(req));
    sendJson(req, res, { patch, revision: stateRevision });
  });

  app.post('/api/po-reports/bulk-delete', (req: Request, res: Response) => {
    const { ids } = req.body as { ids?: string[] };
    if (!Array.isArray(ids) || ids.length === 0) {
      res.status(400).json({ error: 'Tidak ada baris dipilih.' });
      return;
    }
    const idSet = new Set(ids);
    appState.soReportRecords = appState.soReportRecords
      .filter((r) => !idSet.has(r.id))
      .map((r, idx) => (r.rowNo === idx + 1 ? r : { ...r, rowNo: idx + 1 }));
    const patch: Partial<AppStatePayload> = { soReportRecords: appState.soReportRecords };
    schedulePersistState();
    broadcastStatePatch(`${ids.length} baris SO dihapus`, patch, getSourceClientId(req));
    sendJson(req, res, { patch, revision: stateRevision });
  });

  app.post('/api/po-reports/import', (req: Request, res: Response) => {
    const body = req.body as CompactImportBody<Omit<PoReportRecord, 'id'>>;
    const mode = body?.mode === 'replace' ? 'replace' : 'append';
    const { rows, preAssigned } = resolveCompactImportRows('soReportRecords', body);
    if (!Array.isArray(rows) || rows.length === 0) {
      res.status(400).json({ error: 'Data import SO kosong.' });
      return;
    }
    const prevLen = appState.soReportRecords.length;
    const now = new Date().toISOString();
    const stamp = Date.now().toString(36);
    const baseLen = mode === 'replace' ? 0 : prevLen;
    let withIds: PoReportRecord[];
    if (preAssigned) {
      withIds = rows;
    } else {
      withIds = new Array(rows.length);
      for (let idx = 0; idx < rows.length; idx += 1) {
        withIds[idx] = {
          ...rows[idx],
          id: makeFastBatchId('so', stamp, idx),
          rowNo: baseLen + idx + 1,
          updatedAt: now,
        };
      }
      let synced = applyDeliveryBrandRule(applyPoGpsFilterRule(withIds));
      synced = syncItrListToPoReport(synced, appState.itrListRecords).updatedRecords;
      synced = syncSoWholesaleToPoReport(synced, appState.soWholesaleYunaRecords, {
        matchBySoNumberOnly: true,
      }).updatedRecords;
      synced = syncStoresToPoReport(synced, appState.stores).updatedRecords;
      synced = syncIntercompanyToPoReport(synced, appState.intercompanyReportRecords).updatedRecords;
      withIds = applyDeliveryBrandRule(applyPoGpsFilterRule(synced));
    }
    appState.soReportRecords =
      mode === 'replace' ? withIds : [...appState.soReportRecords, ...withIds];

    const patch: Partial<AppStatePayload> = { soReportRecords: appState.soReportRecords };
    schedulePersistState();
    broadcastStatePatch(`${withIds.length} baris SO diimpor`, patch, getSourceClientId(req));
    const responsePatch = buildImportResponsePatch('soReportRecords', patch, body, prevLen, preAssigned);
    sendJson(req, res, { importedCount: withIds.length, patch: responsePatch, revision: stateRevision });
  });

  app.post('/api/po-reports/sync-itr-stores', (req: Request, res: Response) => {
    const listRes = syncItrListToPoReport(appState.soReportRecords, appState.itrListRecords);
    const storeRes = syncStoresToPoReport(listRes.updatedRecords, appState.stores);
    appState.soReportRecords = applyPoGpsFilterRule(storeRes.updatedRecords);
    const syncedCount = listRes.syncedCount + storeRes.syncedCount;
    const patch: Partial<AppStatePayload> = { soReportRecords: appState.soReportRecords };
    if (syncedCount > 0) schedulePersistState();
    broadcastStatePatch(
      `Sinkronisasi SO selesai (${syncedCount} pembaruan)`,
      patch,
      getSourceClientId(req)
    );
    sendJson(req, res, { syncedCount, patch, revision: stateRevision });
  });

  app.post('/api/po-reports/sync-intercompany', (req: Request, res: Response) => {
    const icRes = syncIntercompanyToPoReport(
      appState.soReportRecords,
      appState.intercompanyReportRecords
    );
    appState.soReportRecords = applyPoGpsFilterRule(icRes.updatedRecords);
    const patch: Partial<AppStatePayload> = { soReportRecords: appState.soReportRecords };
    if (icRes.syncedCount > 0) schedulePersistState();
    broadcastStatePatch(
      `Sinkronisasi Intercompany ke SO: ${icRes.syncedCount} baris disesuaikan`,
      patch,
      getSourceClientId(req)
    );
    sendJson(req, res, { syncedCount: icRes.syncedCount, patch, revision: stateRevision });
  });

  app.post('/api/po-reports/sync-so-wholesale-yuna', (req: Request, res: Response) => {
    const wsRes = syncSoWholesaleToPoReport(
      appState.soReportRecords,
      appState.soWholesaleYunaRecords,
      { matchBySoNumberOnly: true }
    );
    appState.soReportRecords = applyDeliveryBrandRule(applyPoGpsFilterRule(wsRes.updatedRecords));
    const patch: Partial<AppStatePayload> = { soReportRecords: appState.soReportRecords };
    if (wsRes.syncedCount > 0) schedulePersistState();
    broadcastStatePatch(
      `Sinkronisasi SO WHOLESALE YUNA ke SO: ${wsRes.syncedCount} baris disesuaikan`,
      patch,
      getSourceClientId(req)
    );
    sendJson(req, res, { syncedCount: wsRes.syncedCount, patch, revision: stateRevision });
  });

  app.post('/api/po-reports/reset', (req: Request, res: Response) => {
    const { action } = req.body as { action?: 'empty' | 'restore' };
    if (action === 'restore') {
      appState.soReportRecords = structuredClone(SEED_SO_REPORT_RECORDS);
      appState.soReportRecords = syncSoOnly(appState);
      const patch: Partial<AppStatePayload> = { soReportRecords: appState.soReportRecords };
      schedulePersistState();
      broadcastStatePatch('Data contoh SO dipulihkan', patch, getSourceClientId(req));
      sendJson(req, res, { patch, revision: stateRevision });
      return;
    }
    appState.soReportRecords = [];
    const patch: Partial<AppStatePayload> = { soReportRecords: appState.soReportRecords };
    schedulePersistState();
    broadcastStatePatch('Tabel SO dikosongkan', patch, getSourceClientId(req));
    sendJson(req, res, { patch, revision: stateRevision });
  });

  // ==========================================================================
  // 3b. SO GPS (/api/po-reports-gps/*) — Duplicate of SO linked to SO WHOLESALE GPS
  // ==========================================================================
  app.patch('/api/po-reports-gps/:id', (req: Request, res: Response) => {
    const { id } = req.params;
    const bodyPatch = req.body as Partial<PoReportRecord>;
    const idx = appState.soGpsReportRecords.findIndex((r) => r.id === id);
    if (idx === -1) {
      res.status(404).json({ error: 'Baris SO GPS tidak ditemukan.' });
      return;
    }
    const existingSo = appState.soGpsReportRecords[idx];
    const draftSo: PoReportRecord = {
      ...existingSo,
      ...bodyPatch,
      updatedAt: new Date().toISOString(),
    };
    const nextRows = appState.soGpsReportRecords.slice();
    nextRows[idx] = syncDeliveryBrandAfterBrandEdit(
      existingSo,
      draftSo,
      bodyPatch.brand !== undefined,
      bodyPatch.deliveryBrand !== undefined
    );
    appState.soGpsReportRecords = nextRows;
    appState.soGpsReportRecords = syncSoGpsOnly(appState);

    const patch: Partial<AppStatePayload> = { soGpsReportRecords: appState.soGpsReportRecords };
    schedulePersistState();
    broadcastStatePatch('Data SO GPS diperbarui', patch, getSourceClientId(req));
    sendJson(req, res, { patch, revision: stateRevision });
  });

  app.post('/api/po-reports-gps/bulk-cells', (req: Request, res: Response) => {
    const { updates } = req.body as {
      updates?: Array<{ rowId: string; colKey: keyof PoReportRecord; value: string }>;
    };
    if (!Array.isArray(updates) || updates.length === 0) {
      res.status(400).json({ error: 'Daftar pembaruan sel kosong.' });
      return;
    }

    const updatesByRow = new Map<string, Array<{ colKey: keyof PoReportRecord; value: string }>>();
    for (const u of updates) {
      let list = updatesByRow.get(u.rowId);
      if (!list) {
        list = [];
        updatesByRow.set(u.rowId, list);
      }
      list.push({ colKey: u.colKey, value: u.value });
    }

    const now = new Date().toISOString();
    appState.soGpsReportRecords = appState.soGpsReportRecords.map((r) => {
      const rowUpdates = updatesByRow.get(r.id);
      if (!rowUpdates) return r;
      const target: PoReportRecord = { ...r, updatedAt: now };
      let touchedBrand = false;
      let touchedDeliveryBrand = false;
      for (const u of rowUpdates) {
        if (u.colKey === 'brand') touchedBrand = true;
        if (u.colKey === 'deliveryBrand') touchedDeliveryBrand = true;
        if (PO_NUMERIC_KEYS.has(u.colKey)) {
          (target as unknown as Record<string, unknown>)[u.colKey] = parseDecimal(u.value);
        } else if (u.colKey !== 'id' && u.colKey !== 'rowNo' && u.colKey !== 'updatedAt') {
          (target as unknown as Record<string, unknown>)[u.colKey] = u.value;
        }
      }
      return syncDeliveryBrandAfterBrandEdit(r, target, touchedBrand, touchedDeliveryBrand);
    });

    appState.soGpsReportRecords = syncSoGpsOnly(appState);
    const patch: Partial<AppStatePayload> = { soGpsReportRecords: appState.soGpsReportRecords };
    schedulePersistState();
    broadcastStatePatch(`${updates.length} sel SO GPS diperbarui`, patch, getSourceClientId(req));
    sendJson(req, res, { patch, revision: stateRevision });
  });

  app.post('/api/po-reports-gps/bulk-delete', (req: Request, res: Response) => {
    const { ids } = req.body as { ids?: string[] };
    if (!Array.isArray(ids) || ids.length === 0) {
      res.status(400).json({ error: 'Tidak ada baris dipilih.' });
      return;
    }
    const idSet = new Set(ids);
    appState.soGpsReportRecords = appState.soGpsReportRecords
      .filter((r) => !idSet.has(r.id))
      .map((r, idx) => (r.rowNo === idx + 1 ? r : { ...r, rowNo: idx + 1 }));
    const patch: Partial<AppStatePayload> = { soGpsReportRecords: appState.soGpsReportRecords };
    schedulePersistState();
    broadcastStatePatch(`${ids.length} baris SO GPS dihapus`, patch, getSourceClientId(req));
    sendJson(req, res, { patch, revision: stateRevision });
  });

  app.post('/api/po-reports-gps/import', (req: Request, res: Response) => {
    const body = req.body as CompactImportBody<Omit<PoReportRecord, 'id'>>;
    const mode = body?.mode === 'replace' ? 'replace' : 'append';
    const { rows, preAssigned } = resolveCompactImportRows('soGpsReportRecords', body);
    if (!Array.isArray(rows) || rows.length === 0) {
      res.status(400).json({ error: 'Data import SO GPS kosong.' });
      return;
    }
    const prevLen = appState.soGpsReportRecords.length;
    const now = new Date().toISOString();
    const stamp = Date.now().toString(36);
    const baseLen = mode === 'replace' ? 0 : prevLen;
    let withIds: PoReportRecord[];
    if (preAssigned) {
      withIds = rows;
    } else {
      withIds = new Array(rows.length);
      for (let idx = 0; idx < rows.length; idx += 1) {
        withIds[idx] = {
          ...rows[idx],
          id: makeFastBatchId('sogps', stamp, idx),
          rowNo: baseLen + idx + 1,
          updatedAt: now,
        };
      }
      let synced = applyDeliveryBrandRule(applyPoGpsFilterRule(withIds));
      synced = syncItrListToPoReport(synced, appState.itrListRecords).updatedRecords;
      synced = syncSoWholesaleToPoReport(synced, appState.soWholesaleGpsRecords).updatedRecords;
      synced = syncStoresToPoReport(synced, appState.stores).updatedRecords;
      withIds = applyDeliveryBrandRule(applyPoGpsFilterRule(synced));
    }
    appState.soGpsReportRecords =
      mode === 'replace' ? withIds : [...appState.soGpsReportRecords, ...withIds];

    const patch: Partial<AppStatePayload> = { soGpsReportRecords: appState.soGpsReportRecords };
    schedulePersistState();
    broadcastStatePatch(`${withIds.length} baris SO GPS diimpor`, patch, getSourceClientId(req));
    const responsePatch = buildImportResponsePatch('soGpsReportRecords', patch, body, prevLen, preAssigned);
    sendJson(req, res, { importedCount: withIds.length, patch: responsePatch, revision: stateRevision });
  });

  app.post('/api/po-reports-gps/sync-itr-stores', (req: Request, res: Response) => {
    const listRes = syncItrListToPoReport(appState.soGpsReportRecords, appState.itrListRecords);
    const storeRes = syncStoresToPoReport(listRes.updatedRecords, appState.stores);
    appState.soGpsReportRecords = applyDeliveryBrandRule(
      applyPoGpsFilterRule(storeRes.updatedRecords)
    );
    const syncedCount = listRes.syncedCount + storeRes.syncedCount;
    const patch: Partial<AppStatePayload> = { soGpsReportRecords: appState.soGpsReportRecords };
    if (syncedCount > 0) schedulePersistState();
    broadcastStatePatch(
      `Sinkronisasi SO GPS selesai (${syncedCount} pembaruan)`,
      patch,
      getSourceClientId(req)
    );
    sendJson(req, res, { syncedCount, patch, revision: stateRevision });
  });

  app.post('/api/po-reports-gps/sync-so-wholesale-gps', (req: Request, res: Response) => {
    const wsRes = syncSoWholesaleToPoReport(
      appState.soGpsReportRecords,
      appState.soWholesaleGpsRecords
    );
    appState.soGpsReportRecords = applyDeliveryBrandRule(
      applyPoGpsFilterRule(wsRes.updatedRecords)
    );
    const patch: Partial<AppStatePayload> = { soGpsReportRecords: appState.soGpsReportRecords };
    if (wsRes.syncedCount > 0) schedulePersistState();
    broadcastStatePatch(
      `Sinkronisasi SO WHOLESALE GPS ke SO GPS: ${wsRes.syncedCount} baris disesuaikan`,
      patch,
      getSourceClientId(req)
    );
    sendJson(req, res, { syncedCount: wsRes.syncedCount, patch, revision: stateRevision });
  });

  app.post('/api/po-reports-gps/reset', (req: Request, res: Response) => {
    const { action } = req.body as { action?: 'empty' | 'restore' };
    if (action === 'restore') {
      appState.soGpsReportRecords = structuredClone(SEED_SO_GPS_REPORT_RECORDS);
      appState.soGpsReportRecords = syncSoGpsOnly(appState);
      const patch: Partial<AppStatePayload> = { soGpsReportRecords: appState.soGpsReportRecords };
      schedulePersistState();
      broadcastStatePatch('Data contoh SO GPS dipulihkan', patch, getSourceClientId(req));
      sendJson(req, res, { patch, revision: stateRevision });
      return;
    }
    appState.soGpsReportRecords = [];
    const patch: Partial<AppStatePayload> = { soGpsReportRecords: appState.soGpsReportRecords };
    schedulePersistState();
    broadcastStatePatch('Tabel SO GPS dikosongkan', patch, getSourceClientId(req));
    sendJson(req, res, { patch, revision: stateRevision });
  });

  // ==========================================================================
  // 4. Intercompany Report (/api/intercompany-reports/*)
  // ==========================================================================
  app.patch('/api/intercompany-reports/:id', (req: Request, res: Response) => {
    const { id } = req.params;
    const bodyPatch = req.body as Partial<PoReportRecord>;
    const idx = appState.intercompanyReportRecords.findIndex((r) => r.id === id);
    if (idx === -1) {
      res.status(404).json({ error: 'Baris Intercompany tidak ditemukan.' });
      return;
    }
    const nextRows = appState.intercompanyReportRecords.slice();
    nextRows[idx] = {
      ...nextRows[idx],
      ...bodyPatch,
      updatedAt: new Date().toISOString(),
    };
    appState.intercompanyReportRecords = nextRows;

    const syncRes = syncIntercompanyToPoReport(
      appState.soReportRecords,
      appState.intercompanyReportRecords
    );
    const patch: Partial<AppStatePayload> = {
      intercompanyReportRecords: appState.intercompanyReportRecords,
    };
    if (syncRes.syncedCount > 0) {
      appState.soReportRecords = syncRes.updatedRecords;
      patch.soReportRecords = appState.soReportRecords;
    }

    schedulePersistState();
    broadcastStatePatch('Intercompany Report diperbarui', patch, getSourceClientId(req));
    sendJson(req, res, { patch, revision: stateRevision });
  });

  app.post('/api/intercompany-reports/bulk-cells', (req: Request, res: Response) => {
    const { updates } = req.body as {
      updates?: Array<{ rowId: string; colKey: keyof PoReportRecord; value: string }>;
    };
    if (!Array.isArray(updates) || updates.length === 0) {
      res.status(400).json({ error: 'Daftar pembaruan sel kosong.' });
      return;
    }

    const updatesByRow = new Map<string, Array<{ colKey: keyof PoReportRecord; value: string }>>();
    for (const u of updates) {
      let list = updatesByRow.get(u.rowId);
      if (!list) {
        list = [];
        updatesByRow.set(u.rowId, list);
      }
      list.push({ colKey: u.colKey, value: u.value });
    }

    const now = new Date().toISOString();
    appState.intercompanyReportRecords = appState.intercompanyReportRecords.map((r) => {
      const rowUpdates = updatesByRow.get(r.id);
      if (!rowUpdates) return r;
      const target: PoReportRecord = { ...r, updatedAt: now };
      for (const u of rowUpdates) {
        if (PO_NUMERIC_KEYS.has(u.colKey)) {
          (target as unknown as Record<string, unknown>)[u.colKey] = parseDecimal(u.value);
        } else if (u.colKey !== 'id' && u.colKey !== 'rowNo' && u.colKey !== 'updatedAt') {
          (target as unknown as Record<string, unknown>)[u.colKey] = u.value;
        }
      }
      return target;
    });

    const syncRes = syncIntercompanyToPoReport(
      appState.soReportRecords,
      appState.intercompanyReportRecords
    );
    const patch: Partial<AppStatePayload> = {
      intercompanyReportRecords: appState.intercompanyReportRecords,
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

  app.post('/api/intercompany-reports/bulk-delete', (req: Request, res: Response) => {
    const { ids } = req.body as { ids?: string[] };
    if (!Array.isArray(ids) || ids.length === 0) {
      res.status(400).json({ error: 'Tidak ada baris dipilih.' });
      return;
    }
    const idSet = new Set(ids);
    appState.intercompanyReportRecords = appState.intercompanyReportRecords
      .filter((r) => !idSet.has(r.id))
      .map((r, idx) => (r.rowNo === idx + 1 ? r : { ...r, rowNo: idx + 1 }));
    const patch: Partial<AppStatePayload> = {
      intercompanyReportRecords: appState.intercompanyReportRecords,
    };
    schedulePersistState();
    broadcastStatePatch(
      `${ids.length} baris Intercompany dihapus`,
      patch,
      getSourceClientId(req)
    );
    sendJson(req, res, { patch, revision: stateRevision });
  });

  app.post('/api/intercompany-reports/import', (req: Request, res: Response) => {
    const body = req.body as CompactImportBody<Omit<PoReportRecord, 'id'>>;
    const mode = body?.mode === 'replace' ? 'replace' : 'append';
    const { rows, preAssigned } = resolveCompactImportRows('intercompanyReportRecords', body);
    if (!Array.isArray(rows) || rows.length === 0) {
      res.status(400).json({ error: 'Data import kosong.' });
      return;
    }
    const prevLen = appState.intercompanyReportRecords.length;
    const now = new Date().toISOString();
    const stamp = Date.now().toString(36);
    const baseLen = mode === 'replace' ? 0 : prevLen;
    let withIds: PoReportRecord[];
    if (preAssigned) {
      withIds = rows;
    } else {
      withIds = new Array(rows.length);
      for (let idx = 0; idx < rows.length; idx += 1) {
        withIds[idx] = {
          ...rows[idx],
          id: makeFastBatchId('ic', stamp, idx),
          rowNo: baseLen + idx + 1,
          updatedAt: now,
        };
      }
    }
    appState.intercompanyReportRecords =
      mode === 'replace' ? withIds : [...appState.intercompanyReportRecords, ...withIds];

    const syncRes = syncIntercompanyToPoReport(
      appState.soReportRecords,
      appState.intercompanyReportRecords
    );
    const patch: Partial<AppStatePayload> = {
      intercompanyReportRecords: appState.intercompanyReportRecords,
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
    const responsePatch = buildImportResponsePatch('intercompanyReportRecords', patch, body, prevLen, preAssigned);
    sendJson(req, res, { importedCount: withIds.length, patch: responsePatch, revision: stateRevision });
  });

  app.post('/api/intercompany-reports/reset', (req: Request, res: Response) => {
    const { action } = req.body as { action?: 'empty' | 'restore' };
    if (action === 'restore') {
      appState.intercompanyReportRecords = structuredClone(SEED_INTERCOMPANY_REPORT_RECORDS);
      const syncRes = syncIntercompanyToPoReport(
        appState.soReportRecords,
        appState.intercompanyReportRecords
      );
      const patch: Partial<AppStatePayload> = {
        intercompanyReportRecords: appState.intercompanyReportRecords,
      };
      if (syncRes.syncedCount > 0) {
        appState.soReportRecords = syncRes.updatedRecords;
        patch.soReportRecords = appState.soReportRecords;
      }
      schedulePersistState();
      broadcastStatePatch('Data contoh Intercompany dipulihkan', patch, getSourceClientId(req));
      sendJson(req, res, { patch, revision: stateRevision });
      return;
    }
    appState.intercompanyReportRecords = [];
    const patch: Partial<AppStatePayload> = {
      intercompanyReportRecords: appState.intercompanyReportRecords,
    };
    schedulePersistState();
    broadcastStatePatch('Tabel Intercompany Report dikosongkan', patch, getSourceClientId(req));
    sendJson(req, res, { patch, revision: stateRevision });
  });

  // ==========================================================================
  // 5. List of SO / ITR (/api/itr-list/*)
  // ==========================================================================
  app.patch('/api/itr-list/:id', (req: Request, res: Response) => {
    const { id } = req.params;
    const bodyPatch = req.body as Partial<ItrListRecord>;
    const idx = appState.itrListRecords.findIndex((r) => r.id === id);
    if (idx === -1) {
      res.status(404).json({ error: 'Baris List of SO / ITR tidak ditemukan.' });
      return;
    }
    const nextRows = appState.itrListRecords.slice();
    nextRows[idx] = {
      ...nextRows[idx],
      ...bodyPatch,
      updatedAt: new Date().toISOString(),
    };
    appState.itrListRecords = nextRows;

    const itrRes = syncItrListToItr(appState.itrRecords, appState.itrListRecords, appState.stores);
    const itrGpsRes = syncItrListToItr(appState.itrGpsRecords, appState.itrListRecords, appState.stores);
    const soRes = syncItrListToPoReport(appState.soReportRecords, appState.itrListRecords);
    const soGpsRes = syncItrListToPoReport(appState.soGpsReportRecords, appState.itrListRecords);
    const patch: Partial<AppStatePayload> = { itrListRecords: appState.itrListRecords };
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
    broadcastStatePatch('List of SO / ITR diperbarui', patch, getSourceClientId(req));
    sendJson(req, res, { patch, revision: stateRevision });
  });

  app.post('/api/itr-list/bulk-cells', (req: Request, res: Response) => {
    const { updates } = req.body as {
      updates?: Array<{ rowId: string; colKey: keyof ItrListRecord; value: string }>;
    };
    if (!Array.isArray(updates) || updates.length === 0) {
      res.status(400).json({ error: 'Daftar pembaruan sel kosong.' });
      return;
    }

    const updatesByRow = new Map<string, Array<{ colKey: keyof ItrListRecord; value: string }>>();
    for (const u of updates) {
      let list = updatesByRow.get(u.rowId);
      if (!list) {
        list = [];
        updatesByRow.set(u.rowId, list);
      }
      list.push({ colKey: u.colKey, value: u.value });
    }

    const now = new Date().toISOString();
    appState.itrListRecords = appState.itrListRecords.map((r) => {
      const rowUpdates = updatesByRow.get(r.id);
      if (!rowUpdates) return r;
      const target: ItrListRecord = { ...r, updatedAt: now };
      for (const u of rowUpdates) {
        if (u.colKey === 'totalQuantity') {
          target.totalQuantity = parseDecimal(u.value);
        } else if (u.colKey !== 'id' && u.colKey !== 'rowNo' && u.colKey !== 'updatedAt') {
          (target as unknown as Record<string, unknown>)[u.colKey] = u.value;
        }
      }
      return target;
    });

    const itrRes = syncItrListToItr(appState.itrRecords, appState.itrListRecords, appState.stores);
    const itrGpsRes = syncItrListToItr(appState.itrGpsRecords, appState.itrListRecords, appState.stores);
    const soRes = syncItrListToPoReport(appState.soReportRecords, appState.itrListRecords);
    const soGpsRes = syncItrListToPoReport(appState.soGpsReportRecords, appState.itrListRecords);
    const patch: Partial<AppStatePayload> = { itrListRecords: appState.itrListRecords };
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

  app.post('/api/itr-list/bulk-delete', (req: Request, res: Response) => {
    const { ids } = req.body as { ids?: string[] };
    if (!Array.isArray(ids) || ids.length === 0) {
      res.status(400).json({ error: 'Tidak ada baris dipilih.' });
      return;
    }
    const idSet = new Set(ids);
    appState.itrListRecords = appState.itrListRecords
      .filter((r) => !idSet.has(r.id))
      .map((r, idx) => (r.rowNo === idx + 1 ? r : { ...r, rowNo: idx + 1 }));
    const patch: Partial<AppStatePayload> = { itrListRecords: appState.itrListRecords };
    schedulePersistState();
    broadcastStatePatch(
      `${ids.length} baris List of SO / ITR dihapus`,
      patch,
      getSourceClientId(req)
    );
    sendJson(req, res, { patch, revision: stateRevision });
  });

  app.post('/api/itr-list/import', (req: Request, res: Response) => {
    const body = req.body as CompactImportBody<Omit<ItrListRecord, 'id'>>;
    const mode = body?.mode === 'replace' ? 'replace' : 'append';
    const { rows, preAssigned } = resolveCompactImportRows('itrListRecords', body);
    if (!Array.isArray(rows) || rows.length === 0) {
      res.status(400).json({ error: 'Data import kosong.' });
      return;
    }
    const prevLen = appState.itrListRecords.length;
    const now = new Date().toISOString();
    const stamp = Date.now().toString(36);
    const baseLen = mode === 'replace' ? 0 : prevLen;
    let withIds: ItrListRecord[];
    if (preAssigned) {
      withIds = rows;
    } else {
      withIds = new Array(rows.length);
      for (let idx = 0; idx < rows.length; idx += 1) {
        withIds[idx] = {
          ...rows[idx],
          id: makeFastBatchId('lst', stamp, idx),
          rowNo: baseLen + idx + 1,
          updatedAt: now,
        };
      }
    }
    appState.itrListRecords =
      mode === 'replace' ? withIds : [...appState.itrListRecords, ...withIds];

    const itrRes = syncItrListToItr(appState.itrRecords, appState.itrListRecords, appState.stores);
    const itrGpsRes = syncItrListToItr(appState.itrGpsRecords, appState.itrListRecords, appState.stores);
    const soRes = syncItrListToPoReport(appState.soReportRecords, appState.itrListRecords);
    const soGpsRes = syncItrListToPoReport(appState.soGpsReportRecords, appState.itrListRecords);
    const patch: Partial<AppStatePayload> = { itrListRecords: appState.itrListRecords };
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
    const responsePatch = buildImportResponsePatch('itrListRecords', patch, body, prevLen, preAssigned);
    sendJson(req, res, { importedCount: withIds.length, patch: responsePatch, revision: stateRevision });
  });

  app.post('/api/itr-list/sync', (req: Request, res: Response) => {
    const itrRes = syncItrListToItr(appState.itrRecords, appState.itrListRecords, appState.stores);
    const itrGpsRes = syncItrListToItr(appState.itrGpsRecords, appState.itrListRecords, appState.stores);
    const soRes = syncItrListToPoReport(appState.soReportRecords, appState.itrListRecords);
    const soGpsRes = syncItrListToPoReport(appState.soGpsReportRecords, appState.itrListRecords);
    const patch: Partial<AppStatePayload> = {};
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
    const syncedCount =
      itrRes.syncedCount + itrGpsRes.syncedCount + soRes.syncedCount + soGpsRes.syncedCount;
    if (syncedCount > 0) schedulePersistState();
    broadcastStatePatch(
      `Sinkronisasi List of SO / ITR: ${syncedCount} baris diperbarui`,
      patch,
      getSourceClientId(req)
    );
    sendJson(req, res, { syncedCount, patch, revision: stateRevision });
  });

  app.post('/api/itr-list/reset', (req: Request, res: Response) => {
    const { action } = req.body as { action?: 'empty' | 'restore' };
    if (action === 'restore') {
      appState.itrListRecords = structuredClone(SEED_ITR_LIST_RECORDS);
      const itrRes = syncItrListToItr(appState.itrRecords, appState.itrListRecords, appState.stores);
      const itrGpsRes = syncItrListToItr(appState.itrGpsRecords, appState.itrListRecords, appState.stores);
      const soRes = syncItrListToPoReport(appState.soReportRecords, appState.itrListRecords);
      const soGpsRes = syncItrListToPoReport(appState.soGpsReportRecords, appState.itrListRecords);
      const patch: Partial<AppStatePayload> = { itrListRecords: appState.itrListRecords };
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
        'Data contoh List of SO / ITR dipulihkan',
        patch,
        getSourceClientId(req)
      );
      sendJson(req, res, { patch, revision: stateRevision });
      return;
    }
    appState.itrListRecords = [];
    const patch: Partial<AppStatePayload> = { itrListRecords: appState.itrListRecords };
    schedulePersistState();
    broadcastStatePatch('Tabel List of SO / ITR dikosongkan', patch, getSourceClientId(req));
    sendJson(req, res, { patch, revision: stateRevision });
  });

  // ==========================================================================
  // 6. Store Name (Master Warehouse) (/api/stores/*)
  // ==========================================================================
  app.post('/api/stores', (req: Request, res: Response) => {
    const body = req.body as Partial<StoreItem>;
    if (!body.warehouseName?.trim()) {
      res.status(400).json({ error: 'Warehouse Name wajib diisi.' });
      return;
    }
    const newStore: StoreItem = {
      id: `str-${crypto.randomUUID().slice(0, 8)}`,
      warehouseCode:
        body.warehouseCode?.trim() || `WH-${String(appState.stores.length + 1).padStart(3, '0')}`,
      warehouseName: body.warehouseName.trim(),
      street: body.street ?? '',
      block: body.block ?? '',
      zipCode: body.zipCode ?? '',
      city: body.city ?? '',
      county: body.county ?? '',
      country: body.country ?? '',
      state: body.state ?? '',
      location: body.location ?? '',
      buildingFloorRoom: body.buildingFloorRoom ?? '',
      defaultBinInternalNumber: body.defaultBinInternalNumber ?? '',
      inactive: body.inactive ?? 'N',
      warehouseType: body.warehouseType ?? 'Retail Store',
      taxOffice: body.taxOffice ?? '',
      addressName2: body.addressName2 ?? '',
      addressName3: body.addressName3 ?? '',
      businessPartnerCode: body.businessPartnerCode ?? '',
      storePhoneNumber: body.storePhoneNumber ?? '',
      closeDate1: body.closeDate1 ?? '',
      closeDate2: body.closeDate2 ?? '',
      sqm: body.sqm ?? '',
      staff: body.staff ?? '',
      openStore: body.openStore ?? '',
      conceptStore: body.conceptStore ?? '',
      channel: body.channel ?? 'SIS',
      creationDateHistory: body.creationDateHistory ?? '',
    };
    appState.stores = [newStore, ...appState.stores];
    const itrRes = syncStoresToItr(appState.itrRecords, appState.stores);
    const itrGpsRes = syncStoresToItr(appState.itrGpsRecords, appState.stores);
    const soRes = syncStoresToPoReport(appState.soReportRecords, appState.stores);
    const soGpsRes = syncStoresToPoReport(appState.soGpsReportRecords, appState.stores);
    const patch: Partial<AppStatePayload> = { stores: appState.stores };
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
    broadcastStatePatch('Store Name ditambahkan', patch, getSourceClientId(req));
    sendJson(req, res, { store: newStore, patch, revision: stateRevision }, 201);
  });

  app.patch('/api/stores/:id', (req: Request, res: Response) => {
    const { id } = req.params;
    const idx = appState.stores.findIndex((s) => s.id === id);
    if (idx === -1) {
      res.status(404).json({ error: 'Store Name tidak ditemukan.' });
      return;
    }
    const nextStores = appState.stores.slice();
    nextStores[idx] = { ...nextStores[idx], ...(req.body as Partial<StoreItem>) };
    appState.stores = nextStores;

    const itrRes = syncStoresToItr(appState.itrRecords, appState.stores);
    const itrGpsRes = syncStoresToItr(appState.itrGpsRecords, appState.stores);
    const soRes = syncStoresToPoReport(appState.soReportRecords, appState.stores);
    const soGpsRes = syncStoresToPoReport(appState.soGpsReportRecords, appState.stores);
    const patch: Partial<AppStatePayload> = { stores: appState.stores };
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
    broadcastStatePatch('Store Name diperbarui', patch, getSourceClientId(req));
    sendJson(req, res, { store: appState.stores[idx], patch, revision: stateRevision });
  });

  app.post('/api/stores/bulk-cells', (req: Request, res: Response) => {
    const { updates } = req.body as {
      updates?: Array<{ rowId: string; colKey: keyof StoreItem; value: string }>;
    };
    if (!Array.isArray(updates) || updates.length === 0) {
      res.status(400).json({ error: 'Daftar pembaruan sel kosong.' });
      return;
    }

    const updatesByRow = new Map<string, Array<{ colKey: keyof StoreItem; value: string }>>();
    for (const u of updates) {
      let list = updatesByRow.get(u.rowId);
      if (!list) {
        list = [];
        updatesByRow.set(u.rowId, list);
      }
      list.push({ colKey: u.colKey, value: u.value });
    }

    appState.stores = appState.stores.map((s) => {
      const rowUpdates = updatesByRow.get(s.id);
      if (!rowUpdates) return s;
      const target: StoreItem = { ...s };
      for (const u of rowUpdates) {
        if (u.colKey === 'id') continue;
        (target as unknown as Record<string, unknown>)[u.colKey] = u.value;
      }
      return target;
    });

    const itrRes = syncStoresToItr(appState.itrRecords, appState.stores);
    const itrGpsRes = syncStoresToItr(appState.itrGpsRecords, appState.stores);
    const soRes = syncStoresToPoReport(appState.soReportRecords, appState.stores);
    const soGpsRes = syncStoresToPoReport(appState.soGpsReportRecords, appState.stores);
    const patch: Partial<AppStatePayload> = { stores: appState.stores };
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

  app.post('/api/stores/bulk-delete', (req: Request, res: Response) => {
    const { ids } = req.body as { ids?: string[] };
    if (!Array.isArray(ids) || ids.length === 0) {
      res.status(400).json({ error: 'Tidak ada baris dipilih.' });
      return;
    }
    const idSet = new Set(ids);
    appState.stores = appState.stores.filter((s) => !idSet.has(s.id));
    const patch: Partial<AppStatePayload> = { stores: appState.stores };
    schedulePersistState();
    broadcastStatePatch(`${ids.length} baris Store Name dihapus`, patch, getSourceClientId(req));
    sendJson(req, res, { patch, revision: stateRevision });
  });

  app.post('/api/stores/import', (req: Request, res: Response) => {
    const body = req.body as CompactImportBody<Omit<StoreItem, 'id'>>;
    const mode = body?.mode === 'replace' ? 'replace' : 'append';
    const { rows: incoming, preAssigned } = resolveCompactImportRows('stores', body, 'stores');
    if (!Array.isArray(incoming) || incoming.length === 0) {
      res.status(400).json({ error: 'Data Store Name kosong.' });
      return;
    }
    const prevLen = appState.stores.length;
    const stamp = Date.now().toString(36);
    let created: StoreItem[];
    if (preAssigned) {
      created = incoming;
    } else {
      created = new Array(incoming.length);
      for (let idx = 0; idx < incoming.length; idx += 1) {
        created[idx] = {
          ...incoming[idx],
          id: makeFastBatchId('str', stamp, idx),
        };
      }
    }
    appState.stores = mode === 'replace' ? created : [...appState.stores, ...created];

    const itrRes = syncStoresToItr(appState.itrRecords, appState.stores);
    const itrGpsRes = syncStoresToItr(appState.itrGpsRecords, appState.stores);
    const soRes = syncStoresToPoReport(appState.soReportRecords, appState.stores);
    const soGpsRes = syncStoresToPoReport(appState.soGpsReportRecords, appState.stores);
    const patch: Partial<AppStatePayload> = { stores: appState.stores };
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
    const responsePatch = buildImportResponsePatch('stores', patch, body, prevLen, preAssigned);
    sendJson(req, res, { importedCount: created.length, patch: responsePatch, revision: stateRevision });
  });

  app.post('/api/stores/sync', (req: Request, res: Response) => {
    const itrRes = syncStoresToItr(appState.itrRecords, appState.stores);
    const itrGpsRes = syncStoresToItr(appState.itrGpsRecords, appState.stores);
    const soRes = syncStoresToPoReport(appState.soReportRecords, appState.stores);
    const soGpsRes = syncStoresToPoReport(appState.soGpsReportRecords, appState.stores);
    const patch: Partial<AppStatePayload> = {};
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
    const syncedCount =
      itrRes.syncedCount + itrGpsRes.syncedCount + soRes.syncedCount + soGpsRes.syncedCount;
    if (syncedCount > 0) schedulePersistState();
    broadcastStatePatch(
      `Sinkronisasi Store Name selesai (${syncedCount} baris diperbarui)`,
      patch,
      getSourceClientId(req)
    );
    sendJson(req, res, { syncedCount, patch, revision: stateRevision });
  });

  app.post('/api/stores/reset', (req: Request, res: Response) => {
    const { action } = req.body as { action?: 'empty' | 'restore' };
    if (action === 'restore') {
      appState.stores = structuredClone(SEED_STORES);
      const itrRes = syncStoresToItr(appState.itrRecords, appState.stores);
      const itrGpsRes = syncStoresToItr(appState.itrGpsRecords, appState.stores);
      const soRes = syncStoresToPoReport(appState.soReportRecords, appState.stores);
      const soGpsRes = syncStoresToPoReport(appState.soGpsReportRecords, appState.stores);
      const patch: Partial<AppStatePayload> = { stores: appState.stores };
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
      broadcastStatePatch('Data contoh Store Name dipulihkan', patch, getSourceClientId(req));
      sendJson(req, res, { patch, revision: stateRevision });
      return;
    }
    appState.stores = [];
    const patch: Partial<AppStatePayload> = { stores: appState.stores };
    schedulePersistState();
    broadcastStatePatch('Tabel Store Name dikosongkan', patch, getSourceClientId(req));
    sendJson(req, res, { patch, revision: stateRevision });
  });

  app.get('/api/customization', (req: Request, res: Response) => {
    sendJson(req, res, { customization: appCustomization });
  });

  app.put('/api/customization', (req: Request, res: Response) => {
    const incoming = (req.body as { customization?: unknown })?.customization ?? req.body;
    const normalized = normalizeAppCustomization(incoming);
    normalized.updatedAt = new Date().toISOString();
    appCustomization = normalized;
    persistCustomizationSync();
    broadcastCustomizationUpdate(appCustomization, getSourceClientId(req));
    sendJson(req, res, { customization: appCustomization });
  });

  registerAiRoutes(app);

  let viteInstance: { close: () => Promise<void> } | null = null;

  if (process.env.NODE_ENV !== 'production') {
    let viteMiddleware: express.RequestHandler | null = null;
    let viteError: Error | null = null;
    const hmrDisabled = process.env.DISABLE_HMR === 'true';

    const viteReady = import('vite')
      .then(({ createServer: createViteServer }) =>
        createViteServer({
          server: {
            middlewareMode: true,
            allowedHosts: true,
            ws: hmrDisabled ? false : { server: httpServer },
          },
          appType: 'spa',
        })
      )
      .then((vite) => {
        viteInstance = vite;
        viteMiddleware = vite.middlewares;
      })
      .catch((err) => {
        viteError = err instanceof Error ? err : new Error(String(err));
        console.error('Failed to initialize Vite dev middleware:', viteError);
      });

    app.use(async (req, res, next) => {
      if (!viteMiddleware && !viteError) {
        await viteReady;
      }
      if (viteError) {
        res.status(500).send('Vite initialization failed');
        return;
      }
      viteMiddleware!(req, res, next);
    });
  } else {
    const distDir = path.resolve(process.cwd(), 'dist');
    app.use(express.static(distDir));
    app.get('*', (_req, res) => {
      res.sendFile(path.join(distDir, 'index.html'));
    });
  }

  httpServer.listen(PORT, '0.0.0.0', () => {
    console.log(`Server running on http://0.0.0.0:${PORT}`);
    setImmediate(() => {
      try {
        getFullStateCache();
      } catch (err) {
        console.error('Failed to warm state cache:', err);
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
      setTimeout(() => process.exit(0), 1000).unref();
    });
  };

  process.once('SIGTERM', shutdown);
  process.once('SIGINT', shutdown);
}

startServer();
