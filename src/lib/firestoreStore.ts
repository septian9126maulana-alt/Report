import {
  collection,
  deleteDoc,
  doc,
  getDoc,
  getDocs,
  onSnapshot,
  query,
  serverTimestamp,
  setDoc,
  updateDoc,
  where,
  writeBatch,
  type DocumentData,
  type Unsubscribe,
} from 'firebase/firestore';
import type { User } from 'firebase/auth';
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
} from '../data/seedData';
import {
  applyDeliveryBrandRule,
  applyPoGpsFilterRule,
  syncIntercompanyToPoReport,
  syncItrListToItr,
  syncItrListToPoReport,
  syncItrReportToItr,
  syncSoWholesaleToPoReport,
  syncStoresToItr,
  syncStoresToPoReport,
} from '../utils/transferLogic';
import type {
  AppStatePayload,
  DeliveryTrackingFields,
  ITRRecord,
  ITRReportRecord,
  ItrListRecord,
  PoReportRecord,
  StoreItem,
} from '../types/transfer';
import {
  BOOTSTRAP_ADMIN_EMAIL,
  db,
  handleFirestoreError,
  OperationType,
} from './firebase';
import {
  clampStr,
  safeNum,
  safeStatus,
  sanitizeDocId,
  timestampToIso,
} from './firestoreSanitize';
import {
  normalizeAppCustomization,
  type AppCustomization,
} from '../types/customization';
import {
  decodeTableChunk,
  encodeTableRowsToSingleChunkPayload,
  encodeTableToChunks,
  encodeTableToChunksFromIndex,
  MAX_CHUNK_UTF8_BYTES,
  MAX_ROWS_PER_CHUNK,
  TABLE_CHUNK_ENCODING,
  TABLE_KEYS,
  utf8ByteLength,
  type TableKey,
} from './tableChunkCodec';

export type WorkspaceCollectionName =
  | 'itr_records'
  | 'itr_gps_records'
  | 'itr_report_records'
  | 'itr_report_gps_records'
  | 'so_report_records'
  | 'so_gps_report_records'
  | 'so_wholesale_yuna_records'
  | 'so_wholesale_gps_records'
  | 'intercompany_report_records'
  | 'itr_list_records'
  | 'stores'
  | 'sessions'
  | 'table_chunks';

export type WorkspaceRole = 'owner' | 'member';

export interface JoinedWorkspaceResult {
  workspaceId: string;
  role: WorkspaceRole;
  isNewWorkspace: boolean;
}

interface BatchOp {
  type: 'set' | 'update' | 'delete';
  collectionName: WorkspaceCollectionName;
  docId: string;
  data?: Record<string, unknown>;
}

// Firestore enforces <= 20 get()/exists() calls and <= 1,000 security-rule expressions per writeBatch.
// Keep table_chunks batches to ~3 docs (~1.1 MB max per commit) with a 6-worker sliding pool
// so uploads stream smoothly without 3 MB head-of-line stalls and report granular progress.
const MAX_BATCH_OPS = 8;
const MAX_TABLE_CHUNK_BATCH_OPS = 3;
const MAX_BATCH_WEIGHT = 10;
const BATCH_CONCURRENCY = 6;

function getOpWeight(op: BatchOp): number {
  if (op.type === 'delete') return 1;
  switch (op.collectionName) {
    case 'table_chunks':
      return 3; // 3 x 380 KB = ~1.14 MB per batch (3 docs x 6 sliding workers = 18 chunks in-flight!)
    case 'so_report_records':
    case 'intercompany_report_records':
      return 10;
    case 'itr_records':
      return 10;
    case 'itr_report_records':
      return 4;
    case 'stores':
    case 'itr_list_records':
      return 3;
    default:
      return 3;
  }
}

const WORKSPACE_CODE_REGEX = /^[A-Z0-9-]{4,24}$/;
export const WORKSPACE_STORAGE_KEY = 'itr_active_workspace_code';

export function normalizeWorkspaceCode(raw: string): string {
  return String(raw ?? '')
    .trim()
    .toUpperCase()
    .replace(/[^A-Z0-9-]+/g, '-')
    .replace(/-{2,}/g, '-')
    .replace(/^-+|-+$/g, '')
    .slice(0, 24);
}

export function isValidWorkspaceCode(raw: string): boolean {
  return WORKSPACE_CODE_REGEX.test(raw);
}

export function defaultWorkspaceCodeForUser(uid: string): string {
  const short = String(uid ?? '')
    .replace(/[^a-zA-Z0-9]/g, '')
    .slice(0, 6)
    .toUpperCase();
  return `ITR-${short || 'LIVE01'}`;
}

export function getWorkspaceCodeFromUrl(): string | null {
  if (typeof window === 'undefined') return null;
  try {
    const params = new URLSearchParams(window.location.search);
    const raw = params.get('ws') || params.get('workspace');
    if (!raw) return null;
    const normalized = normalizeWorkspaceCode(raw);
    return isValidWorkspaceCode(normalized) ? normalized : null;
  } catch {
    return null;
  }
}

export function getSavedWorkspaceCode(): string | null {
  if (typeof window === 'undefined') return null;
  try {
    const saved = window.localStorage.getItem(WORKSPACE_STORAGE_KEY);
    if (!saved) return null;
    const normalized = normalizeWorkspaceCode(saved);
    return isValidWorkspaceCode(normalized) ? normalized : null;
  } catch {
    return null;
  }
}

export function saveWorkspaceCode(code: string): void {
  if (typeof window === 'undefined') return;
  try {
    window.localStorage.setItem(WORKSPACE_STORAGE_KEY, code);
  } catch {
    // Ignore storage errors in restricted iframes
  }
}

export function setWorkspaceCodeInUrl(code: string | null): void {
  if (typeof window === 'undefined') return;
  try {
    const url = new URL(window.location.href);
    if (code) {
      url.searchParams.set('ws', code);
    } else {
      url.searchParams.delete('ws');
    }
    window.history.replaceState({}, '', url.toString());
  } catch {
    // Ignore history API restrictions
  }
}

export function buildWorkspaceShareUrl(code: string): string {
  if (typeof window === 'undefined') return `?ws=${encodeURIComponent(code)}`;
  try {
    const url = new URL(window.location.href);
    // AI Studio's `ais-dev-*` host is restricted to the creator; `ais-pre-*` is the public shared URL
    // so teammates on any Google account can open the link directly.
    if (url.hostname.startsWith('ais-dev-')) {
      url.hostname = url.hostname.replace(/^ais-dev-/, 'ais-pre-');
    }
    url.searchParams.set('ws', code);
    url.hash = '';
    return url.toString();
  } catch {
    return `?ws=${encodeURIComponent(code)}`;
  }
}

// ============================================================================
// Per-Workspace Compact Chunk Registry (in-memory decode cache & chunk index)
// ============================================================================
interface CachedChunkEntry {
  docId: string;
  chunkIndex: number;
  payload: string;
  rows: unknown[];
}

interface TableChunkRegistry {
  knownChunkIds: Set<string>;
  hasChunkStorage: boolean;
  chunksByIndex: Map<number, CachedChunkEntry>;
  rowIdToChunkIndex: Map<string, number>;
  pendingWriteCount: number;
  writeChain: Promise<void>;
}

interface WorkspaceChunkRegistry {
  syncedFromServer: boolean;
  hasCustomizationChunk: boolean;
  lastCustomizationPayload: string | null;
  tables: Record<TableKey, TableChunkRegistry>;
}

const workspaceRegistries = new Map<string, WorkspaceChunkRegistry>();

function createEmptyTableRegistry(): TableChunkRegistry {
  return {
    knownChunkIds: new Set<string>(),
    hasChunkStorage: false,
    chunksByIndex: new Map<number, CachedChunkEntry>(),
    rowIdToChunkIndex: new Map<string, number>(),
    pendingWriteCount: 0,
    writeChain: Promise.resolve(),
  };
}

function enqueueTableWrite<T>(tableReg: TableChunkRegistry, task: () => Promise<T>): Promise<T> {
  const run = tableReg.writeChain.then(task, task);
  tableReg.writeChain = run.then(
    () => undefined,
    () => undefined
  );
  return run;
}

function getOrCreateWorkspaceRegistry(workspaceId: string): WorkspaceChunkRegistry {
  let reg = workspaceRegistries.get(workspaceId);
  if (!reg) {
    reg = {
      syncedFromServer: false,
      hasCustomizationChunk: false,
      lastCustomizationPayload: null,
      tables: {
        itrRecords: createEmptyTableRegistry(),
        itrGpsRecords: createEmptyTableRegistry(),
        itrReportRecords: createEmptyTableRegistry(),
        itrReportGpsRecords: createEmptyTableRegistry(),
        soReportRecords: createEmptyTableRegistry(),
        soGpsReportRecords: createEmptyTableRegistry(),
        soWholesaleYunaRecords: createEmptyTableRegistry(),
        soWholesaleGpsRecords: createEmptyTableRegistry(),
        intercompanyReportRecords: createEmptyTableRegistry(),
        itrListRecords: createEmptyTableRegistry(),
        stores: createEmptyTableRegistry(),
      },
    };
    workspaceRegistries.set(workspaceId, reg);
  }
  return reg;
}

function rebuildRowIndex(tableReg: TableChunkRegistry): void {
  const indexMap = new Map<string, number>();
  for (const [chunkIndex, entry] of tableReg.chunksByIndex.entries()) {
    for (let i = 0; i < entry.rows.length; i += 1) {
      const row = entry.rows[i] as { id?: string };
      if (row && typeof row.id === 'string' && row.id) {
        indexMap.set(row.id, chunkIndex);
      }
    }
  }
  tableReg.rowIdToChunkIndex = indexMap;
}

function isTableKey(val: unknown): val is TableKey {
  return typeof val === 'string' && (TABLE_KEYS as readonly string[]).includes(val);
}

export type ChunkWriteProgressCallback = (completedOps: number, totalOps: number) => void;

export async function commitChunkedOps(
  workspaceId: string,
  ops: BatchOp[],
  onProgress?: ChunkWriteProgressCallback
): Promise<void> {
  if (ops.length === 0) return;

  // Build batches respecting MAX_BATCH_OPS, MAX_TABLE_CHUNK_BATCH_OPS, MAX_BATCH_WEIGHT, and never mixing deletes with sets/updates
  const batches: BatchOp[][] = [];
  let current: BatchOp[] = [];
  let currentWeight = 0;
  let currentIsDelete: boolean | null = null;

  for (const op of ops) {
    const opWeight = getOpWeight(op);
    const isDelete = op.type === 'delete';
    const maxOpsForBatch =
      !isDelete && op.collectionName === 'table_chunks' ? MAX_TABLE_CHUNK_BATCH_OPS : MAX_BATCH_OPS;
    const exceedsCount = current.length >= maxOpsForBatch;
    const exceedsWeight = current.length > 0 && currentWeight + opWeight > MAX_BATCH_WEIGHT;
    const typeMismatch = currentIsDelete !== null && currentIsDelete !== isDelete;

    if (exceedsCount || exceedsWeight || typeMismatch) {
      batches.push(current);
      current = [];
      currentWeight = 0;
      currentIsDelete = null;
    }

    current.push(op);
    currentWeight += opWeight;
    currentIsDelete = isDelete;
  }
  if (current.length > 0) {
    batches.push(current);
  }

  const totalOps = ops.length;
  let completedOps = 0;
  let nextBatchIndex = 0;
  const workerCount = Math.min(BATCH_CONCURRENCY, batches.length);

  onProgress?.(0, totalOps);

  const runWorker = async () => {
    while (nextBatchIndex < batches.length) {
      const idx = nextBatchIndex;
      nextBatchIndex += 1;
      const chunk = batches[idx];
      const batch = writeBatch(db);
      for (const op of chunk) {
        const ref = doc(db, 'workspaces', workspaceId, op.collectionName, op.docId);
        if (op.type === 'set' && op.data) {
          batch.set(ref, op.data);
        } else if (op.type === 'update' && op.data) {
          batch.update(ref, op.data);
        } else if (op.type === 'delete') {
          batch.delete(ref);
        }
      }
      const samplePath =
        chunk.length === 1
          ? `workspaces/${workspaceId}/${chunk[0].collectionName}/${chunk[0].docId}`
          : `workspaces/${workspaceId}/${chunk[0].collectionName}`;
      try {
        await batch.commit();
      } catch (error) {
        handleFirestoreError(error, OperationType.WRITE, samplePath);
      }
      completedOps += chunk.length;
      onProgress?.(completedOps, totalOps);
    }
  };

  await Promise.all(Array.from({ length: workerCount }, () => runWorker()));
}

async function fetchExistingChunkIdsByTable(
  workspaceId: string
): Promise<Record<TableKey, Set<string>>> {
  const byTable: Record<TableKey, Set<string>> = {
    itrRecords: new Set<string>(),
    itrGpsRecords: new Set<string>(),
    itrReportRecords: new Set<string>(),
    itrReportGpsRecords: new Set<string>(),
    soReportRecords: new Set<string>(),
    soGpsReportRecords: new Set<string>(),
    soWholesaleYunaRecords: new Set<string>(),
    soWholesaleGpsRecords: new Set<string>(),
    intercompanyReportRecords: new Set<string>(),
    itrListRecords: new Set<string>(),
    stores: new Set<string>(),
  };
  const colPath = `workspaces/${workspaceId}/table_chunks`;
  try {
    const snap = await getDocs(
      query(
        collection(db, 'workspaces', workspaceId, 'table_chunks'),
        where('workspaceId', '==', workspaceId)
      )
    );
    for (const d of snap.docs) {
      const tk = d.data()?.tableKey;
      if (isTableKey(tk)) {
        byTable[tk].add(d.id);
      }
    }
    return byTable;
  } catch (error) {
    handleFirestoreError(error, OperationType.LIST, colPath);
  }
}

/**
 * Packs an entire table into compact UTF-8 bounded `tuple-v1` chunks (~380 KB max each)
 * and writes ONLY changed/new chunks in a parallel sliding worker pool.
 */
async function writeTableChunksInternal(
  workspaceId: string,
  callerUid: string,
  tableKey: TableKey,
  rows: readonly unknown[],
  explicitExistingIds?: Set<string>,
  onProgress?: ChunkWriteProgressCallback
): Promise<number> {
  const reg = getOrCreateWorkspaceRegistry(workspaceId);
  const tableReg = reg.tables[tableKey];

  let existingIds: Set<string>;
  if (explicitExistingIds) {
    existingIds = explicitExistingIds;
  } else if (reg.syncedFromServer) {
    existingIds = new Set(tableReg.knownChunkIds);
  } else {
    const fetched = await fetchExistingChunkIdsByTable(workspaceId);
    for (const k of TABLE_KEYS) {
      reg.tables[k].knownChunkIds = new Set(fetched[k]);
      if (fetched[k].size > 0) reg.tables[k].hasChunkStorage = true;
    }
    existingIds = new Set(fetched[tableKey]);
  }

  const encodedChunks = encodeTableToChunks(tableKey, rows);
  const nextIds = new Set<string>();
  const writeOps: BatchOp[] = [];

  for (const chunk of encodedChunks) {
    nextIds.add(chunk.docId);
    if (existingIds.has(chunk.docId)) {
      const prevCached = tableReg.chunksByIndex.get(chunk.chunkIndex);
      if (prevCached && prevCached.docId === chunk.docId && prevCached.payload === chunk.payload) {
        // Chunk is byte-for-byte identical to Firestore — skip redundant upload & write unit!
        continue;
      }
      // Update in-place to preserve existing().ownerId and existing().createdAt for team members
      writeOps.push({
        type: 'update',
        collectionName: 'table_chunks',
        docId: chunk.docId,
        data: {
          rowCount: chunk.rowCount,
          encoding: chunk.encoding,
          payload: chunk.payload,
          updatedAt: serverTimestamp(),
        },
      });
    } else {
      writeOps.push({
        type: 'set',
        collectionName: 'table_chunks',
        docId: chunk.docId,
        data: {
          ownerId: callerUid,
          workspaceId,
          tableKey: chunk.tableKey,
          chunkIndex: chunk.chunkIndex,
          rowCount: chunk.rowCount,
          encoding: chunk.encoding,
          payload: chunk.payload,
          createdAt: serverTimestamp(),
          updatedAt: serverTimestamp(),
        },
      });
    }
  }

  const deleteOps: BatchOp[] = [];
  for (const oldId of existingIds) {
    if (!nextIds.has(oldId)) {
      deleteOps.push({
        type: 'delete',
        collectionName: 'table_chunks',
        docId: oldId,
      });
    }
  }

  // Optimistically update local chunk registry BEFORE commit so Firestore's immediate local
  // echo snapshot hits `cached.payload === d.payload` with zero redundant decode or double re-render
  const prevKnownIds = tableReg.knownChunkIds;
  const prevHasChunkStorage = tableReg.hasChunkStorage;
  const prevChunksByIndex = tableReg.chunksByIndex;

  const nextChunksByIndex = new Map<number, CachedChunkEntry>();
  let offset = 0;
  for (const chunk of encodedChunks) {
    const chunkRows = rows.slice(offset, offset + chunk.rowCount);
    offset += chunk.rowCount;
    nextChunksByIndex.set(chunk.chunkIndex, {
      docId: chunk.docId,
      chunkIndex: chunk.chunkIndex,
      payload: chunk.payload,
      rows: chunkRows,
    });
  }
  tableReg.knownChunkIds = nextIds;
  tableReg.hasChunkStorage = true;
  tableReg.chunksByIndex = nextChunksByIndex;
  rebuildRowIndex(tableReg);

  tableReg.pendingWriteCount += 1;
  try {
    // Write new/updated chunks first, then prune surplus tail chunks
    await commitChunkedOps(workspaceId, writeOps, onProgress);
    if (deleteOps.length > 0) {
      await commitChunkedOps(workspaceId, deleteOps);
    }
  } catch (err) {
    tableReg.knownChunkIds = prevKnownIds;
    tableReg.hasChunkStorage = prevHasChunkStorage;
    tableReg.chunksByIndex = prevChunksByIndex;
    rebuildRowIndex(tableReg);
    throw err;
  } finally {
    tableReg.pendingWriteCount = Math.max(0, tableReg.pendingWriteCount - 1);
  }

  return encodedChunks.length;
}

export async function writeTableChunks(
  workspaceId: string,
  callerUid: string,
  tableKey: TableKey,
  rows: readonly unknown[],
  explicitExistingIds?: Set<string>,
  onProgress?: ChunkWriteProgressCallback
): Promise<number> {
  const reg = getOrCreateWorkspaceRegistry(workspaceId);
  const tableReg = reg.tables[tableKey];
  return enqueueTableWrite(tableReg, () =>
    writeTableChunksInternal(workspaceId, callerUid, tableKey, rows, explicitExistingIds, onProgress)
  );
}

/**
 * Delta-only fast append for `mode === 'append'`:
 * Leaves all existing prefix chunks (0 .. lastIndex - 1) 100% untouched (zero re-encode, zero upload,
 * zero Firestore write units) and packs ONLY `[...lastChunk.rows, ...appendedRows]` starting at `lastIndex`.
 * Falls back cleanly to `writeTableChunks` if chunk registry is not yet synced.
 */
export async function appendTableChunks(
  workspaceId: string,
  callerUid: string,
  tableKey: TableKey,
  appendedRows: readonly unknown[],
  fullNextRows: readonly unknown[],
  onProgress?: ChunkWriteProgressCallback
): Promise<number> {
  const reg = getOrCreateWorkspaceRegistry(workspaceId);
  const tableReg = reg.tables[tableKey];

  return enqueueTableWrite(tableReg, async () => {
    if (
      appendedRows.length === 0 ||
      !reg.syncedFromServer ||
      !tableReg.hasChunkStorage ||
      tableReg.chunksByIndex.size === 0
    ) {
      return writeTableChunksInternal(
        workspaceId,
        callerUid,
        tableKey,
        fullNextRows,
        undefined,
        onProgress
      );
    }

    const sortedIndices = Array.from(tableReg.chunksByIndex.keys()).sort((a, b) => a - b);
    const lastIndex = sortedIndices[sortedIndices.length - 1];
    const lastEntry = tableReg.chunksByIndex.get(lastIndex);
    if (!lastEntry || !tableReg.knownChunkIds.has(lastEntry.docId)) {
      return writeTableChunksInternal(
        workspaceId,
        callerUid,
        tableKey,
        fullNextRows,
        undefined,
        onProgress
      );
    }

    // Verify contiguous prefix row count matches fullNextRows - appendedRows
    let prefixRowCount = 0;
    for (let i = 0; i < sortedIndices.length - 1; i += 1) {
      const idx = sortedIndices[i];
      if (idx !== i) {
        return writeTableChunksInternal(
          workspaceId,
          callerUid,
          tableKey,
          fullNextRows,
          undefined,
          onProgress
        );
      }
      prefixRowCount += tableReg.chunksByIndex.get(idx)?.rows.length ?? 0;
    }

    const expectedPrevTotal = fullNextRows.length - appendedRows.length;
    if (prefixRowCount + lastEntry.rows.length !== expectedPrevTotal) {
      return writeTableChunksInternal(
        workspaceId,
        callerUid,
        tableKey,
        fullNextRows,
        undefined,
        onProgress
      );
    }

    const tailCombinedRows =
      lastEntry.rows.length === 0 ? appendedRows : [...lastEntry.rows, ...appendedRows];
    const tailEncodedChunks = encodeTableToChunksFromIndex(tableKey, tailCombinedRows, lastIndex);

    const writeOps: BatchOp[] = [];
    for (const chunk of tailEncodedChunks) {
      if (tableReg.knownChunkIds.has(chunk.docId)) {
        const prevCached = tableReg.chunksByIndex.get(chunk.chunkIndex);
        if (prevCached && prevCached.docId === chunk.docId && prevCached.payload === chunk.payload) {
          continue;
        }
        writeOps.push({
          type: 'update',
          collectionName: 'table_chunks',
          docId: chunk.docId,
          data: {
            rowCount: chunk.rowCount,
            encoding: chunk.encoding,
            payload: chunk.payload,
            updatedAt: serverTimestamp(),
          },
        });
      } else {
        writeOps.push({
          type: 'set',
          collectionName: 'table_chunks',
          docId: chunk.docId,
          data: {
            ownerId: callerUid,
            workspaceId,
            tableKey: chunk.tableKey,
            chunkIndex: chunk.chunkIndex,
            rowCount: chunk.rowCount,
            encoding: chunk.encoding,
            payload: chunk.payload,
            createdAt: serverTimestamp(),
            updatedAt: serverTimestamp(),
          },
        });
      }
    }

    // Snapshot rollback state before optimistic registry update
    const prevKnownIds = new Set(tableReg.knownChunkIds);
    const prevTailEntries = new Map<number, CachedChunkEntry | undefined>();

    let offset = 0;
    for (const chunk of tailEncodedChunks) {
      prevTailEntries.set(chunk.chunkIndex, tableReg.chunksByIndex.get(chunk.chunkIndex));
      const chunkRows = tailCombinedRows.slice(offset, offset + chunk.rowCount);
      offset += chunk.rowCount;
      tableReg.knownChunkIds.add(chunk.docId);
      tableReg.chunksByIndex.set(chunk.chunkIndex, {
        docId: chunk.docId,
        chunkIndex: chunk.chunkIndex,
        payload: chunk.payload,
        rows: chunkRows,
      });
      for (let i = 0; i < chunkRows.length; i += 1) {
        const row = chunkRows[i] as { id?: string };
        if (row && typeof row.id === 'string' && row.id) {
          tableReg.rowIdToChunkIndex.set(row.id, chunk.chunkIndex);
        }
      }
    }

    tableReg.pendingWriteCount += 1;
    try {
      await commitChunkedOps(workspaceId, writeOps, onProgress);
    } catch (err) {
      tableReg.knownChunkIds = prevKnownIds;
      for (const [idx, prev] of prevTailEntries.entries()) {
        if (prev) tableReg.chunksByIndex.set(idx, prev);
        else tableReg.chunksByIndex.delete(idx);
      }
      rebuildRowIndex(tableReg);
      throw err;
    } finally {
      tableReg.pendingWriteCount = Math.max(0, tableReg.pendingWriteCount - 1);
    }

    return tailEncodedChunks.length;
  });
}

/**
 * Ultra-fast surgical single/few-row update:
 * Re-encodes and writes ONLY the 1–3 chunk docs containing the modified row IDs.
 * Falls back cleanly to `writeTableChunks` if chunk size exceeds limit or workspace is migrating from legacy docs.
 */
export async function updateRowsInChunks(
  workspaceId: string,
  callerUid: string,
  tableKey: TableKey,
  fullUpdatedRows: readonly unknown[],
  modifiedRowIds: readonly string[]
): Promise<void> {
  const reg = getOrCreateWorkspaceRegistry(workspaceId);
  const tableReg = reg.tables[tableKey];

  return enqueueTableWrite(tableReg, async () => {
    if (
      !reg.syncedFromServer ||
      !tableReg.hasChunkStorage ||
      tableReg.chunksByIndex.size === 0 ||
      modifiedRowIds.length === 0
    ) {
      await writeTableChunksInternal(workspaceId, callerUid, tableKey, fullUpdatedRows);
      return;
    }

    // Locate affected chunk indices
    const affectedChunkIndices = new Set<number>();
    for (const id of modifiedRowIds) {
      const idx = tableReg.rowIdToChunkIndex.get(id);
      if (idx === undefined) {
        await writeTableChunksInternal(workspaceId, callerUid, tableKey, fullUpdatedRows);
        return;
      }
      affectedChunkIndices.add(idx);
    }

    // If touching more than 3 chunks, full parallel chunk write is just as fast and rebalances bytes
    if (affectedChunkIndices.size > 3) {
      await writeTableChunksInternal(workspaceId, callerUid, tableKey, fullUpdatedRows);
      return;
    }

    const modifiedIdSet = new Set(modifiedRowIds);
    const updatedRowById = new Map<string, unknown>();
    for (let i = 0; i < fullUpdatedRows.length; i += 1) {
      const r = fullUpdatedRows[i] as { id?: string };
      if (r && typeof r.id === 'string' && modifiedIdSet.has(r.id)) {
        updatedRowById.set(r.id, r);
      }
    }

    const ops: BatchOp[] = [];
    const pendingCacheUpdates: Array<{ chunkIndex: number; entry: CachedChunkEntry }> = [];

    for (const chunkIndex of affectedChunkIndices) {
      const existingEntry = tableReg.chunksByIndex.get(chunkIndex);
      if (!existingEntry || !tableReg.knownChunkIds.has(existingEntry.docId)) {
        await writeTableChunksInternal(workspaceId, callerUid, tableKey, fullUpdatedRows);
        return;
      }

      const nextChunkRows = existingEntry.rows.map((r) => {
        const rowObj = r as { id?: string };
        if (rowObj && typeof rowObj.id === 'string' && updatedRowById.has(rowObj.id)) {
          return updatedRowById.get(rowObj.id)!;
        }
        return r;
      });

      if (nextChunkRows.length > MAX_ROWS_PER_CHUNK) {
        await writeTableChunksInternal(workspaceId, callerUid, tableKey, fullUpdatedRows);
        return;
      }

      const { payload, byteLength } = encodeTableRowsToSingleChunkPayload(tableKey, nextChunkRows);
      if (byteLength > MAX_CHUNK_UTF8_BYTES) {
        await writeTableChunksInternal(workspaceId, callerUid, tableKey, fullUpdatedRows);
        return;
      }

      if (payload === existingEntry.payload) {
        continue;
      }

      ops.push({
        type: 'update',
        collectionName: 'table_chunks',
        docId: existingEntry.docId,
        data: {
          rowCount: nextChunkRows.length,
          encoding: TABLE_CHUNK_ENCODING,
          payload,
          updatedAt: serverTimestamp(),
        },
      });
      pendingCacheUpdates.push({
        chunkIndex,
        entry: {
          docId: existingEntry.docId,
          chunkIndex,
          payload,
          rows: nextChunkRows,
        },
      });
    }

    if (ops.length === 0) return;

    // Optimistically update chunk cache BEFORE commit so Firestore's immediate latency-compensated
    // onSnapshot echo hits `cached.payload === d.payload` and skips decoding/re-assembling 30k+ rows
    const prevEntries = pendingCacheUpdates.map((upd) => ({
      chunkIndex: upd.chunkIndex,
      entry: tableReg.chunksByIndex.get(upd.chunkIndex),
    }));
    for (const upd of pendingCacheUpdates) {
      tableReg.chunksByIndex.set(upd.chunkIndex, upd.entry);
    }

    tableReg.pendingWriteCount += 1;
    try {
      await commitChunkedOps(workspaceId, ops);
    } catch (err) {
      for (const prev of prevEntries) {
        if (prev.entry) tableReg.chunksByIndex.set(prev.chunkIndex, prev.entry);
        else tableReg.chunksByIndex.delete(prev.chunkIndex);
      }
      throw err;
    } finally {
      tableReg.pendingWriteCount = Math.max(0, tableReg.pendingWriteCount - 1);
    }
  });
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

export async function joinOrCreateWorkspace(
  user: User,
  requestedCode?: string | null
): Promise<JoinedWorkspaceResult> {
  const uid = user.uid;
  const normalizedRequested = requestedCode ? normalizeWorkspaceCode(requestedCode) : '';
  const workspaceId = isValidWorkspaceCode(normalizedRequested)
    ? normalizedRequested
    : defaultWorkspaceCodeForUser(uid);

  const userPath = `users/${uid}`;
  const workspacePath = `workspaces/${workspaceId}`;
  const memberPath = `workspaces/${workspaceId}/members/${uid}`;

  const email = clampStr(user.email || `${uid}@users.local`, 254);
  const displayName = clampStr(user.displayName || email.split('@')[0] || 'Pengguna', 120);

  // 1. Ensure user profile (strictly isolated PII)
  try {
    const userRef = doc(db, 'users', uid);
    const userSnap = await getDoc(userRef);
    const isAdmin = Boolean(
      user.emailVerified && user.email && user.email.toLowerCase() === BOOTSTRAP_ADMIN_EMAIL
    );

    if (!userSnap.exists()) {
      await setDoc(userRef, {
        uid,
        email,
        displayName,
        role: isAdmin ? 'admin' : 'user',
        createdAt: serverTimestamp(),
        updatedAt: serverTimestamp(),
      });
    } else {
      const existingUser = userSnap.data();
      if (existingUser?.email !== email || existingUser?.displayName !== displayName) {
        await updateDoc(userRef, {
          email,
          displayName,
          updatedAt: serverTimestamp(),
        });
      }
    }
  } catch (error) {
    handleFirestoreError(error, OperationType.WRITE, userPath);
  }

  // 2. Ensure parent workspace document (Master Gate)
  let isNewWorkspace = false;
  let needsSeed = false;
  let role: WorkspaceRole = 'member';

  try {
    const wsRef = doc(db, 'workspaces', workspaceId);
    const wsSnap = await getDoc(wsRef);
    if (!wsSnap.exists()) {
      await setDoc(wsRef, {
        ownerId: uid,
        name: clampStr(`Ruang Kerja ${workspaceId}`, 120),
        joinMode: 'open',
        initialized: false,
        createdAt: serverTimestamp(),
        updatedAt: serverTimestamp(),
      });
      isNewWorkspace = true;
      needsSeed = true;
      role = 'owner';
    } else {
      const wsData = wsSnap.data();
      const isOwner = wsData?.ownerId === uid;
      role = isOwner ? 'owner' : 'member';
      if (!isOwner && wsData?.joinMode === 'closed') {
        throw new Error(`Ruang kerja ${workspaceId} sedang dikunci oleh pemiliknya.`);
      }
      if (isOwner && wsData?.joinMode !== 'open' && wsData?.joinMode !== 'closed') {
        await updateDoc(wsRef, {
          joinMode: 'open',
          updatedAt: serverTimestamp(),
        });
      }
      if (isOwner && wsData?.initialized !== true) {
        needsSeed = true;
      }
    }
  } catch (error) {
    handleFirestoreError(error, OperationType.WRITE, workspacePath);
  }

  // 3. Enroll caller in /workspaces/{workspaceId}/members/{uid} (zero PII)
  try {
    const memberRef = doc(db, 'workspaces', workspaceId, 'members', uid);
    const memberSnap = await getDoc(memberRef);
    if (!memberSnap.exists()) {
      await setDoc(memberRef, {
        uid,
        workspaceId,
        role,
        displayName,
        joinedAt: serverTimestamp(),
        updatedAt: serverTimestamp(),
      });
    } else if (memberSnap.data()?.displayName !== displayName) {
      await updateDoc(memberRef, {
        displayName,
        updatedAt: serverTimestamp(),
      });
    }
  } catch (error) {
    handleFirestoreError(error, OperationType.WRITE, memberPath);
  }

  // 4. Seed initial operational records once on workspace creation using compact table_chunks (6 docs = 1 batch!)
  if (needsSeed) {
    const seeded = runAllAutoSyncs(structuredClone(INITIAL_APP_STATE));
    const existingByTable = await fetchExistingChunkIdsByTable(workspaceId);
    await Promise.all(
      TABLE_KEYS.map((tk) => writeTableChunks(workspaceId, uid, tk, seeded[tk], existingByTable[tk]))
    );

    try {
      await updateDoc(doc(db, 'workspaces', workspaceId), {
        initialized: true,
        updatedAt: serverTimestamp(),
      });
    } catch (error) {
      handleFirestoreError(error, OperationType.UPDATE, workspacePath);
    }
  }

  saveWorkspaceCode(workspaceId);
  setWorkspaceCodeInUrl(workspaceId);

  return { workspaceId, role, isNewWorkspace };
}

export async function uploadStateToWorkspace(
  workspaceId: string,
  ownerUid: string,
  localState: AppStatePayload
): Promise<number> {
  const normalized = runAllAutoSyncs(structuredClone(localState));
  const existingByTable = await fetchExistingChunkIdsByTable(workspaceId);

  await Promise.all(
    TABLE_KEYS.map((tk) =>
      writeTableChunks(workspaceId, ownerUid, tk, normalized[tk], existingByTable[tk])
    )
  );

  return (
    normalized.itrRecords.length +
    normalized.itrGpsRecords.length +
    normalized.itrReportRecords.length +
    normalized.itrReportGpsRecords.length +
    normalized.soReportRecords.length +
    normalized.soGpsReportRecords.length +
    normalized.soWholesaleYunaRecords.length +
    normalized.soWholesaleGpsRecords.length +
    normalized.intercompanyReportRecords.length +
    normalized.itrListRecords.length +
    normalized.stores.length
  );
}

// ============================================================================
// Legacy 1-Row-Per-Doc Read-Only Fallback Mappers (for pre-chunk workspaces)
// ============================================================================
function docToDeliveryFields(d: DocumentData): DeliveryTrackingFields {
  return {
    departureTime: clampStr(d.departureTime, 64),
    kmReadingDeparture: clampStr(d.kmReadingDeparture, 64),
    placeOfDeparture: clampStr(d.placeOfDeparture, 160),
    arivelTime: clampStr(d.arivelTime, 64),
    kmReadingArrival: clampStr(d.kmReadingArrival, 64),
    placeOfArrival: clampStr(d.placeOfArrival, 160),
    storeEmpOrPax: clampStr(d.storeEmpOrPax, 160),
    signature: clampStr(d.signature, 120),
    drDate: clampStr(d.drDate, 64),
    dnNumber: clampStr(d.dnNumber, 80),
    deliveryBrand: clampStr(d.deliveryBrand, 120),
    hsf: clampStr(d.hsf, 80),
    numOfItems: clampStr(d.numOfItems, 64),
    numOfPcs: clampStr(d.numOfPcs, 64),
    amount: clampStr(d.amount, 80),
    deliverySpacer: clampStr(d.deliverySpacer, 80),
    awb: clampStr(d.awb, 120),
    dateDelivery: clampStr(d.dateDelivery, 64),
    driver: clampStr(d.driver, 120),
    policeNum: clampStr(d.policeNum, 64),
    dateReceived: clampStr(d.dateReceived, 64),
    received: clampStr(d.received, 120),
  };
}

function docToItr(id: string, d: DocumentData): ITRRecord {
  return {
    id,
    rowNo: safeNum(d.rowNo),
    prepare: clampStr(d.prepare, 120),
    filter: clampStr(d.filter, 160),
    storeName: clampStr(d.storeName, 200),
    dateCopy: clampStr(d.dateCopy, 64),
    datePicking: clampStr(d.datePicking, 64),
    postingDate: clampStr(d.postingDate, 64),
    dateOfUpdate: clampStr(d.dateOfUpdate, 64),
    dueDate: clampStr(d.dueDate, 64),
    generationTime: clampStr(d.generationTime, 64),
    brand: clampStr(d.brand, 120),
    ...docToDeliveryFields(d),
    itrNumber: clampStr(d.itrNumber, 80),
    itrDate: clampStr(d.itrDate, 64),
    reason: clampStr(d.reason, 160),
    fromWarehouse: clampStr(d.fromWarehouse, 80),
    toWarehouse: clampStr(d.toWarehouse, 80),
    customerVendorCode: clampStr(d.customerVendorCode, 160),
    itrQty: safeNum(d.itrQty),
    totalQty: safeNum(d.totalQty),
    toNumber: clampStr(d.toNumber, 80),
    iReapToDocNumber: clampStr(d.iReapToDocNumber, 120),
    toStatusCancel: clampStr(d.toStatusCancel, 32),
    tOutDate: clampStr(d.tOutDate, 64),
    tOutQty: safeNum(d.tOutQty),
    tInNumber: clampStr(d.tInNumber, 80),
    iReapTInDocNumber: clampStr(d.iReapTInDocNumber, 120),
    tInStatusCancel: clampStr(d.tInStatusCancel, 32),
    tInDate: clampStr(d.tInDate, 64),
    tInQty: safeNum(d.tInQty),
    status: safeStatus(d.status),
    remarks: clampStr(d.remarks, 500),
    toRemarks: clampStr(d.toRemarks, 500),
    creationTimeInclSecs: clampStr(d.creationTimeInclSecs, 64),
    updateFullTime: clampStr(d.updateFullTime, 64),
    cancelationDate: clampStr(d.cancelationDate, 64),
    creationDate: clampStr(d.creationDate, 64),
    dateOfReporting: clampStr(d.dateOfReporting, 64),
    documentDate: clampStr(d.documentDate, 64),
    updatedAt: timestampToIso(d.updatedAt),
  };
}

function docToItrReport(id: string, d: DocumentData): ITRReportRecord {
  return {
    id,
    rowNo: safeNum(d.rowNo),
    brand: clampStr(d.brand, 120),
    itrNumber: clampStr(d.itrNumber, 80),
    itrStatus: safeStatus(d.itrStatus),
    itrDate: clampStr(d.itrDate, 64),
    fromWh: clampStr(d.fromWh, 80),
    toWh: clampStr(d.toWh, 80),
    reason: clampStr(d.reason, 160),
    itrQty: safeNum(d.itrQty),
    toNumber: clampStr(d.toNumber, 80),
    iReapToDocNumber: clampStr(d.iReapToDocNumber, 120),
    toStatusCancel: clampStr(d.toStatusCancel, 32),
    toDate: clampStr(d.toDate, 64),
    toQty: safeNum(d.toQty),
    tInNumber: clampStr(d.tInNumber, 80),
    iReapTInDocNumber: clampStr(d.iReapTInDocNumber, 120),
    tInStatusCancel: clampStr(d.tInStatusCancel, 32),
    tInDate: clampStr(d.tInDate, 64),
    tInQty: safeNum(d.tInQty),
    itrRemarks: clampStr(d.itrRemarks, 500),
    toRemarks: clampStr(d.toRemarks, 500),
    updatedAt: timestampToIso(d.updatedAt),
  };
}

function docToPoReport(id: string, d: DocumentData): PoReportRecord {
  return {
    id,
    rowNo: safeNum(d.rowNo),
    prepare: clampStr(d.prepare, 120),
    filter: clampStr(d.filter, 160),
    storeName: clampStr(d.storeName, 200),
    dateCopy: clampStr(d.dateCopy, 64),
    datePicking: clampStr(d.datePicking, 64),
    postingDate: clampStr(d.postingDate, 64),
    dateOfUpdate: clampStr(d.dateOfUpdate, 64),
    dueDate: clampStr(d.dueDate, 64),
    generationTime: clampStr(d.generationTime, 64),
    brand: clampStr(d.brand, 120),
    ...docToDeliveryFields(d),
    storeCode: clampStr(d.storeCode, 80),
    customerVendorCode: clampStr(d.customerVendorCode, 160),
    poGps: clampStr(d.poGps, 80),
    poStatus: clampStr(d.poStatus, 40),
    poStatusCancel: clampStr(d.poStatusCancel, 32),
    poDate: clampStr(d.poDate, 64),
    poQty: safeNum(d.poQty),
    poRemarks: clampStr(d.poRemarks, 500),
    soYuna: clampStr(d.soYuna, 80),
    soStatus: clampStr(d.soStatus, 40),
    soStatusCancel: clampStr(d.soStatusCancel, 32),
    soDate: clampStr(d.soDate, 64),
    soQty: safeNum(d.soQty),
    soRemarks: clampStr(d.soRemarks, 500),
    doYuna: clampStr(d.doYuna, 80),
    doStatus: clampStr(d.doStatus, 40),
    doStatusCancel: clampStr(d.doStatusCancel, 32),
    doDate: clampStr(d.doDate, 64),
    doQty: safeNum(d.doQty),
    doRemarks: clampStr(d.doRemarks, 500),
    grpoGps: clampStr(d.grpoGps, 80),
    grpoStatus: clampStr(d.grpoStatus, 40),
    grpoStatusCancel: clampStr(d.grpoStatusCancel, 32),
    grpoDate: clampStr(d.grpoDate, 64),
    grpoQty: safeNum(d.grpoQty),
    grpoRemarks: clampStr(d.grpoRemarks, 500),
    toNumber: clampStr(d.toNumber, 80),
    toDate: clampStr(d.toDate, 64),
    toQty: safeNum(d.toQty),
    tiNumber: clampStr(d.tiNumber, 80),
    iReapTiDocNumber: clampStr(d.iReapTiDocNumber, 120),
    tiDate: clampStr(d.tiDate, 64),
    tiQty: safeNum(d.tiQty),
    toReturNumber: clampStr(d.toReturNumber, 80),
    iReapToReturDocNumber: clampStr(d.iReapToReturDocNumber, 120),
    toReturDate: clampStr(d.toReturDate, 64),
    toReturQty: safeNum(d.toReturQty),
    reason: clampStr(d.reason, 160),
    tiReturNumber: clampStr(d.tiReturNumber, 80),
    tiReturDate: clampStr(d.tiReturDate, 64),
    tiReturQty: safeNum(d.tiReturQty),
    updatedAt: timestampToIso(d.updatedAt),
  };
}

function docToItrList(id: string, d: DocumentData): ItrListRecord {
  return {
    id,
    rowNo: safeNum(d.rowNo),
    dateCopy: clampStr(d.dateCopy, 64),
    documentNumber: clampStr(d.documentNumber, 80),
    postingDate: clampStr(d.postingDate, 64),
    dateOfUpdate: clampStr(d.dateOfUpdate, 64),
    dueDate: clampStr(d.dueDate, 64),
    generationTime: clampStr(d.generationTime, 64),
    filter: clampStr(d.filter, 160),
    toWarehouseCode: clampStr(d.toWarehouseCode, 80),
    storeName: clampStr(d.storeName, 200),
    customerVendorCode: clampStr(d.customerVendorCode, 80),
    totalQuantity: safeNum(d.totalQuantity),
    remarks: clampStr(d.remarks, 500),
    documentStatus: clampStr(d.documentStatus, 40),
    updatedAt: timestampToIso(d.updatedAt),
  };
}

function docToStore(id: string, d: DocumentData): StoreItem {
  return {
    id,
    warehouseCode: clampStr(d.warehouseCode, 80),
    warehouseName: clampStr(d.warehouseName, 200),
    street: clampStr(d.street, 300),
    block: clampStr(d.block, 120),
    zipCode: clampStr(d.zipCode, 40),
    city: clampStr(d.city, 120),
    county: clampStr(d.county, 120),
    country: clampStr(d.country, 80),
    state: clampStr(d.state, 120),
    location: clampStr(d.location, 160),
    buildingFloorRoom: clampStr(d.buildingFloorRoom, 160),
    defaultBinInternalNumber: clampStr(d.defaultBinInternalNumber, 80),
    inactive: clampStr(d.inactive, 32),
    warehouseType: clampStr(d.warehouseType, 80),
    taxOffice: clampStr(d.taxOffice, 120),
    addressName2: clampStr(d.addressName2, 200),
    addressName3: clampStr(d.addressName3, 200),
    businessPartnerCode: clampStr(d.businessPartnerCode, 80),
    storePhoneNumber: clampStr(d.storePhoneNumber, 64),
    closeDate1: clampStr(d.closeDate1, 64),
    closeDate2: clampStr(d.closeDate2, 64),
    sqm: clampStr(d.sqm, 40),
    staff: clampStr(d.staff, 40),
    openStore: clampStr(d.openStore, 64),
    conceptStore: clampStr(d.conceptStore, 120),
    channel: clampStr(d.channel, 80),
    creationDateHistory: clampStr(d.creationDateHistory, 64),
  };
}

export interface WorkspaceListenerCallbacks {
  onPatch: (patch: Partial<AppStatePayload>, readyKeys: TableKey[]) => void;
  onCustomizationChange?: (config: AppCustomization | null) => void;
  onActiveSessionsChange: (count: number) => void;
  onError: (err: Error) => void;
}

const CUSTOMIZATION_CHUNK_DOC_ID = 'appCustomization__c0000';
const MAX_CUSTOMIZATION_BYTES = 440_000;

export async function writeAppCustomizationChunk(
  workspaceId: string,
  callerUid: string,
  config: AppCustomization
): Promise<void> {
  const normalized = normalizeAppCustomization(config);
  const payload = JSON.stringify(normalized);
  if (utf8ByteLength(payload) > MAX_CUSTOMIZATION_BYTES) {
    throw new Error(
      'Ukuran konfigurasi & tabel kustom melebihi batas satu dokumen cloud (440 KB). Kurangi baris atau buat tabel lebih ringkas.'
    );
  }

  const reg = getOrCreateWorkspaceRegistry(workspaceId);
  const chunkRef = doc(db, 'workspaces', workspaceId, 'table_chunks', CUSTOMIZATION_CHUNK_DOC_ID);
  let exists = reg.hasCustomizationChunk;
  if (!exists && !reg.syncedFromServer) {
    try {
      const snap = await getDoc(chunkRef);
      exists = snap.exists();
    } catch {
      exists = false;
    }
  }

  const updatePayload = {
    rowCount: 1,
    encoding: TABLE_CHUNK_ENCODING,
    payload,
    updatedAt: serverTimestamp(),
  };

  const createPayload = {
    ownerId: callerUid,
    workspaceId,
    tableKey: 'appCustomization',
    chunkIndex: 0,
    rowCount: 1,
    encoding: TABLE_CHUNK_ENCODING,
    payload,
    createdAt: serverTimestamp(),
    updatedAt: serverTimestamp(),
  };

  let lastOp = exists ? OperationType.UPDATE : OperationType.CREATE;
  try {
    if (exists) {
      try {
        await updateDoc(chunkRef, updatePayload);
      } catch (updateErr) {
        const code = (updateErr as { code?: string })?.code ?? '';
        if (code === 'not-found' || String(updateErr).includes('No document to update')) {
          lastOp = OperationType.CREATE;
          await setDoc(chunkRef, createPayload);
        } else {
          throw updateErr;
        }
      }
    } else {
      try {
        await setDoc(chunkRef, createPayload);
      } catch (createErr) {
        const code = (createErr as { code?: string })?.code ?? '';
        if (code === 'already-exists' || code === 'permission-denied') {
          const snap = await getDoc(chunkRef).catch(() => null);
          if (snap?.exists()) {
            lastOp = OperationType.UPDATE;
            await updateDoc(chunkRef, updatePayload);
          } else {
            throw createErr;
          }
        } else {
          throw createErr;
        }
      }
    }
    reg.hasCustomizationChunk = true;
    reg.lastCustomizationPayload = payload;
  } catch (err) {
    handleFirestoreError(
      err,
      lastOp,
      `workspaces/${workspaceId}/table_chunks/${CUSTOMIZATION_CHUNK_DOC_ID}`
    );
  }
}

export function subscribeWorkspaceCollections(
  workspaceId: string,
  ownerUid: string,
  sessionId: string,
  callbacks: WorkspaceListenerCallbacks
): () => void {
  const unsubs: Unsubscribe[] = [];
  const safeSessionId = sanitizeDocId(sessionId, 'ses');
  const reg = getOrCreateWorkspaceRegistry(workspaceId);
  reg.syncedFromServer = false;

  const safeErrorHandler = (colPath: string) => (err: unknown) => {
    try {
      handleFirestoreError(err, OperationType.LIST, colPath);
    } catch (wrapped) {
      callbacks.onError(wrapped instanceof Error ? wrapped : new Error(String(wrapped)));
    }
  };

  // Register live presence session for this connected user/device
  const sessionRef = doc(db, 'workspaces', workspaceId, 'sessions', safeSessionId);
  void setDoc(sessionRef, {
    ownerId: ownerUid,
    workspaceId,
    clientLabel: clampStr(typeof navigator !== 'undefined' ? navigator.platform || 'Web' : 'Web', 80),
    createdAt: serverTimestamp(),
    updatedAt: serverTimestamp(),
  }).catch(() => {
    // Non-fatal presence error
  });

  const heartbeatTimer = setInterval(() => {
    if (typeof document !== 'undefined' && document.hidden) return;
    void updateDoc(sessionRef, {
      clientLabel: clampStr(typeof navigator !== 'undefined' ? navigator.platform || 'Web' : 'Web', 80),
      updatedAt: serverTimestamp(),
    }).catch(() => {
      // Ignore transient heartbeat errors
    });
  }, 120000);

  let chunkSnapshotReady = false;
  const legacyBuffer: Partial<AppStatePayload> = {};
  const legacyReady = new Set<TableKey>();
  const legacyUnsubs = new Map<TableKey, Unsubscribe>();

  // 1. Primary high-speed listener: compact `table_chunks` (covers all 6 tables in 1 listener!)
  const chunksColPath = `workspaces/${workspaceId}/table_chunks`;
  const chunksQuery = query(
    collection(db, 'workspaces', workspaceId, 'table_chunks'),
    where('workspaceId', '==', workspaceId)
  );
  unsubs.push(
    onSnapshot(
      chunksQuery,
      (snap) => {
        const grouped: Record<TableKey, Array<{ docId: string; chunkIndex: number; payload: string }>> = {
          itrRecords: [],
          itrGpsRecords: [],
          itrReportRecords: [],
          itrReportGpsRecords: [],
          soReportRecords: [],
          soGpsReportRecords: [],
          soWholesaleYunaRecords: [],
          soWholesaleGpsRecords: [],
          intercompanyReportRecords: [],
          itrListRecords: [],
          stores: [],
        };

        let customDocPayload: string | null = null;

        for (const d of snap.docs) {
          const data = d.data();
          const tk = data.tableKey;
          if (tk === 'appCustomization') {
            customDocPayload = typeof data.payload === 'string' ? data.payload : '{}';
            continue;
          }
          if (!isTableKey(tk)) continue;
          const chunkIndex = typeof data.chunkIndex === 'number' ? data.chunkIndex : 0;
          const payload = typeof data.payload === 'string' ? data.payload : '[]';
          grouped[tk].push({ docId: d.id, chunkIndex, payload });
        }

        const firstChunkSnap = !chunkSnapshotReady;
        chunkSnapshotReady = true;
        reg.syncedFromServer = true;

        const hasCustomDoc = customDocPayload !== null;
        const customChanged =
          firstChunkSnap ||
          reg.hasCustomizationChunk !== hasCustomDoc ||
          reg.lastCustomizationPayload !== customDocPayload;
        reg.hasCustomizationChunk = hasCustomDoc;
        reg.lastCustomizationPayload = customDocPayload;
        if (customChanged && callbacks.onCustomizationChange) {
          if (customDocPayload !== null) {
            try {
              const parsed = JSON.parse(customDocPayload);
              callbacks.onCustomizationChange(normalizeAppCustomization(parsed));
            } catch {
              callbacks.onCustomizationChange(null);
            }
          } else {
            callbacks.onCustomizationChange(null);
          }
        }

        const patch: Partial<AppStatePayload> = {};
        const readyKeys: TableKey[] = [];

        for (const tk of TABLE_KEYS) {
          const docs = grouped[tk];
          const tableReg = reg.tables[tk];

          // Skip intermediate partial snapshot echoes while a multi-batch chunk upload is in flight
          // so we don't wipe optimistic UI state or redundantly re-decode 30k+ rows mid-upload
          if (!firstChunkSnap && tableReg.pendingWriteCount > 0) {
            continue;
          }

          if (docs.length > 0) {
            docs.sort((a, b) => a.chunkIndex - b.chunkIndex);
            tableReg.hasChunkStorage = true;

            // Detach legacy listener for this table once chunk storage is authoritative
            const legUnsub = legacyUnsubs.get(tk);
            if (legUnsub) {
              legUnsub();
              legacyUnsubs.delete(tk);
            }

            const prevCacheByDoc = new Map<string, CachedChunkEntry>();
            for (const entry of tableReg.chunksByIndex.values()) {
              prevCacheByDoc.set(entry.docId, entry);
            }

            const nextKnownIds = new Set<string>();
            const nextChunksByIndex = new Map<number, CachedChunkEntry>();
            let changed = firstChunkSnap || docs.length !== tableReg.chunksByIndex.size;

            for (const d of docs) {
              nextKnownIds.add(d.docId);
              const cached = prevCacheByDoc.get(d.docId);
              if (cached && cached.payload === d.payload && cached.chunkIndex === d.chunkIndex) {
                nextChunksByIndex.set(d.chunkIndex, cached);
              } else {
                const decodedRows = decodeTableChunk(tk, d.payload) as unknown[];
                nextChunksByIndex.set(d.chunkIndex, {
                  docId: d.docId,
                  chunkIndex: d.chunkIndex,
                  payload: d.payload,
                  rows: decodedRows,
                });
                changed = true;
              }
            }

            tableReg.knownChunkIds = nextKnownIds;
            tableReg.chunksByIndex = nextChunksByIndex;
            if (changed) {
              rebuildRowIndex(tableReg);
              const assembled: unknown[] = [];
              for (const d of docs) {
                const entry = nextChunksByIndex.get(d.chunkIndex);
                if (entry) {
                  for (let i = 0; i < entry.rows.length; i += 1) {
                    assembled.push(entry.rows[i]);
                  }
                }
              }
              const normalizedRows =
                tk === 'itrRecords' || tk === 'itrGpsRecords'
                  ? applyDeliveryBrandRule(assembled as ITRRecord[])
                  : tk === 'soReportRecords' || tk === 'soGpsReportRecords'
                    ? applyDeliveryBrandRule(assembled as PoReportRecord[])
                    : assembled;
              (patch as Record<string, unknown>)[tk] = normalizedRows;
              readyKeys.push(tk);
            }
          } else {
            tableReg.knownChunkIds.clear();
            tableReg.chunksByIndex.clear();
            tableReg.rowIdToChunkIndex.clear();
            tableReg.hasChunkStorage = false;
            if (firstChunkSnap && legacyReady.has(tk)) {
              (patch as Record<string, unknown>)[tk] = legacyBuffer[tk];
              readyKeys.push(tk);
            } else if (firstChunkSnap && tk === 'itrGpsRecords') {
              (patch as Record<string, unknown>)[tk] = structuredClone(SEED_ITR_GPS_RECORDS);
              readyKeys.push(tk);
            } else if (firstChunkSnap && tk === 'itrReportGpsRecords') {
              (patch as Record<string, unknown>)[tk] = structuredClone(SEED_ITR_REPORT_GPS_RECORDS);
              readyKeys.push(tk);
            } else if (firstChunkSnap && tk === 'soGpsReportRecords') {
              (patch as Record<string, unknown>)[tk] = structuredClone(SEED_SO_GPS_REPORT_RECORDS);
              readyKeys.push(tk);
            } else if (firstChunkSnap && tk === 'soWholesaleYunaRecords') {
              (patch as Record<string, unknown>)[tk] = structuredClone(SEED_SO_WHOLESALE_YUNA_RECORDS);
              readyKeys.push(tk);
            } else if (firstChunkSnap && tk === 'soWholesaleGpsRecords') {
              (patch as Record<string, unknown>)[tk] = structuredClone(SEED_SO_WHOLESALE_GPS_RECORDS);
              readyKeys.push(tk);
            }
          }
        }

        if (readyKeys.length > 0) {
          callbacks.onPatch(patch, readyKeys);
        }
      },
      safeErrorHandler(chunksColPath)
    )
  );

  // 2. Read-only legacy fallback listeners (automatically detached for any table migrated to table_chunks)
  const subLegacyCollection = <T>(
    colName: WorkspaceCollectionName,
    stateKey: TableKey,
    mapper: (id: string, data: DocumentData) => T,
    sorter?: (a: T, b: T) => number
  ) => {
    const colPath = `workspaces/${workspaceId}/${colName}`;
    const q = query(
      collection(db, 'workspaces', workspaceId, colName),
      where('workspaceId', '==', workspaceId)
    );
    const unsub = onSnapshot(
      q,
      (snap) => {
        if (reg.tables[stateKey].hasChunkStorage) return;
        const rawItems = snap.docs.map((d) => mapper(d.id, d.data()));
        if (sorter) rawItems.sort(sorter);
        const items =
          stateKey === 'itrRecords'
            ? applyDeliveryBrandRule(rawItems as unknown as ITRRecord[])
            : stateKey === 'soReportRecords'
              ? applyDeliveryBrandRule(rawItems as unknown as PoReportRecord[])
              : rawItems;
        (legacyBuffer as Record<string, unknown>)[stateKey] = items;
        legacyReady.add(stateKey);
        if (chunkSnapshotReady && !reg.tables[stateKey].hasChunkStorage) {
          callbacks.onPatch({ [stateKey]: items } as Partial<AppStatePayload>, [stateKey]);
        }
      },
      safeErrorHandler(colPath)
    );
    legacyUnsubs.set(stateKey, unsub);
    unsubs.push(unsub);
  };

  subLegacyCollection('itr_records', 'itrRecords', docToItr, (a, b) => a.rowNo - b.rowNo);
  subLegacyCollection(
    'itr_report_records',
    'itrReportRecords',
    docToItrReport,
    (a, b) => a.rowNo - b.rowNo
  );
  subLegacyCollection(
    'so_report_records',
    'soReportRecords',
    docToPoReport,
    (a, b) => a.rowNo - b.rowNo
  );
  subLegacyCollection(
    'intercompany_report_records',
    'intercompanyReportRecords',
    docToPoReport,
    (a, b) => a.rowNo - b.rowNo
  );
  subLegacyCollection(
    'itr_list_records',
    'itrListRecords',
    docToItrList,
    (a, b) => a.rowNo - b.rowNo
  );
  subLegacyCollection('stores', 'stores', docToStore, (a, b) =>
    a.warehouseCode.localeCompare(b.warehouseCode)
  );

  // 3. Live connected team sessions count (non-fatal presence counter)
  const sessionsQuery = query(
    collection(db, 'workspaces', workspaceId, 'sessions'),
    where('workspaceId', '==', workspaceId)
  );
  unsubs.push(
    onSnapshot(
      sessionsQuery,
      (snap) => {
        const cutoff = Date.now() - 4 * 60 * 1000;
        let active = 0;
        for (const d of snap.docs) {
          const updatedIso = timestampToIso(d.data().updatedAt);
          if (new Date(updatedIso).getTime() >= cutoff || d.id === safeSessionId) {
            active += 1;
          }
        }
        callbacks.onActiveSessionsChange(Math.max(1, active));
      },
      (err) => {
        console.warn('Presence listener warning:', err);
      }
    )
  );

  return () => {
    clearInterval(heartbeatTimer);
    for (const unsub of unsubs) unsub();
    for (const unsub of legacyUnsubs.values()) unsub();
    legacyUnsubs.clear();
    void deleteDoc(sessionRef).catch(() => {
      // Best-effort cleanup on unmount
    });
  };
}

export function getSeedRecordsForCollection(col: WorkspaceCollectionName): unknown[] {
  switch (col) {
    case 'itr_records':
      return structuredClone(SEED_ITR_RECORDS);
    case 'itr_gps_records':
      return structuredClone(SEED_ITR_GPS_RECORDS);
    case 'itr_report_records':
      return structuredClone(SEED_ITR_REPORT_RECORDS);
    case 'itr_report_gps_records':
      return structuredClone(SEED_ITR_REPORT_GPS_RECORDS);
    case 'so_report_records':
      return structuredClone(SEED_SO_REPORT_RECORDS);
    case 'so_gps_report_records':
      return structuredClone(SEED_SO_GPS_REPORT_RECORDS);
    case 'so_wholesale_yuna_records':
      return structuredClone(SEED_SO_WHOLESALE_YUNA_RECORDS);
    case 'so_wholesale_gps_records':
      return structuredClone(SEED_SO_WHOLESALE_GPS_RECORDS);
    case 'intercompany_report_records':
      return structuredClone(SEED_INTERCOMPANY_REPORT_RECORDS);
    case 'itr_list_records':
      return structuredClone(SEED_ITR_LIST_RECORDS);
    case 'stores':
      return structuredClone(SEED_STORES);
    default:
      return [];
  }
}
