import { useCallback, useEffect, useRef, useState } from 'react';
import { INITIAL_APP_STATE } from '../data/seedData';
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
} from '../utils/transferLogic';
import { useAuth } from '../contexts/AuthContext';
import {
  appendTableChunks,
  getSavedWorkspaceCode,
  getSeedRecordsForCollection,
  getWorkspaceCodeFromUrl,
  isValidWorkspaceCode,
  joinOrCreateWorkspace,
  normalizeWorkspaceCode,
  saveWorkspaceCode,
  setWorkspaceCodeInUrl,
  subscribeWorkspaceCollections,
  updateRowsInChunks,
  uploadStateToWorkspace,
  writeAppCustomizationChunk,
  writeTableChunks,
  type ChunkWriteProgressCallback,
  type WorkspaceRole,
} from '../lib/firestoreStore';
import type { LocalDataSummary } from '../components/CloudSyncModal';
import { safeNum, safeStatus, sanitizeDocId } from '../lib/firestoreSanitize';
import { normalizeRecordsScientificNumbers } from '../utils/excelNumberText';
import {
  encodeTableRowsCompactPayload,
  TABLE_CHUNK_ENCODING,
  TABLE_KEYS,
  type TableKey,
} from '../lib/tableChunkCodec';
import {
  createDefaultAppCustomization,
  hasCustomizationEdits,
  normalizeAppCustomization,
  pickNewerCustomization,
  type AppCustomization,
} from '../types/customization';
import type {
  AppStatePayload,
  ITRRecord,
  ITRReportRecord,
  ItrListRecord,
  PoReportRecord,
  SoWholesaleRecord,
  StoreItem,
} from '../types/transfer';

const CUSTOMIZATION_STORAGE_KEY = 'itr_app_customization_v1';

function readLocalCachedCustomization(): AppCustomization {
  if (typeof window === 'undefined') return createDefaultAppCustomization();
  try {
    const raw = window.localStorage.getItem(CUSTOMIZATION_STORAGE_KEY);
    if (!raw) return createDefaultAppCustomization();
    return normalizeAppCustomization(JSON.parse(raw));
  } catch {
    return createDefaultAppCustomization();
  }
}

function writeLocalCachedCustomization(config: AppCustomization): void {
  if (typeof window === 'undefined') return;
  try {
    window.localStorage.setItem(CUSTOMIZATION_STORAGE_KEY, JSON.stringify(config));
  } catch {
    // Ignore restricted iframe storage errors
  }
}

export interface RealtimeSyncState {
  connected: boolean;
  activeClients: number;
  lastMessage: string;
  mode: 'cloud' | 'local';
  workspaceCode: string | null;
  workspaceRole: WorkspaceRole | null;
}

export interface CloudSaveProgress {
  active: boolean;
  label: string;
  done: number;
  total: number;
  error?: string;
}

const GZIP_UPLOAD_THRESHOLD_BYTES = 32_768;
const BACKGROUND_CLOUD_IMPORT_ROW_THRESHOLD = 2_500;

async function encodeFetchJsonBody(
  jsonStr: string
): Promise<{ body: BodyInit; compressed: boolean }> {
  if (
    jsonStr.length > GZIP_UPLOAD_THRESHOLD_BYTES &&
    typeof CompressionStream === 'function' &&
    typeof Blob === 'function' &&
    typeof Response === 'function'
  ) {
    try {
      const stream = new Blob([jsonStr]).stream().pipeThrough(new CompressionStream('gzip'));
      const compressedBlob = await new Response(stream).blob();
      if (compressedBlob.size > 0 && compressedBlob.size < jsonStr.length) {
        return { body: compressedBlob, compressed: true };
      }
    } catch {
      // Fallback to plain JSON string if browser stream compression fails
    }
  }
  return { body: jsonStr, compressed: false };
}

function summarizeState(payload: AppStatePayload): LocalDataSummary {
  const itrCount = payload.itrRecords.length;
  const itrGpsCount = payload.itrGpsRecords?.length ?? 0;
  const reportCount = payload.itrReportRecords.length;
  const reportGpsCount = payload.itrReportGpsRecords?.length ?? 0;
  const soCount = payload.soReportRecords.length;
  const soGpsCount = payload.soGpsReportRecords?.length ?? 0;
  const soWholesaleYunaCount = payload.soWholesaleYunaRecords?.length ?? 0;
  const soWholesaleGpsCount = payload.soWholesaleGpsRecords?.length ?? 0;
  const intercompanyCount = payload.intercompanyReportRecords.length;
  const itrListCount = payload.itrListRecords.length;
  const storeCount = payload.stores.length;
  const totalCount =
    itrCount +
    itrGpsCount +
    reportCount +
    reportGpsCount +
    soCount +
    soGpsCount +
    soWholesaleYunaCount +
    soWholesaleGpsCount +
    intercompanyCount +
    itrListCount +
    storeCount;
  return {
    itrCount,
    itrGpsCount,
    reportCount,
    reportGpsCount,
    soCount,
    soGpsCount,
    soWholesaleYunaCount,
    soWholesaleGpsCount,
    intercompanyCount,
    itrListCount,
    storeCount,
    totalCount,
  };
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

function generateClientId(): string {
  if (typeof crypto !== 'undefined' && typeof crypto.randomUUID === 'function') {
    return crypto.randomUUID();
  }
  return `cli-${Date.now()}-${Math.random().toString(36).slice(2, 10)}`;
}

let idSequence = 0;
function makeBatchRowId(prefix: string, batchStamp: string, idx: number): string {
  idSequence = (idSequence + 1) % 100000;
  return `${prefix}_${batchStamp}_${idx}_${idSequence.toString(36)}`;
}

export function useRealtimeTransfers() {
  const { user, authReady } = useAuth();

  const [invitedWorkspaceCode] = useState<string | null>(() => getWorkspaceCodeFromUrl());
  const [requestedWorkspaceCode, setRequestedWorkspaceCode] = useState<string | null>(
    () => getWorkspaceCodeFromUrl() || getSavedWorkspaceCode()
  );
  const [workspaceCode, setWorkspaceCode] = useState<string | null>(null);
  const [workspaceRole, setWorkspaceRole] = useState<WorkspaceRole | null>(null);
  const [switchingWorkspace, setSwitchingWorkspace] = useState<boolean>(false);
  const [uploadingToCloud, setUploadingToCloud] = useState<boolean>(false);
  const [localSummary, setLocalSummary] = useState<LocalDataSummary>(() =>
    summarizeState(INITIAL_APP_STATE)
  );

  const [state, setState] = useState<AppStatePayload>(INITIAL_APP_STATE);
  const [customization, setCustomization] = useState<AppCustomization>(() =>
    readLocalCachedCustomization()
  );
  const [loading, setLoading] = useState<boolean>(true);
  const [readyTables, setReadyTables] = useState<Record<TableKey, boolean>>(() => {
    const initial = {} as Record<TableKey, boolean>;
    for (const key of TABLE_KEYS) initial[key] = false;
    return initial;
  });
  const [fatalError, setFatalError] = useState<Error | null>(null);
  const [cloudSaveProgress, setCloudSaveProgress] = useState<CloudSaveProgress | null>(null);
  const cloudSaveActiveCountRef = useRef<number>(0);
  const [syncInfo, setSyncInfo] = useState<RealtimeSyncState>({
    connected: false,
    activeClients: 1,
    lastMessage: 'Menghubungkan...',
    mode: 'local',
    workspaceCode: null,
    workspaceRole: null,
  });

  useEffect(() => {
    if (!cloudSaveProgress?.active || typeof window === 'undefined') return;
    const handleBeforeUnload = (e: BeforeUnloadEvent) => {
      e.preventDefault();
      e.returnValue = '';
    };
    window.addEventListener('beforeunload', handleBeforeUnload);
    return () => window.removeEventListener('beforeunload', handleBeforeUnload);
  }, [cloudSaveProgress?.active]);

  if (fatalError) {
    throw fatalError;
  }

  const stateRef = useRef<AppStatePayload>(state);
  stateRef.current = state;
  const customizationRef = useRef<AppCustomization>(customization);
  customizationRef.current = customization;

  const clientIdRef = useRef<string>(generateClientId());
  const revisionRef = useRef<number>(0);
  const workspaceIdRef = useRef<string | null>(null);
  const ownerIdRef = useRef<string | null>(null);

  const commitLocalPatch = useCallback((patch: Partial<AppStatePayload>) => {
    setState((prev) => {
      const next = { ...prev, ...patch };
      stateRef.current = next;
      return next;
    });
  }, []);

  const applyServerPayload = useCallback(
    (payload: { state?: AppStatePayload; patch?: Partial<AppStatePayload>; revision?: number }) => {
      if (typeof payload.revision === 'number') {
        if (payload.revision < revisionRef.current) return;
        revisionRef.current = payload.revision;
      }
      if (payload.state) {
        stateRef.current = payload.state;
        setState(payload.state);
      } else if (payload.patch && Object.keys(payload.patch).length > 0) {
        commitLocalPatch(payload.patch);
      }
    },
    [commitLocalPatch]
  );

  const markTablesReady = useCallback((keys: readonly TableKey[], ready: boolean) => {
    setReadyTables((prev) => {
      let changed = false;
      const next = { ...prev };
      for (const key of keys) {
        if (next[key] !== ready) {
          next[key] = ready;
          changed = true;
        }
      }
      return changed ? next : prev;
    });
  }, []);

  const fetchLocalState = useCallback(async () => {
    try {
      markTablesReady(TABLE_KEYS, false);
      const headers = { 'X-Client-Id': clientIdRef.current };
      const metaRes = await fetch('/api/state/meta', { headers });
      if (metaRes.ok) {
        if (revisionRef.current === 0) {
          const emptyState: AppStatePayload = {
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
          stateRef.current = emptyState;
          setState(emptyState);
        }
        const meta = (await metaRes.json()) as {
          revision?: number;
          activeClients?: number;
        };
        if (typeof meta.revision === 'number') {
          revisionRef.current = meta.revision;
        }
        setSyncInfo((prev) => ({
          ...prev,
          activeClients: Math.max(1, meta.activeClients || 1),
          mode: 'local',
          workspaceCode: null,
          workspaceRole: null,
        }));

        const loadTable = async (key: TableKey) => {
          const tableRes = await fetch(`/api/tables/${key}`, { headers });
          if (!tableRes.ok) throw new Error('Gagal memuat data server');
          const tableData = (await tableRes.json()) as {
            rows?: AppStatePayload[TableKey];
            revision?: number;
          };
          if (typeof tableData.revision === 'number' && tableData.revision < revisionRef.current) {
            return;
          }
          if (typeof tableData.revision === 'number') {
            revisionRef.current = Math.max(revisionRef.current, tableData.revision);
          }
          const rows = Array.isArray(tableData.rows) ? tableData.rows : [];
          normalizeRecordsScientificNumbers(rows as unknown as Array<Record<string, unknown>>);
          const nextState = { ...stateRef.current, [key]: rows } as AppStatePayload;
          stateRef.current = nextState;
          setState(nextState);
          markTablesReady([key], true);
          if (key === 'itrRecords') {
            setLoading(false);
          }
        };

        // Show the default ITR tab as soon as its rows arrive, then fill the heavier tables.
        await loadTable('itrRecords');
        await Promise.all(TABLE_KEYS.filter((key) => key !== 'itrRecords').map((key) => loadTable(key)));
        setLocalSummary(summarizeState(stateRef.current));
      } else {
        const res = await fetch('/api/state', { headers });
        if (!res.ok) throw new Error('Gagal memuat data server');
        const data = (await res.json()) as {
          state: AppStatePayload;
          revision?: number;
          activeClients: number;
        };
        if (typeof data.revision === 'number') {
          revisionRef.current = data.revision;
        }
        stateRef.current = data.state;
        setState(data.state);
        setLocalSummary(summarizeState(data.state));
        markTablesReady(TABLE_KEYS, true);
        setSyncInfo((prev) => ({
          ...prev,
          activeClients: Math.max(1, data.activeClients || 1),
          mode: 'local',
          workspaceCode: null,
          workspaceRole: null,
        }));
      }
      try {
        const custRes = await fetch('/api/customization', {
          headers: { 'X-Client-Id': clientIdRef.current },
        });
        if (custRes.ok) {
          const custData = (await custRes.json()) as { customization?: unknown };
          if (custData.customization) {
            const serverNorm = normalizeAppCustomization(custData.customization);
            const localNorm = readLocalCachedCustomization();
            const { chosen, preferLocal } = pickNewerCustomization(localNorm, serverNorm);
            customizationRef.current = chosen;
            setCustomization(chosen);
            writeLocalCachedCustomization(chosen);
            if (preferLocal) {
              // Push newer local Mode Edit changes back to server (e.g., after container restart)
              void fetch('/api/customization', {
                method: 'PUT',
                headers: {
                  'Content-Type': 'application/json',
                  'X-Client-Id': clientIdRef.current,
                },
                body: JSON.stringify({ customization: chosen }),
              }).catch(() => {
                // Non-fatal background sync
              });
            }
          }
        }
      } catch {
        // Non-fatal customization fetch
      }
    } catch {
      // Static hosts such as Vercel have no /api backend. Keep the in-memory seed
      // instead of leaving tables empty after a failed progressive load.
      if (revisionRef.current === 0) {
        const seeded = structuredClone(INITIAL_APP_STATE);
        for (const rows of Object.values(seeded)) {
          if (Array.isArray(rows)) {
            normalizeRecordsScientificNumbers(rows as unknown as Array<Record<string, unknown>>);
          }
        }
        stateRef.current = seeded;
        setState(seeded);
        setLocalSummary(summarizeState(INITIAL_APP_STATE));
      }
      markTablesReady(TABLE_KEYS, true);
    } finally {
      setLoading(false);
    }
  }, [markTablesReady]);

  const refreshLocalSummary = useCallback(async () => {
    try {
      const res = await fetch('/api/state', {
        headers: { 'X-Client-Id': clientIdRef.current },
      });
      if (!res.ok) return;
      const data = (await res.json()) as { state: AppStatePayload };
      if (data.state) {
        setLocalSummary(summarizeState(data.state));
      }
    } catch {
      // Non-fatal
    }
  }, []);

  // Switch cleanly between Cloud Firestore Real-Time (when signed in) and Local SSE (when signed out)
  useEffect(() => {
    if (!authReady) return;

    if (user) {
      let cancelled = false;
      let unsubscribeAll: (() => void) | null = null;
      const loadedKeys = new Set<keyof AppStatePayload>();

      setLoading(true);
      markTablesReady(TABLE_KEYS, false);
      setSwitchingWorkspace(true);
      setSyncInfo({
        connected: false,
        activeClients: 1,
        lastMessage: 'Menghubungkan Cloud...',
        mode: 'cloud',
        workspaceCode: requestedWorkspaceCode,
        workspaceRole: null,
      });

      void refreshLocalSummary();

      const cloudSessionId = sanitizeDocId(`${clientIdRef.current}_${Date.now()}`, 'ses');
      void joinOrCreateWorkspace(user, requestedWorkspaceCode)
        .then((joined) => {
          if (cancelled) return;
          workspaceIdRef.current = joined.workspaceId;
          ownerIdRef.current = user.uid;
          setWorkspaceCode(joined.workspaceId);
          setWorkspaceRole(joined.role);
          setSwitchingWorkspace(false);
          unsubscribeAll = subscribeWorkspaceCollections(
            joined.workspaceId,
            user.uid,
            cloudSessionId,
            {
              onPatch: (patch, readyKeys) => {
                if (cancelled) return;
                for (const key of readyKeys) {
                  loadedKeys.add(key);
                }
                commitLocalPatch(patch);
                markTablesReady(readyKeys, true);
                if (loadedKeys.size >= TABLE_KEYS.length) {
                  setLoading(false);
                }
                setSyncInfo((prev) => ({
                  ...prev,
                  connected: true,
                  lastMessage: `Cloud · ${joined.workspaceId}`,
                  mode: 'cloud',
                  workspaceCode: joined.workspaceId,
                  workspaceRole: joined.role,
                }));
              },
              onCustomizationChange: (remoteConfig) => {
                if (cancelled) return;
                if (remoteConfig) {
                  customizationRef.current = remoteConfig;
                  setCustomization(remoteConfig);
                  writeLocalCachedCustomization(remoteConfig);
                }
              },
              onActiveSessionsChange: (count) => {
                if (cancelled) return;
                setSyncInfo((prev) => ({
                  ...prev,
                  connected: true,
                  activeClients: count,
                  mode: 'cloud',
                  workspaceCode: joined.workspaceId,
                  workspaceRole: joined.role,
                }));
              },
              onError: (err) => {
                if (cancelled) return;
                setSwitchingWorkspace(false);
                setFatalError(err);
              },
            }
          );
        })
        .catch((err) => {
          if (cancelled) return;
          setSwitchingWorkspace(false);
          setFatalError(err instanceof Error ? err : new Error(String(err)));
        });

      return () => {
        cancelled = true;
        workspaceIdRef.current = null;
        ownerIdRef.current = null;
        if (unsubscribeAll) unsubscribeAll();
      };
    }

    // Signed out: Local Express SSE mode (zero Firestore listeners attached!)
    workspaceIdRef.current = null;
    ownerIdRef.current = null;
    setWorkspaceCode(null);
    setWorkspaceRole(null);
    setSwitchingWorkspace(false);
    void fetchLocalState();

    const evtSource = new EventSource(
      `/api/events?clientId=${encodeURIComponent(clientIdRef.current)}`
    );

    evtSource.addEventListener('connected', (event) => {
      try {
        const parsed = JSON.parse((event as MessageEvent).data) as {
          activeClients: number;
          revision?: number;
        };
        setSyncInfo({
          connected: true,
          activeClients: Math.max(1, parsed.activeClients),
          lastMessage: 'Lokal Aktif',
          mode: 'local',
          workspaceCode: null,
          workspaceRole: null,
        });
      } catch {
        setSyncInfo((prev) => ({ ...prev, connected: true, mode: 'local' }));
      }
    });

    evtSource.addEventListener('clients', (event) => {
      try {
        const parsed = JSON.parse((event as MessageEvent).data) as { activeClients: number };
        setSyncInfo((prev) => ({
          ...prev,
          connected: true,
          activeClients: Math.max(1, parsed.activeClients),
          mode: 'local',
        }));
      } catch {
        // ignore
      }
    });

    evtSource.addEventListener('state-update', (event) => {
      try {
        const parsed = JSON.parse((event as MessageEvent).data) as {
          reason: string;
          state?: AppStatePayload;
          patch?: Partial<AppStatePayload>;
          revision?: number;
          activeClients: number;
        };
        applyServerPayload(parsed);
        setSyncInfo({
          connected: true,
          activeClients: Math.max(1, parsed.activeClients),
          lastMessage: parsed.reason,
          mode: 'local',
          workspaceCode: null,
          workspaceRole: null,
        });
      } catch {
        // ignore
      }
    });

    evtSource.addEventListener('customization-update', (event) => {
      try {
        const parsed = JSON.parse((event as MessageEvent).data) as { customization?: unknown };
        if (parsed.customization) {
          const norm = normalizeAppCustomization(parsed.customization);
          setCustomization(norm);
          writeLocalCachedCustomization(norm);
        }
      } catch {
        // ignore
      }
    });

    evtSource.onerror = () => {
      setSyncInfo((prev) => ({
        ...prev,
        connected: false,
        lastMessage: 'Menyambung ulang...',
        mode: 'local',
      }));
    };

    return () => {
      evtSource.close();
    };
  }, [
    authReady,
    user,
    requestedWorkspaceCode,
    fetchLocalState,
    refreshLocalSummary,
    applyServerPayload,
    commitLocalPatch,
    markTablesReady,
  ]);

  const switchWorkspace = useCallback(async (nextRawCode: string) => {
    const cleaned = normalizeWorkspaceCode(nextRawCode);
    if (!isValidWorkspaceCode(cleaned)) {
      throw new Error(
        'Kode ruang kerja harus 4–24 karakter (huruf kapital, angka, atau tanda hubung).'
      );
    }
    saveWorkspaceCode(cleaned);
    setWorkspaceCodeInUrl(cleaned);
    setRequestedWorkspaceCode(cleaned);
  }, []);

  const uploadLocalToCloud = useCallback(async (): Promise<number> => {
    const wsId = workspaceIdRef.current;
    const ownerUid = ownerIdRef.current;
    if (!wsId || !ownerUid) {
      throw new Error('Masuk Google terlebih dahulu untuk mengupload data ke Cloud.');
    }
    setUploadingToCloud(true);
    try {
      const res = await fetch('/api/state', {
        headers: { 'X-Client-Id': clientIdRef.current },
      });
      if (!res.ok) throw new Error('Gagal membaca data lokal dari server.');
      const data = (await res.json()) as { state: AppStatePayload };
      setLocalSummary(summarizeState(data.state));
      const uploadedCount = await uploadStateToWorkspace(wsId, ownerUid, data.state);
      if (hasCustomizationEdits(customizationRef.current)) {
        await writeAppCustomizationChunk(wsId, ownerUid, customizationRef.current);
      }
      return uploadedCount;
    } finally {
      setUploadingToCloud(false);
    }
  }, []);

  class HttpStatusError extends Error {
    status: number;
    constructor(message: string, status: number) {
      super(message);
      this.status = status;
    }
  }

  function isLocalServerUnavailableError(err: unknown): boolean {
    if (err instanceof HttpStatusError) {
      return err.status === 404 || err.status === 405 || err.status === 501;
    }
    return err instanceof TypeError;
  }

  const postJson = useCallback(
    async <T = { patch?: Partial<AppStatePayload>; state?: AppStatePayload; revision?: number }>(
      url: string,
      body?: unknown
    ): Promise<T> => {
      const headers: Record<string, string> = {
        'Content-Type': 'application/json',
        'X-Client-Id': clientIdRef.current,
      };
      let fetchBody: BodyInit | undefined;
      if (body !== undefined) {
        const jsonStr = JSON.stringify(body);
        const encoded = await encodeFetchJsonBody(jsonStr);
        fetchBody = encoded.body;
        if (encoded.compressed) {
          headers['Content-Encoding'] = 'gzip';
        }
      }
      const res = await fetch(url, {
        method: 'POST',
        headers,
        body: fetchBody,
      });
      if (!res.ok) {
        const err = (await res.json().catch(() => ({}))) as { error?: string };
        throw new HttpStatusError(err.error || `Gagal memproses ${url}`, res.status);
      }
      const data = (await res.json()) as T & {
        state?: AppStatePayload;
        patch?: Partial<AppStatePayload>;
        revision?: number;
      };
      applyServerPayload(data);
      return data;
    },
    [applyServerPayload]
  );

  const postCompactImport = useCallback(
    async (
      url: string,
      tableKey: TableKey,
      preparedRows: readonly unknown[],
      mode: 'append' | 'replace',
      expectedBaseLen: number
    ): Promise<number> => {
      const compactPayload = encodeTableRowsCompactPayload(tableKey, preparedRows);
      try {
        const data = await postJson<{ importedCount: number }>(url, {
          encoding: TABLE_CHUNK_ENCODING,
          compactPayload,
          mode,
          expectedBaseLen,
          noEcho: true,
        });
        return data.importedCount ?? preparedRows.length;
      } catch (err) {
        void fetchLocalState();
        throw err;
      }
    },
    [postJson, fetchLocalState]
  );

  const persistCloudImport = useCallback(
    async (
      wsId: string,
      callerUid: string,
      tableKey: TableKey,
      mode: 'append' | 'replace',
      preparedRows: readonly unknown[],
      fullNextRows: readonly unknown[],
      label: string,
      extraWrites: Array<() => Promise<unknown>> = []
    ): Promise<void> => {
      const runPersist = async (onProgress?: ChunkWriteProgressCallback) => {
        const mainWrite =
          mode === 'append'
            ? appendTableChunks(wsId, callerUid, tableKey, preparedRows, fullNextRows, onProgress)
            : writeTableChunks(wsId, callerUid, tableKey, fullNextRows, undefined, onProgress);
        if (extraWrites.length === 0) {
          await mainWrite;
        } else {
          await Promise.all([mainWrite, ...extraWrites.map((fn) => fn())]);
        }
      };

      if (preparedRows.length <= BACKGROUND_CLOUD_IMPORT_ROW_THRESHOLD) {
        await runPersist();
        return;
      }

      // Multi-chunk Cloud import: UI already reflects all rows optimistically.
      // Stream chunks to Firestore in the background with live progress & beforeunload guard.
      cloudSaveActiveCountRef.current += 1;
      setCloudSaveProgress({
        active: true,
        label,
        done: 0,
        total: Math.max(1, Math.ceil(preparedRows.length / 2_000)),
      });

      void runPersist((done, total) => {
        setCloudSaveProgress({
          active: true,
          label,
          done,
          total: Math.max(1, total),
        });
      })
        .then(() => {
          cloudSaveActiveCountRef.current = Math.max(0, cloudSaveActiveCountRef.current - 1);
          if (cloudSaveActiveCountRef.current === 0) {
            setCloudSaveProgress(null);
          }
        })
        .catch((err) => {
          cloudSaveActiveCountRef.current = Math.max(0, cloudSaveActiveCountRef.current - 1);
          const msg = err instanceof Error ? err.message : 'Gagal menyimpan data ke Cloud.';
          setCloudSaveProgress({
            active: false,
            label,
            done: 0,
            total: 1,
            error: msg,
          });
        });
    },
    []
  );

  const patchJson = useCallback(
    async <T = { patch?: Partial<AppStatePayload>; state?: AppStatePayload; revision?: number }>(
      url: string,
      body: unknown
    ): Promise<T> => {
      const res = await fetch(url, {
        method: 'PATCH',
        headers: {
          'Content-Type': 'application/json',
          'X-Client-Id': clientIdRef.current,
        },
        body: JSON.stringify(body),
      });
      if (!res.ok) {
        const err = (await res.json().catch(() => ({}))) as { error?: string };
        throw new Error(err.error || `Gagal memperbarui ${url}`);
      }
      const data = (await res.json()) as T & {
        state?: AppStatePayload;
        patch?: Partial<AppStatePayload>;
        revision?: number;
      };
      applyServerPayload(data);
      return data;
    },
    [applyServerPayload]
  );

  const refresh = useCallback(async () => {
    if (workspaceIdRef.current) {
      return;
    }
    await fetchLocalState();
  }, [fetchLocalState]);

  // ---------------------------------------------------------------------------
  // 1. ITR
  // ---------------------------------------------------------------------------
  const createItr = useCallback(
    async (payload: Partial<ITRRecord>) => {
      const wsId = workspaceIdRef.current;
      if (wsId) {
        const callerUid = ownerIdRef.current || wsId;
        const current = stateRef.current;
        const nextRowNo =
          current.itrRecords.reduce((max, r) => Math.max(max, r.rowNo || 0), 0) + 1;
        const docId = sanitizeDocId(undefined, 'itr');
        const draft: ITRRecord = {
          id: docId,
          rowNo: nextRowNo,
          prepare: payload.prepare ?? '',
          filter: payload.filter ?? '',
          storeName: payload.storeName ?? '',
          dateCopy: payload.dateCopy ?? '',
          datePicking: payload.datePicking ?? '',
          postingDate: payload.postingDate ?? '',
          dateOfUpdate: payload.dateOfUpdate ?? '',
          dueDate: payload.dueDate ?? '',
          generationTime: payload.generationTime ?? '',
          brand: payload.brand ?? '',
          ...EMPTY_DELIVERY_TRACKING_DEFAULTS,
          ...(payload.departureTime !== undefined ? { departureTime: payload.departureTime } : {}),
          ...(payload.kmReadingDeparture !== undefined ? { kmReadingDeparture: payload.kmReadingDeparture } : {}),
          ...(payload.placeOfDeparture !== undefined ? { placeOfDeparture: payload.placeOfDeparture } : {}),
          ...(payload.arivelTime !== undefined ? { arivelTime: payload.arivelTime } : {}),
          ...(payload.kmReadingArrival !== undefined ? { kmReadingArrival: payload.kmReadingArrival } : {}),
          ...(payload.placeOfArrival !== undefined ? { placeOfArrival: payload.placeOfArrival } : {}),
          ...(payload.storeEmpOrPax !== undefined ? { storeEmpOrPax: payload.storeEmpOrPax } : {}),
          ...(payload.signature !== undefined ? { signature: payload.signature } : {}),
          ...(payload.drDate !== undefined ? { drDate: payload.drDate } : {}),
          ...(payload.dnNumber !== undefined ? { dnNumber: payload.dnNumber } : {}),
          ...(payload.deliveryBrand !== undefined ? { deliveryBrand: payload.deliveryBrand } : {}),
          ...(payload.hsf !== undefined ? { hsf: payload.hsf } : {}),
          ...(payload.numOfItems !== undefined ? { numOfItems: payload.numOfItems } : {}),
          ...(payload.numOfPcs !== undefined ? { numOfPcs: payload.numOfPcs } : {}),
          ...(payload.amount !== undefined ? { amount: payload.amount } : {}),
          ...(payload.deliverySpacer !== undefined ? { deliverySpacer: payload.deliverySpacer } : {}),
          ...(payload.awb !== undefined ? { awb: payload.awb } : {}),
          ...(payload.dateDelivery !== undefined ? { dateDelivery: payload.dateDelivery } : {}),
          ...(payload.driver !== undefined ? { driver: payload.driver } : {}),
          ...(payload.policeNum !== undefined ? { policeNum: payload.policeNum } : {}),
          ...(payload.dateReceived !== undefined ? { dateReceived: payload.dateReceived } : {}),
          ...(payload.received !== undefined ? { received: payload.received } : {}),
          itrNumber: payload.itrNumber ?? '',
          itrDate: payload.itrDate ?? '',
          reason: payload.reason ?? '',
          fromWarehouse: payload.fromWarehouse ?? '',
          toWarehouse: payload.toWarehouse ?? '',
          customerVendorCode: payload.customerVendorCode ?? '',
          itrQty: safeNum(payload.itrQty),
          totalQty: safeNum(payload.totalQty),
          toNumber: payload.toNumber ?? '',
          iReapToDocNumber: payload.iReapToDocNumber ?? '',
          toStatusCancel: payload.toStatusCancel ?? '',
          tOutDate: payload.tOutDate ?? '',
          tOutQty: safeNum(payload.tOutQty),
          tInNumber: payload.tInNumber ?? '',
          iReapTInDocNumber: payload.iReapTInDocNumber ?? '',
          tInStatusCancel: payload.tInStatusCancel ?? '',
          tInDate: payload.tInDate ?? '',
          tInQty: safeNum(payload.tInQty),
          status: safeStatus(payload.status ?? 'Open'),
          remarks: payload.remarks ?? '',
          toRemarks: payload.toRemarks ?? '',
          creationTimeInclSecs: payload.creationTimeInclSecs ?? '',
          updateFullTime: payload.updateFullTime ?? '',
          cancelationDate: payload.cancelationDate ?? '',
          creationDate: payload.creationDate ?? '',
          dateOfReporting: payload.dateOfReporting ?? '',
          documentDate: payload.documentDate ?? '',
          updatedAt: new Date().toISOString(),
        };
        let synced = applyDeliveryBrandRule([draft]);
        synced = syncItrListToItr(synced, current.itrListRecords, current.stores).updatedRecords;
        synced = syncStoresToItr(synced, current.stores).updatedRecords;
        synced = syncItrReportToItr(synced, current.itrReportRecords).updatedRecords;
        const nextRows = [...current.itrRecords, synced[0]];
        commitLocalPatch({ itrRecords: nextRows });
        await writeTableChunks(wsId, callerUid, 'itrRecords', nextRows);
        return;
      }
      await postJson('/api/itr', payload);
    },
    [postJson, commitLocalPatch]
  );

  const updateItr = useCallback(
    async (id: string, patch: Partial<ITRRecord>) => {
      const wsId = workspaceIdRef.current;
      const current = stateRef.current;
      const existingRec = current.itrRecords.find((r) => r.id === id);
      let effectivePatch: Partial<ITRRecord> = {
        ...patch,
        ...(patch.status !== undefined ? { status: normalizeStatus(patch.status) } : {}),
      };

      if (existingRec) {
        const draftWithBrand = syncDeliveryBrandAfterBrandEdit(
          existingRec,
          { ...existingRec, ...effectivePatch },
          patch.brand !== undefined,
          patch.deliveryBrand !== undefined
        );
        if (draftWithBrand.deliveryBrand !== (effectivePatch.deliveryBrand ?? existingRec.deliveryBrand)) {
          effectivePatch = { ...effectivePatch, deliveryBrand: draftWithBrand.deliveryBrand };
        }
      }

      if (
        wsId &&
        existingRec &&
        (patch.fromWarehouse !== undefined ||
          patch.toWarehouse !== undefined ||
          patch.itrNumber !== undefined ||
          patch.toNumber !== undefined)
      ) {
        const draft: ITRRecord = { ...existingRec, ...effectivePatch };
        let synced = syncItrListToItr([draft], current.itrListRecords, current.stores).updatedRecords;
        synced = syncStoresToItr(synced, current.stores).updatedRecords;
        synced = syncItrReportToItr(synced, current.itrReportRecords).updatedRecords;
        const resolved = synced[0];
        if (resolved) {
          effectivePatch = { ...resolved };
        }
      }

      const nowIso = new Date().toISOString();
      const nextRows = current.itrRecords.map((r) =>
        r.id === id ? { ...r, ...effectivePatch, updatedAt: nowIso } : r
      );
      commitLocalPatch({ itrRecords: nextRows });

      if (wsId) {
        await updateRowsInChunks(wsId, ownerIdRef.current || wsId, 'itrRecords', nextRows, [id]);
        return;
      }
      try {
        await patchJson(`/api/itr/${encodeURIComponent(id)}`, patch);
      } catch (err) {
        void fetchLocalState();
        throw err;
      }
    },
    [patchJson, fetchLocalState, commitLocalPatch]
  );

  const bulkUpdateItrCells = useCallback(
    async (updates: Array<{ rowId: string; colKey: keyof ITRRecord; value: string }>) => {
      const wsId = workspaceIdRef.current;
      const byRow = new Map<string, Array<{ colKey: keyof ITRRecord; value: string }>>();
      for (const u of updates) {
        let list = byRow.get(u.rowId);
        if (!list) {
          list = [];
          byRow.set(u.rowId, list);
        }
        list.push({ colKey: u.colKey, value: u.value });
      }
      const nowIso = new Date().toISOString();
      const nextRows = stateRef.current.itrRecords.map((r) => {
        const rowUpdates = byRow.get(r.id);
        if (!rowUpdates) return r;
        const next: ITRRecord = { ...r, updatedAt: nowIso };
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
            next[u.colKey] = parseDecimal(u.value);
          } else if (u.colKey === 'status') {
            next.status = normalizeStatus(u.value);
          } else if (u.colKey !== 'id' && u.colKey !== 'rowNo' && u.colKey !== 'updatedAt') {
            (next as unknown as Record<string, unknown>)[u.colKey] = u.value;
          }
        }
        return syncDeliveryBrandAfterBrandEdit(r, next, touchedBrand, touchedDeliveryBrand);
      });
      commitLocalPatch({ itrRecords: nextRows });

      if (wsId) {
        await updateRowsInChunks(
          wsId,
          ownerIdRef.current || wsId,
          'itrRecords',
          nextRows,
          Array.from(byRow.keys())
        );
        return;
      }
      try {
        await postJson('/api/itr/bulk-cells', { updates });
      } catch (err) {
        void fetchLocalState();
        throw err;
      }
    },
    [postJson, fetchLocalState, commitLocalPatch]
  );

  const bulkDeleteItr = useCallback(
    async (ids: string[]) => {
      const wsId = workspaceIdRef.current;
      const idSet = new Set(ids);
      const nextRows = stateRef.current.itrRecords.filter((r) => !idSet.has(r.id));
      commitLocalPatch({ itrRecords: nextRows });
      if (wsId) {
        await writeTableChunks(wsId, ownerIdRef.current || wsId, 'itrRecords', nextRows);
        return;
      }
      try {
        await postJson('/api/itr/bulk-delete', { ids });
      } catch (err) {
        void fetchLocalState();
        throw err;
      }
    },
    [postJson, fetchLocalState, commitLocalPatch]
  );

  const importItrRows = useCallback(
    async (rows: Array<Omit<ITRRecord, 'id'>>, mode: 'append' | 'replace') => {
      const wsId = workspaceIdRef.current;
      const current = stateRef.current;
      const prevLen = current.itrRecords.length;
      const baseRowNo =
        mode === 'replace'
          ? 0
          : current.itrRecords.reduce((max, r) => Math.max(max, r.rowNo || 0), 0);
      const nowIso = new Date().toISOString();
      const batchStamp = Date.now().toString(36);
      const prepared: ITRRecord[] = new Array(rows.length);
      for (let idx = 0; idx < rows.length; idx += 1) {
        prepared[idx] = {
          ...rows[idx],
          id: makeBatchRowId('itr', batchStamp, idx),
          rowNo: baseRowNo + idx + 1,
          status: normalizeStatus(rows[idx].status ?? ''),
          updatedAt: nowIso,
        };
      }
      let synced = applyDeliveryBrandRule(prepared);
      synced = syncItrListToItr(synced, current.itrListRecords, current.stores).updatedRecords;
      synced = syncStoresToItr(synced, current.stores).updatedRecords;
      synced = syncItrReportToItr(synced, current.itrReportRecords).updatedRecords;

      const nextRows = mode === 'replace' ? synced : [...current.itrRecords, ...synced];
      commitLocalPatch({ itrRecords: nextRows });

      if (wsId) {
        await persistCloudImport(
          wsId,
          ownerIdRef.current || wsId,
          'itrRecords',
          mode,
          synced,
          nextRows,
          `ITR (${synced.length.toLocaleString('id-ID')} baris)`
        );
        return synced.length;
      }
      return postCompactImport('/api/itr/import', 'itrRecords', synced, mode, prevLen);
    },
    [postCompactImport, persistCloudImport, commitLocalPatch]
  );

  const syncToFromReport = useCallback(async () => {
    const wsId = workspaceIdRef.current;
    if (wsId) {
      const current = stateRef.current;
      const result = syncItrReportToItr(current.itrRecords, current.itrReportRecords);
      if (result.syncedCount === 0) return 0;
      commitLocalPatch({ itrRecords: result.updatedRecords });
      await writeTableChunks(wsId, ownerIdRef.current || wsId, 'itrRecords', result.updatedRecords);
      return result.syncedCount;
    }
    const data = await postJson<{ syncedCount: number }>('/api/itr/sync-to');
    return data.syncedCount;
  }, [postJson, commitLocalPatch]);

  const resetItrTable = useCallback(
    async (action: 'empty' | 'restore') => {
      const computeNextRows = (): ITRRecord[] => {
        if (action !== 'restore') return [];
        const current = stateRef.current;
        let restored = applyDeliveryBrandRule(
          getSeedRecordsForCollection('itr_records') as ITRRecord[]
        );
        restored = syncItrListToItr(restored, current.itrListRecords, current.stores).updatedRecords;
        restored = syncStoresToItr(restored, current.stores).updatedRecords;
        restored = syncItrReportToItr(restored, current.itrReportRecords).updatedRecords;
        return restored;
      };

      const wsId = workspaceIdRef.current;
      if (wsId) {
        const nextRows = computeNextRows();
        commitLocalPatch({ itrRecords: nextRows });
        await writeTableChunks(wsId, ownerIdRef.current || wsId, 'itrRecords', nextRows);
        return;
      }
      try {
        await postJson('/api/itr/reset', { action });
      } catch (err) {
        if (!isLocalServerUnavailableError(err)) throw err;
        commitLocalPatch({ itrRecords: computeNextRows() });
      }
    },
    [postJson, commitLocalPatch]
  );

  // ---------------------------------------------------------------------------
  // 1b. ITR GPS (duplicate of ITR, linked 1-way to ITR-TOut-TIn Report GPS)
  // ---------------------------------------------------------------------------
  const createItrGps = useCallback(
    async (payload: Partial<ITRRecord>) => {
      const wsId = workspaceIdRef.current;
      if (wsId) {
        const callerUid = ownerIdRef.current || wsId;
        const current = stateRef.current;
        const nextRowNo =
          current.itrGpsRecords.reduce((max, r) => Math.max(max, r.rowNo || 0), 0) + 1;
        const docId = sanitizeDocId(undefined, 'itrgps');
        const draft: ITRRecord = {
          id: docId,
          rowNo: nextRowNo,
          prepare: payload.prepare ?? '',
          filter: payload.filter ?? '',
          storeName: payload.storeName ?? '',
          dateCopy: payload.dateCopy ?? '',
          datePicking: payload.datePicking ?? '',
          postingDate: payload.postingDate ?? '',
          dateOfUpdate: payload.dateOfUpdate ?? '',
          dueDate: payload.dueDate ?? '',
          generationTime: payload.generationTime ?? '',
          brand: payload.brand ?? '',
          ...EMPTY_DELIVERY_TRACKING_DEFAULTS,
          ...(payload.departureTime !== undefined ? { departureTime: payload.departureTime } : {}),
          ...(payload.kmReadingDeparture !== undefined ? { kmReadingDeparture: payload.kmReadingDeparture } : {}),
          ...(payload.placeOfDeparture !== undefined ? { placeOfDeparture: payload.placeOfDeparture } : {}),
          ...(payload.arivelTime !== undefined ? { arivelTime: payload.arivelTime } : {}),
          ...(payload.kmReadingArrival !== undefined ? { kmReadingArrival: payload.kmReadingArrival } : {}),
          ...(payload.placeOfArrival !== undefined ? { placeOfArrival: payload.placeOfArrival } : {}),
          ...(payload.storeEmpOrPax !== undefined ? { storeEmpOrPax: payload.storeEmpOrPax } : {}),
          ...(payload.signature !== undefined ? { signature: payload.signature } : {}),
          ...(payload.drDate !== undefined ? { drDate: payload.drDate } : {}),
          ...(payload.dnNumber !== undefined ? { dnNumber: payload.dnNumber } : {}),
          ...(payload.deliveryBrand !== undefined ? { deliveryBrand: payload.deliveryBrand } : {}),
          ...(payload.hsf !== undefined ? { hsf: payload.hsf } : {}),
          ...(payload.numOfItems !== undefined ? { numOfItems: payload.numOfItems } : {}),
          ...(payload.numOfPcs !== undefined ? { numOfPcs: payload.numOfPcs } : {}),
          ...(payload.amount !== undefined ? { amount: payload.amount } : {}),
          ...(payload.deliverySpacer !== undefined ? { deliverySpacer: payload.deliverySpacer } : {}),
          ...(payload.awb !== undefined ? { awb: payload.awb } : {}),
          ...(payload.dateDelivery !== undefined ? { dateDelivery: payload.dateDelivery } : {}),
          ...(payload.driver !== undefined ? { driver: payload.driver } : {}),
          ...(payload.policeNum !== undefined ? { policeNum: payload.policeNum } : {}),
          ...(payload.dateReceived !== undefined ? { dateReceived: payload.dateReceived } : {}),
          ...(payload.received !== undefined ? { received: payload.received } : {}),
          itrNumber: payload.itrNumber ?? '',
          itrDate: payload.itrDate ?? '',
          reason: payload.reason ?? '',
          fromWarehouse: payload.fromWarehouse ?? '',
          toWarehouse: payload.toWarehouse ?? '',
          customerVendorCode: payload.customerVendorCode ?? '',
          itrQty: safeNum(payload.itrQty),
          totalQty: safeNum(payload.totalQty),
          toNumber: payload.toNumber ?? '',
          iReapToDocNumber: payload.iReapToDocNumber ?? '',
          toStatusCancel: payload.toStatusCancel ?? '',
          tOutDate: payload.tOutDate ?? '',
          tOutQty: safeNum(payload.tOutQty),
          tInNumber: payload.tInNumber ?? '',
          iReapTInDocNumber: payload.iReapTInDocNumber ?? '',
          tInStatusCancel: payload.tInStatusCancel ?? '',
          tInDate: payload.tInDate ?? '',
          tInQty: safeNum(payload.tInQty),
          status: safeStatus(payload.status ?? 'Open'),
          remarks: payload.remarks ?? '',
          toRemarks: payload.toRemarks ?? '',
          creationTimeInclSecs: payload.creationTimeInclSecs ?? '',
          updateFullTime: payload.updateFullTime ?? '',
          cancelationDate: payload.cancelationDate ?? '',
          creationDate: payload.creationDate ?? '',
          dateOfReporting: payload.dateOfReporting ?? '',
          documentDate: payload.documentDate ?? '',
          updatedAt: new Date().toISOString(),
        };
        let synced = applyDeliveryBrandRule([draft]);
        synced = syncItrListToItr(synced, current.itrListRecords, current.stores).updatedRecords;
        synced = syncStoresToItr(synced, current.stores).updatedRecords;
        synced = syncItrReportToItr(synced, current.itrReportGpsRecords).updatedRecords;
        const nextRows = [...current.itrGpsRecords, synced[0]];
        commitLocalPatch({ itrGpsRecords: nextRows });
        await writeTableChunks(wsId, callerUid, 'itrGpsRecords', nextRows);
        return;
      }
      await postJson('/api/itr-gps', payload);
    },
    [postJson, commitLocalPatch]
  );

  const updateItrGps = useCallback(
    async (id: string, patch: Partial<ITRRecord>) => {
      const wsId = workspaceIdRef.current;
      const current = stateRef.current;
      const existingRec = current.itrGpsRecords.find((r) => r.id === id);
      let effectivePatch: Partial<ITRRecord> = {
        ...patch,
        ...(patch.status !== undefined ? { status: normalizeStatus(patch.status) } : {}),
      };

      if (existingRec) {
        const draftWithBrand = syncDeliveryBrandAfterBrandEdit(
          existingRec,
          { ...existingRec, ...effectivePatch },
          patch.brand !== undefined,
          patch.deliveryBrand !== undefined
        );
        if (draftWithBrand.deliveryBrand !== (effectivePatch.deliveryBrand ?? existingRec.deliveryBrand)) {
          effectivePatch = { ...effectivePatch, deliveryBrand: draftWithBrand.deliveryBrand };
        }
      }

      if (
        wsId &&
        existingRec &&
        (patch.fromWarehouse !== undefined ||
          patch.toWarehouse !== undefined ||
          patch.itrNumber !== undefined ||
          patch.toNumber !== undefined)
      ) {
        const draft: ITRRecord = { ...existingRec, ...effectivePatch };
        let synced = syncItrListToItr([draft], current.itrListRecords, current.stores).updatedRecords;
        synced = syncStoresToItr(synced, current.stores).updatedRecords;
        synced = syncItrReportToItr(synced, current.itrReportGpsRecords).updatedRecords;
        const resolved = synced[0];
        if (resolved) {
          effectivePatch = { ...resolved };
        }
      }

      const nowIso = new Date().toISOString();
      const nextRows = current.itrGpsRecords.map((r) =>
        r.id === id ? { ...r, ...effectivePatch, updatedAt: nowIso } : r
      );
      commitLocalPatch({ itrGpsRecords: nextRows });

      if (wsId) {
        await updateRowsInChunks(wsId, ownerIdRef.current || wsId, 'itrGpsRecords', nextRows, [id]);
        return;
      }
      try {
        await patchJson(`/api/itr-gps/${encodeURIComponent(id)}`, patch);
      } catch (err) {
        void fetchLocalState();
        throw err;
      }
    },
    [patchJson, fetchLocalState, commitLocalPatch]
  );

  const bulkUpdateItrGpsCells = useCallback(
    async (updates: Array<{ rowId: string; colKey: keyof ITRRecord; value: string }>) => {
      const wsId = workspaceIdRef.current;
      const byRow = new Map<string, Array<{ colKey: keyof ITRRecord; value: string }>>();
      let touchedWh = false;
      let touchedTo = false;
      let touchedItr = false;
      for (const u of updates) {
        let list = byRow.get(u.rowId);
        if (!list) {
          list = [];
          byRow.set(u.rowId, list);
        }
        list.push({ colKey: u.colKey, value: u.value });
        if (u.colKey === 'fromWarehouse' || u.colKey === 'toWarehouse') touchedWh = true;
        if (u.colKey === 'toNumber') touchedTo = true;
        if (u.colKey === 'itrNumber') touchedItr = true;
      }
      const nowIso = new Date().toISOString();
      const current = stateRef.current;
      let nextRows = current.itrGpsRecords.map((r) => {
        const rowUpdates = byRow.get(r.id);
        if (!rowUpdates) return r;
        const next: ITRRecord = { ...r, updatedAt: nowIso };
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
            next[u.colKey] = parseDecimal(u.value);
          } else if (u.colKey === 'status') {
            next.status = normalizeStatus(u.value);
          } else if (u.colKey !== 'id' && u.colKey !== 'rowNo' && u.colKey !== 'updatedAt') {
            (next as unknown as Record<string, unknown>)[u.colKey] = u.value;
          }
        }
        return syncDeliveryBrandAfterBrandEdit(r, next, touchedBrand, touchedDeliveryBrand);
      });
      if (wsId) {
        if (touchedItr) {
          nextRows = syncItrListToItr(nextRows, current.itrListRecords, current.stores).updatedRecords;
        }
        if (touchedWh) {
          nextRows = syncStoresToItr(nextRows, current.stores).updatedRecords;
        }
        if (touchedTo) {
          nextRows = syncItrReportToItr(nextRows, current.itrReportGpsRecords).updatedRecords;
        }
      }
      commitLocalPatch({ itrGpsRecords: nextRows });

      if (wsId) {
        await updateRowsInChunks(
          wsId,
          ownerIdRef.current || wsId,
          'itrGpsRecords',
          nextRows,
          Array.from(byRow.keys())
        );
        return;
      }
      try {
        await postJson('/api/itr-gps/bulk-cells', { updates });
      } catch (err) {
        void fetchLocalState();
        throw err;
      }
    },
    [postJson, fetchLocalState, commitLocalPatch]
  );

  const bulkDeleteItrGps = useCallback(
    async (ids: string[]) => {
      const wsId = workspaceIdRef.current;
      const idSet = new Set(ids);
      const nextRows = stateRef.current.itrGpsRecords.filter((r) => !idSet.has(r.id));
      commitLocalPatch({ itrGpsRecords: nextRows });
      if (wsId) {
        await writeTableChunks(wsId, ownerIdRef.current || wsId, 'itrGpsRecords', nextRows);
        return;
      }
      try {
        await postJson('/api/itr-gps/bulk-delete', { ids });
      } catch (err) {
        void fetchLocalState();
        throw err;
      }
    },
    [postJson, fetchLocalState, commitLocalPatch]
  );

  const importItrGpsRows = useCallback(
    async (rows: Array<Omit<ITRRecord, 'id'>>, mode: 'append' | 'replace') => {
      const wsId = workspaceIdRef.current;
      const current = stateRef.current;
      const prevLen = current.itrGpsRecords.length;
      const baseRowNo =
        mode === 'replace'
          ? 0
          : current.itrGpsRecords.reduce((max, r) => Math.max(max, r.rowNo || 0), 0);
      const nowIso = new Date().toISOString();
      const batchStamp = Date.now().toString(36);
      const prepared: ITRRecord[] = new Array(rows.length);
      for (let idx = 0; idx < rows.length; idx += 1) {
        prepared[idx] = {
          ...rows[idx],
          id: makeBatchRowId('itrgps', batchStamp, idx),
          rowNo: baseRowNo + idx + 1,
          status: normalizeStatus(rows[idx].status ?? ''),
          updatedAt: nowIso,
        };
      }
      let synced = applyDeliveryBrandRule(prepared);
      synced = syncItrListToItr(synced, current.itrListRecords, current.stores).updatedRecords;
      synced = syncStoresToItr(synced, current.stores).updatedRecords;
      synced = syncItrReportToItr(synced, current.itrReportGpsRecords).updatedRecords;

      const nextRows = mode === 'replace' ? synced : [...current.itrGpsRecords, ...synced];
      commitLocalPatch({ itrGpsRecords: nextRows });

      if (wsId) {
        await persistCloudImport(
          wsId,
          ownerIdRef.current || wsId,
          'itrGpsRecords',
          mode,
          synced,
          nextRows,
          `ITR GPS (${synced.length.toLocaleString('id-ID')} baris)`
        );
        return synced.length;
      }
      return postCompactImport('/api/itr-gps/import', 'itrGpsRecords', synced, mode, prevLen);
    },
    [postCompactImport, persistCloudImport, commitLocalPatch]
  );

  const syncGpsToFromReportGps = useCallback(async () => {
    const wsId = workspaceIdRef.current;
    if (wsId) {
      const current = stateRef.current;
      const result = syncItrReportToItr(current.itrGpsRecords, current.itrReportGpsRecords);
      if (result.syncedCount === 0) return 0;
      commitLocalPatch({ itrGpsRecords: result.updatedRecords });
      await writeTableChunks(
        wsId,
        ownerIdRef.current || wsId,
        'itrGpsRecords',
        result.updatedRecords
      );
      return result.syncedCount;
    }
    const data = await postJson<{ syncedCount: number }>('/api/itr-gps/sync-to');
    return data.syncedCount;
  }, [postJson, commitLocalPatch]);

  const resetItrGpsTable = useCallback(
    async (action: 'empty' | 'restore') => {
      const computeNextRows = (): ITRRecord[] => {
        if (action !== 'restore') return [];
        const current = stateRef.current;
        let restored = applyDeliveryBrandRule(
          getSeedRecordsForCollection('itr_gps_records') as ITRRecord[]
        );
        restored = syncItrListToItr(restored, current.itrListRecords, current.stores).updatedRecords;
        restored = syncStoresToItr(restored, current.stores).updatedRecords;
        restored = syncItrReportToItr(restored, current.itrReportGpsRecords).updatedRecords;
        return restored;
      };

      const wsId = workspaceIdRef.current;
      if (wsId) {
        const nextRows = computeNextRows();
        commitLocalPatch({ itrGpsRecords: nextRows });
        await writeTableChunks(wsId, ownerIdRef.current || wsId, 'itrGpsRecords', nextRows);
        return;
      }
      try {
        await postJson('/api/itr-gps/reset', { action });
      } catch (err) {
        if (!isLocalServerUnavailableError(err)) throw err;
        commitLocalPatch({ itrGpsRecords: computeNextRows() });
      }
    },
    [postJson, commitLocalPatch]
  );

  // ---------------------------------------------------------------------------
  // 2. ITR - TOut - TIn Report
  // ---------------------------------------------------------------------------
  const updateItrReport = useCallback(
    async (id: string, patch: Partial<ITRReportRecord>) => {
      const wsId = workspaceIdRef.current;
      const nowIso = new Date().toISOString();
      const nextRows = stateRef.current.itrReportRecords.map((r) =>
        r.id === id
          ? {
              ...r,
              ...patch,
              itrStatus:
                patch.itrStatus !== undefined ? normalizeStatus(patch.itrStatus) : r.itrStatus,
              updatedAt: nowIso,
            }
          : r
      );
      commitLocalPatch({ itrReportRecords: nextRows });
      if (wsId) {
        await updateRowsInChunks(
          wsId,
          ownerIdRef.current || wsId,
          'itrReportRecords',
          nextRows,
          [id]
        );
        return;
      }
      try {
        await patchJson(`/api/itr-reports/${encodeURIComponent(id)}`, patch);
      } catch (err) {
        void fetchLocalState();
        throw err;
      }
    },
    [patchJson, fetchLocalState, commitLocalPatch]
  );

  const bulkUpdateItrReportCells = useCallback(
    async (updates: Array<{ rowId: string; colKey: keyof ITRReportRecord; value: string }>) => {
      const wsId = workspaceIdRef.current;
      const byRow = new Map<string, Array<{ colKey: keyof ITRReportRecord; value: string }>>();
      for (const u of updates) {
        let list = byRow.get(u.rowId);
        if (!list) {
          list = [];
          byRow.set(u.rowId, list);
        }
        list.push({ colKey: u.colKey, value: u.value });
      }
      const nowIso = new Date().toISOString();
      const nextRows = stateRef.current.itrReportRecords.map((r) => {
        const rowUpdates = byRow.get(r.id);
        if (!rowUpdates) return r;
        const next: ITRReportRecord = { ...r, updatedAt: nowIso };
        for (const u of rowUpdates) {
          if (u.colKey === 'itrQty' || u.colKey === 'toQty' || u.colKey === 'tInQty') {
            next[u.colKey] = parseDecimal(u.value);
          } else if (u.colKey === 'itrStatus') {
            next.itrStatus = normalizeStatus(u.value);
          } else if (u.colKey !== 'id' && u.colKey !== 'rowNo' && u.colKey !== 'updatedAt') {
            (next as unknown as Record<string, unknown>)[u.colKey] = u.value;
          }
        }
        return next;
      });
      commitLocalPatch({ itrReportRecords: nextRows });
      if (wsId) {
        await updateRowsInChunks(
          wsId,
          ownerIdRef.current || wsId,
          'itrReportRecords',
          nextRows,
          Array.from(byRow.keys())
        );
        return;
      }
      try {
        await postJson('/api/itr-reports/bulk-cells', { updates });
      } catch (err) {
        void fetchLocalState();
        throw err;
      }
    },
    [postJson, fetchLocalState, commitLocalPatch]
  );

  const bulkDeleteItrReport = useCallback(
    async (ids: string[]) => {
      const wsId = workspaceIdRef.current;
      const idSet = new Set(ids);
      const nextRows = stateRef.current.itrReportRecords.filter((r) => !idSet.has(r.id));
      commitLocalPatch({ itrReportRecords: nextRows });
      if (wsId) {
        await writeTableChunks(wsId, ownerIdRef.current || wsId, 'itrReportRecords', nextRows);
        return;
      }
      try {
        await postJson('/api/itr-reports/bulk-delete', { ids });
      } catch (err) {
        void fetchLocalState();
        throw err;
      }
    },
    [postJson, fetchLocalState, commitLocalPatch]
  );

  const importItrReportRows = useCallback(
    async (rows: Array<Omit<ITRReportRecord, 'id'>>, mode: 'append' | 'replace') => {
      const wsId = workspaceIdRef.current;
      const current = stateRef.current;
      const prevLen = current.itrReportRecords.length;
      const baseRowNo =
        mode === 'replace'
          ? 0
          : current.itrReportRecords.reduce((max, r) => Math.max(max, r.rowNo || 0), 0);
      const nowIso = new Date().toISOString();
      const batchStamp = Date.now().toString(36);
      const prepared: ITRReportRecord[] = new Array(rows.length);
      for (let idx = 0; idx < rows.length; idx += 1) {
        prepared[idx] = {
          ...rows[idx],
          id: makeBatchRowId('rep', batchStamp, idx),
          rowNo: baseRowNo + idx + 1,
          itrStatus: normalizeStatus(rows[idx].itrStatus ?? ''),
          updatedAt: nowIso,
        };
      }
      const nextRows = mode === 'replace' ? prepared : [...current.itrReportRecords, ...prepared];
      const syncRes = syncItrReportToItr(current.itrRecords, nextRows);
      const localPatch: Partial<AppStatePayload> = { itrReportRecords: nextRows };
      const extraWrites: Array<() => Promise<unknown>> = [];
      if (syncRes.syncedCount > 0) {
        localPatch.itrRecords = syncRes.updatedRecords;
      }
      commitLocalPatch(localPatch);

      if (wsId) {
        const callerUid = ownerIdRef.current || wsId;
        if (syncRes.syncedCount > 0) {
          extraWrites.push(() =>
            writeTableChunks(wsId, callerUid, 'itrRecords', syncRes.updatedRecords)
          );
        }
        await persistCloudImport(
          wsId,
          callerUid,
          'itrReportRecords',
          mode,
          prepared,
          nextRows,
          `ITR Report (${prepared.length.toLocaleString('id-ID')} baris)`,
          extraWrites
        );
        return prepared.length;
      }
      return postCompactImport('/api/itr-reports/import', 'itrReportRecords', prepared, mode, prevLen);
    },
    [postCompactImport, persistCloudImport, commitLocalPatch]
  );

  const resetItrReportTable = useCallback(
    async (action: 'empty' | 'restore') => {
      const computeNextRows = (): ITRReportRecord[] =>
        action === 'empty'
          ? []
          : (getSeedRecordsForCollection('itr_report_records') as ITRReportRecord[]);

      const wsId = workspaceIdRef.current;
      if (wsId) {
        const nextRows = computeNextRows();
        commitLocalPatch({ itrReportRecords: nextRows });
        await writeTableChunks(wsId, ownerIdRef.current || wsId, 'itrReportRecords', nextRows);
        return;
      }
      try {
        await postJson('/api/itr-reports/reset', { action });
      } catch (err) {
        if (!isLocalServerUnavailableError(err)) throw err;
        commitLocalPatch({ itrReportRecords: computeNextRows() });
      }
    },
    [postJson, commitLocalPatch]
  );

  // ---------------------------------------------------------------------------
  // 2b. ITR-TOut-TIn Report GPS (independent GPS report)
  // ---------------------------------------------------------------------------
  const updateItrReportGps = useCallback(
    async (id: string, patch: Partial<ITRReportRecord>) => {
      const wsId = workspaceIdRef.current;
      const nowIso = new Date().toISOString();
      const nextRows = stateRef.current.itrReportGpsRecords.map((r) =>
        r.id === id
          ? {
              ...r,
              ...patch,
              itrStatus:
                patch.itrStatus !== undefined ? normalizeStatus(patch.itrStatus) : r.itrStatus,
              updatedAt: nowIso,
            }
          : r
      );
      const currentItrGps = stateRef.current.itrGpsRecords;
      const syncRes = syncItrReportToItr(currentItrGps, nextRows);
      const localPatch: Partial<AppStatePayload> = { itrReportGpsRecords: nextRows };
      if (syncRes.syncedCount > 0) {
        localPatch.itrGpsRecords = syncRes.updatedRecords;
      }
      commitLocalPatch(localPatch);
      if (wsId) {
        const callerUid = ownerIdRef.current || wsId;
        const writes: Promise<unknown>[] = [
          updateRowsInChunks(wsId, callerUid, 'itrReportGpsRecords', nextRows, [id]),
        ];
        if (syncRes.syncedCount > 0) {
          writes.push(writeTableChunks(wsId, callerUid, 'itrGpsRecords', syncRes.updatedRecords));
        }
        await Promise.all(writes);
        return;
      }
      try {
        await patchJson(`/api/itr-reports-gps/${encodeURIComponent(id)}`, patch);
      } catch (err) {
        void fetchLocalState();
        throw err;
      }
    },
    [patchJson, fetchLocalState, commitLocalPatch]
  );

  const bulkUpdateItrReportGpsCells = useCallback(
    async (updates: Array<{ rowId: string; colKey: keyof ITRReportRecord; value: string }>) => {
      const wsId = workspaceIdRef.current;
      const byRow = new Map<string, Array<{ colKey: keyof ITRReportRecord; value: string }>>();
      for (const u of updates) {
        let list = byRow.get(u.rowId);
        if (!list) {
          list = [];
          byRow.set(u.rowId, list);
        }
        list.push({ colKey: u.colKey, value: u.value });
      }
      const nowIso = new Date().toISOString();
      const nextRows = stateRef.current.itrReportGpsRecords.map((r) => {
        const rowUpdates = byRow.get(r.id);
        if (!rowUpdates) return r;
        const next: ITRReportRecord = { ...r, updatedAt: nowIso };
        for (const u of rowUpdates) {
          if (u.colKey === 'itrQty' || u.colKey === 'toQty' || u.colKey === 'tInQty') {
            next[u.colKey] = parseDecimal(u.value);
          } else if (u.colKey === 'itrStatus') {
            next.itrStatus = normalizeStatus(u.value);
          } else if (u.colKey !== 'id' && u.colKey !== 'rowNo' && u.colKey !== 'updatedAt') {
            (next as unknown as Record<string, unknown>)[u.colKey] = u.value;
          }
        }
        return next;
      });
      const syncRes = syncItrReportToItr(stateRef.current.itrGpsRecords, nextRows);
      const localPatch: Partial<AppStatePayload> = { itrReportGpsRecords: nextRows };
      if (syncRes.syncedCount > 0) {
        localPatch.itrGpsRecords = syncRes.updatedRecords;
      }
      commitLocalPatch(localPatch);
      if (wsId) {
        const callerUid = ownerIdRef.current || wsId;
        const writes: Promise<unknown>[] = [
          updateRowsInChunks(
            wsId,
            callerUid,
            'itrReportGpsRecords',
            nextRows,
            Array.from(byRow.keys())
          ),
        ];
        if (syncRes.syncedCount > 0) {
          writes.push(writeTableChunks(wsId, callerUid, 'itrGpsRecords', syncRes.updatedRecords));
        }
        await Promise.all(writes);
        return;
      }
      try {
        await postJson('/api/itr-reports-gps/bulk-cells', { updates });
      } catch (err) {
        void fetchLocalState();
        throw err;
      }
    },
    [postJson, fetchLocalState, commitLocalPatch]
  );

  const bulkDeleteItrReportGps = useCallback(
    async (ids: string[]) => {
      const wsId = workspaceIdRef.current;
      const idSet = new Set(ids);
      const nextRows = stateRef.current.itrReportGpsRecords.filter((r) => !idSet.has(r.id));
      commitLocalPatch({ itrReportGpsRecords: nextRows });
      if (wsId) {
        await writeTableChunks(
          wsId,
          ownerIdRef.current || wsId,
          'itrReportGpsRecords',
          nextRows
        );
        return;
      }
      try {
        await postJson('/api/itr-reports-gps/bulk-delete', { ids });
      } catch (err) {
        void fetchLocalState();
        throw err;
      }
    },
    [postJson, fetchLocalState, commitLocalPatch]
  );

  const importItrReportGpsRows = useCallback(
    async (rows: Array<Omit<ITRReportRecord, 'id'>>, mode: 'append' | 'replace') => {
      const wsId = workspaceIdRef.current;
      const current = stateRef.current;
      const prevLen = current.itrReportGpsRecords.length;
      const baseRowNo =
        mode === 'replace'
          ? 0
          : current.itrReportGpsRecords.reduce((max, r) => Math.max(max, r.rowNo || 0), 0);
      const nowIso = new Date().toISOString();
      const batchStamp = Date.now().toString(36);
      const prepared: ITRReportRecord[] = new Array(rows.length);
      for (let idx = 0; idx < rows.length; idx += 1) {
        prepared[idx] = {
          ...rows[idx],
          id: makeBatchRowId('repgps', batchStamp, idx),
          rowNo: baseRowNo + idx + 1,
          itrStatus: normalizeStatus(rows[idx].itrStatus ?? ''),
          updatedAt: nowIso,
        };
      }
      const nextRows =
        mode === 'replace' ? prepared : [...current.itrReportGpsRecords, ...prepared];
      const syncRes = syncItrReportToItr(current.itrGpsRecords, nextRows);
      const localPatch: Partial<AppStatePayload> = { itrReportGpsRecords: nextRows };
      const extraWrites: Array<() => Promise<unknown>> = [];
      if (syncRes.syncedCount > 0) {
        localPatch.itrGpsRecords = syncRes.updatedRecords;
      }
      commitLocalPatch(localPatch);

      if (wsId) {
        const callerUid = ownerIdRef.current || wsId;
        if (syncRes.syncedCount > 0) {
          extraWrites.push(() =>
            writeTableChunks(wsId, callerUid, 'itrGpsRecords', syncRes.updatedRecords)
          );
        }
        await persistCloudImport(
          wsId,
          callerUid,
          'itrReportGpsRecords',
          mode,
          prepared,
          nextRows,
          `ITR Report GPS (${prepared.length.toLocaleString('id-ID')} baris)`,
          extraWrites
        );
        return prepared.length;
      }
      return postCompactImport(
        '/api/itr-reports-gps/import',
        'itrReportGpsRecords',
        prepared,
        mode,
        prevLen
      );
    },
    [postCompactImport, persistCloudImport, commitLocalPatch]
  );

  const resetItrReportGpsTable = useCallback(
    async (action: 'empty' | 'restore') => {
      const buildLocalPatch = () => {
        const current = stateRef.current;
        const nextRows =
          action === 'empty'
            ? []
            : (getSeedRecordsForCollection('itr_report_gps_records') as ITRReportRecord[]);
        const localPatch: Partial<AppStatePayload> = { itrReportGpsRecords: nextRows };
        let syncedItrGps: ITRRecord[] | null = null;
        if (action === 'restore') {
          const syncRes = syncItrReportToItr(current.itrGpsRecords, nextRows);
          if (syncRes.syncedCount > 0) {
            syncedItrGps = syncRes.updatedRecords;
            localPatch.itrGpsRecords = syncedItrGps;
          }
        }
        return { nextRows, localPatch, syncedItrGps };
      };

      const wsId = workspaceIdRef.current;
      if (wsId) {
        const { nextRows, localPatch, syncedItrGps } = buildLocalPatch();
        const callerUid = ownerIdRef.current || wsId;
        const writes: Promise<unknown>[] = [
          writeTableChunks(wsId, callerUid, 'itrReportGpsRecords', nextRows),
        ];
        if (syncedItrGps) {
          writes.push(writeTableChunks(wsId, callerUid, 'itrGpsRecords', syncedItrGps));
        }
        commitLocalPatch(localPatch);
        await Promise.all(writes);
        return;
      }
      try {
        await postJson('/api/itr-reports-gps/reset', { action });
      } catch (err) {
        if (!isLocalServerUnavailableError(err)) throw err;
        commitLocalPatch(buildLocalPatch().localPatch);
      }
    },
    [postJson, commitLocalPatch]
  );

  // ---------------------------------------------------------------------------
  // 2c & 2d. SO WHOLESALE YUNA & SO WHOLESALE GPS
  // ---------------------------------------------------------------------------
  const updateSoWholesale = useCallback(
    async (
      stateKey: 'soWholesaleYunaRecords' | 'soWholesaleGpsRecords',
      basePath: string,
      id: string,
      patch: Partial<SoWholesaleRecord>
    ) => {
      const wsId = workspaceIdRef.current;
      const nowIso = new Date().toISOString();
      const nextRows = stateRef.current[stateKey].map((r) => {
        if (r.id !== id) return r;
        return {
          ...r,
          ...patch,
          soStatus: patch.soStatus !== undefined ? normalizeStatus(patch.soStatus) : r.soStatus,
          doStatus: patch.doStatus !== undefined ? normalizeStatus(patch.doStatus) : r.doStatus,
          soQty: patch.soQty !== undefined ? Number(patch.soQty) : r.soQty,
          doQty: patch.doQty !== undefined ? Number(patch.doQty) : r.doQty,
          updatedAt: nowIso,
        };
      });
      const localPatch: Partial<AppStatePayload> = { [stateKey]: nextRows };
      let syncedSoYunaRows: PoReportRecord[] | null = null;
      let syncedSoGpsRows: PoReportRecord[] | null = null;
      if (stateKey === 'soWholesaleYunaRecords') {
        const syncRes = syncSoWholesaleToPoReport(stateRef.current.soReportRecords, nextRows, {
          matchBySoNumberOnly: true,
        });
        if (syncRes.syncedCount > 0) {
          syncedSoYunaRows = applyDeliveryBrandRule(applyPoGpsFilterRule(syncRes.updatedRecords));
          localPatch.soReportRecords = syncedSoYunaRows;
        }
      } else if (stateKey === 'soWholesaleGpsRecords') {
        const syncRes = syncSoWholesaleToPoReport(stateRef.current.soGpsReportRecords, nextRows);
        if (syncRes.syncedCount > 0) {
          syncedSoGpsRows = applyDeliveryBrandRule(applyPoGpsFilterRule(syncRes.updatedRecords));
          localPatch.soGpsReportRecords = syncedSoGpsRows;
        }
      }
      commitLocalPatch(localPatch);
      if (wsId) {
        const callerUid = ownerIdRef.current || wsId;
        const writes: Promise<unknown>[] = [
          updateRowsInChunks(wsId, callerUid, stateKey, nextRows, [id]),
        ];
        if (syncedSoYunaRows) {
          writes.push(writeTableChunks(wsId, callerUid, 'soReportRecords', syncedSoYunaRows));
        }
        if (syncedSoGpsRows) {
          writes.push(writeTableChunks(wsId, callerUid, 'soGpsReportRecords', syncedSoGpsRows));
        }
        await Promise.all(writes);
        return;
      }
      try {
        await patchJson(`${basePath}/${encodeURIComponent(id)}`, patch);
      } catch (err) {
        void fetchLocalState();
        throw err;
      }
    },
    [patchJson, fetchLocalState, commitLocalPatch]
  );

  const bulkUpdateSoWholesaleCells = useCallback(
    async (
      stateKey: 'soWholesaleYunaRecords' | 'soWholesaleGpsRecords',
      basePath: string,
      updates: Array<{ rowId: string; colKey: keyof SoWholesaleRecord; value: string }>
    ) => {
      const wsId = workspaceIdRef.current;
      const byRow = new Map<string, Array<{ colKey: keyof SoWholesaleRecord; value: string }>>();
      for (const u of updates) {
        let list = byRow.get(u.rowId);
        if (!list) {
          list = [];
          byRow.set(u.rowId, list);
        }
        list.push({ colKey: u.colKey, value: u.value });
      }
      const nowIso = new Date().toISOString();
      const nextRows = stateRef.current[stateKey].map((r) => {
        const rowUpdates = byRow.get(r.id);
        if (!rowUpdates) return r;
        const next: SoWholesaleRecord = { ...r, updatedAt: nowIso };
        for (const u of rowUpdates) {
          if (u.colKey === 'soQty' || u.colKey === 'doQty') {
            next[u.colKey] = parseDecimal(u.value);
          } else if (u.colKey === 'soStatus' || u.colKey === 'doStatus') {
            next[u.colKey] = normalizeStatus(u.value);
          } else if (u.colKey !== 'id' && u.colKey !== 'rowNo' && u.colKey !== 'updatedAt') {
            (next as unknown as Record<string, unknown>)[u.colKey] = u.value;
          }
        }
        return next;
      });
      const localPatch: Partial<AppStatePayload> = { [stateKey]: nextRows };
      let syncedSoYunaRows: PoReportRecord[] | null = null;
      let syncedSoGpsRows: PoReportRecord[] | null = null;
      if (stateKey === 'soWholesaleYunaRecords') {
        const syncRes = syncSoWholesaleToPoReport(stateRef.current.soReportRecords, nextRows, {
          matchBySoNumberOnly: true,
        });
        if (syncRes.syncedCount > 0) {
          syncedSoYunaRows = applyDeliveryBrandRule(applyPoGpsFilterRule(syncRes.updatedRecords));
          localPatch.soReportRecords = syncedSoYunaRows;
        }
      } else if (stateKey === 'soWholesaleGpsRecords') {
        const syncRes = syncSoWholesaleToPoReport(stateRef.current.soGpsReportRecords, nextRows);
        if (syncRes.syncedCount > 0) {
          syncedSoGpsRows = applyDeliveryBrandRule(applyPoGpsFilterRule(syncRes.updatedRecords));
          localPatch.soGpsReportRecords = syncedSoGpsRows;
        }
      }
      commitLocalPatch(localPatch);
      if (wsId) {
        const callerUid = ownerIdRef.current || wsId;
        const writes: Promise<unknown>[] = [
          updateRowsInChunks(wsId, callerUid, stateKey, nextRows, Array.from(byRow.keys())),
        ];
        if (syncedSoYunaRows) {
          writes.push(writeTableChunks(wsId, callerUid, 'soReportRecords', syncedSoYunaRows));
        }
        if (syncedSoGpsRows) {
          writes.push(writeTableChunks(wsId, callerUid, 'soGpsReportRecords', syncedSoGpsRows));
        }
        await Promise.all(writes);
        return;
      }
      try {
        await postJson(`${basePath}/bulk-cells`, { updates });
      } catch (err) {
        void fetchLocalState();
        throw err;
      }
    },
    [postJson, fetchLocalState, commitLocalPatch]
  );

  const bulkDeleteSoWholesale = useCallback(
    async (
      stateKey: 'soWholesaleYunaRecords' | 'soWholesaleGpsRecords',
      basePath: string,
      ids: string[]
    ) => {
      const wsId = workspaceIdRef.current;
      const idSet = new Set(ids);
      const nextRows = stateRef.current[stateKey]
        .filter((r) => !idSet.has(r.id))
        .map((r, idx) => (r.rowNo === idx + 1 ? r : { ...r, rowNo: idx + 1 }));
      commitLocalPatch({ [stateKey]: nextRows } as Partial<AppStatePayload>);
      if (wsId) {
        await writeTableChunks(wsId, ownerIdRef.current || wsId, stateKey, nextRows);
        return;
      }
      try {
        await postJson(`${basePath}/bulk-delete`, { ids });
      } catch (err) {
        void fetchLocalState();
        throw err;
      }
    },
    [postJson, fetchLocalState, commitLocalPatch]
  );

  const importSoWholesaleRows = useCallback(
    async (
      stateKey: 'soWholesaleYunaRecords' | 'soWholesaleGpsRecords',
      basePath: string,
      idPrefix: string,
      rows: Array<Omit<SoWholesaleRecord, 'id'>>,
      mode: 'append' | 'replace'
    ) => {
      const wsId = workspaceIdRef.current;
      const currentRows = stateRef.current[stateKey];
      const prevLen = currentRows.length;
      const baseRowNo =
        mode === 'replace'
          ? 0
          : currentRows.reduce((max, r) => Math.max(max, r.rowNo || 0), 0);
      const nowIso = new Date().toISOString();
      const batchStamp = Date.now().toString(36);
      const prepared: SoWholesaleRecord[] = new Array(rows.length);
      for (let idx = 0; idx < rows.length; idx += 1) {
        prepared[idx] = {
          ...rows[idx],
          id: makeBatchRowId(idPrefix, batchStamp, idx),
          rowNo: baseRowNo + idx + 1,
          soStatus: normalizeStatus(rows[idx].soStatus ?? ''),
          doStatus: normalizeStatus(rows[idx].doStatus ?? ''),
          updatedAt: nowIso,
        };
      }
      const nextRows = mode === 'replace' ? prepared : [...currentRows, ...prepared];
      const localPatch: Partial<AppStatePayload> = { [stateKey]: nextRows };
      let syncedSoYunaRows: PoReportRecord[] | null = null;
      let syncedSoGpsRows: PoReportRecord[] | null = null;
      if (stateKey === 'soWholesaleYunaRecords') {
        const syncRes = syncSoWholesaleToPoReport(stateRef.current.soReportRecords, nextRows, {
          matchBySoNumberOnly: true,
        });
        if (syncRes.syncedCount > 0) {
          syncedSoYunaRows = applyDeliveryBrandRule(applyPoGpsFilterRule(syncRes.updatedRecords));
          localPatch.soReportRecords = syncedSoYunaRows;
        }
      } else if (stateKey === 'soWholesaleGpsRecords') {
        const syncRes = syncSoWholesaleToPoReport(stateRef.current.soGpsReportRecords, nextRows);
        if (syncRes.syncedCount > 0) {
          syncedSoGpsRows = applyDeliveryBrandRule(applyPoGpsFilterRule(syncRes.updatedRecords));
          localPatch.soGpsReportRecords = syncedSoGpsRows;
        }
      }
      commitLocalPatch(localPatch);

      if (wsId) {
        const callerUid = ownerIdRef.current || wsId;
        const extraWrites: Array<() => Promise<unknown>> = [];
        if (syncedSoYunaRows) {
          const rowsToWrite = syncedSoYunaRows;
          extraWrites.push(() =>
            writeTableChunks(wsId, callerUid, 'soReportRecords', rowsToWrite)
          );
        }
        if (syncedSoGpsRows) {
          const rowsToWrite = syncedSoGpsRows;
          extraWrites.push(() =>
            writeTableChunks(wsId, callerUid, 'soGpsReportRecords', rowsToWrite)
          );
        }
        await persistCloudImport(
          wsId,
          callerUid,
          stateKey,
          mode,
          prepared,
          nextRows,
          `SO Wholesale (${prepared.length.toLocaleString('id-ID')} baris)`,
          extraWrites
        );
        return prepared.length;
      }
      return postCompactImport(`${basePath}/import`, stateKey, prepared, mode, prevLen);
    },
    [postCompactImport, persistCloudImport, commitLocalPatch]
  );

  const resetSoWholesaleTable = useCallback(
    async (
      stateKey: 'soWholesaleYunaRecords' | 'soWholesaleGpsRecords',
      basePath: string,
      collectionName: 'so_wholesale_yuna_records' | 'so_wholesale_gps_records',
      action: 'empty' | 'restore'
    ) => {
      const buildLocalPatch = () => {
        const nextRows =
          action === 'empty'
            ? []
            : (getSeedRecordsForCollection(collectionName) as SoWholesaleRecord[]);
        const localPatch: Partial<AppStatePayload> = { [stateKey]: nextRows };
        let syncedSoYunaRows: PoReportRecord[] | null = null;
        let syncedSoGpsRows: PoReportRecord[] | null = null;
        if (action === 'restore' && stateKey === 'soWholesaleYunaRecords') {
          const syncRes = syncSoWholesaleToPoReport(stateRef.current.soReportRecords, nextRows, {
            matchBySoNumberOnly: true,
          });
          if (syncRes.syncedCount > 0) {
            syncedSoYunaRows = applyDeliveryBrandRule(applyPoGpsFilterRule(syncRes.updatedRecords));
            localPatch.soReportRecords = syncedSoYunaRows;
          }
        } else if (action === 'restore' && stateKey === 'soWholesaleGpsRecords') {
          const syncRes = syncSoWholesaleToPoReport(stateRef.current.soGpsReportRecords, nextRows);
          if (syncRes.syncedCount > 0) {
            syncedSoGpsRows = applyDeliveryBrandRule(applyPoGpsFilterRule(syncRes.updatedRecords));
            localPatch.soGpsReportRecords = syncedSoGpsRows;
          }
        }
        return { nextRows, localPatch, syncedSoYunaRows, syncedSoGpsRows };
      };

      const wsId = workspaceIdRef.current;
      if (wsId) {
        const { nextRows, localPatch, syncedSoYunaRows, syncedSoGpsRows } = buildLocalPatch();
        commitLocalPatch(localPatch);
        const callerUid = ownerIdRef.current || wsId;
        const writes: Promise<unknown>[] = [writeTableChunks(wsId, callerUid, stateKey, nextRows)];
        if (syncedSoYunaRows) {
          writes.push(writeTableChunks(wsId, callerUid, 'soReportRecords', syncedSoYunaRows));
        }
        if (syncedSoGpsRows) {
          writes.push(writeTableChunks(wsId, callerUid, 'soGpsReportRecords', syncedSoGpsRows));
        }
        await Promise.all(writes);
        return;
      }
      try {
        await postJson(`${basePath}/reset`, { action });
      } catch (err) {
        if (!isLocalServerUnavailableError(err)) throw err;
        commitLocalPatch(buildLocalPatch().localPatch);
      }
    },
    [postJson, commitLocalPatch]
  );

  const updateSoWholesaleYuna = useCallback(
    (id: string, patch: Partial<SoWholesaleRecord>) =>
      updateSoWholesale('soWholesaleYunaRecords', '/api/so-wholesale-yuna', id, patch),
    [updateSoWholesale]
  );
  const bulkUpdateSoWholesaleYunaCells = useCallback(
    (updates: Array<{ rowId: string; colKey: keyof SoWholesaleRecord; value: string }>) =>
      bulkUpdateSoWholesaleCells('soWholesaleYunaRecords', '/api/so-wholesale-yuna', updates),
    [bulkUpdateSoWholesaleCells]
  );
  const bulkDeleteSoWholesaleYuna = useCallback(
    (ids: string[]) => bulkDeleteSoWholesale('soWholesaleYunaRecords', '/api/so-wholesale-yuna', ids),
    [bulkDeleteSoWholesale]
  );
  const importSoWholesaleYunaRows = useCallback(
    (rows: Array<Omit<SoWholesaleRecord, 'id'>>, mode: 'append' | 'replace') =>
      importSoWholesaleRows(
        'soWholesaleYunaRecords',
        '/api/so-wholesale-yuna',
        'sowy',
        rows,
        mode
      ),
    [importSoWholesaleRows]
  );
  const resetSoWholesaleYunaTable = useCallback(
    (action: 'empty' | 'restore') =>
      resetSoWholesaleTable(
        'soWholesaleYunaRecords',
        '/api/so-wholesale-yuna',
        'so_wholesale_yuna_records',
        action
      ),
    [resetSoWholesaleTable]
  );

  const updateSoWholesaleGps = useCallback(
    (id: string, patch: Partial<SoWholesaleRecord>) =>
      updateSoWholesale('soWholesaleGpsRecords', '/api/so-wholesale-gps', id, patch),
    [updateSoWholesale]
  );
  const bulkUpdateSoWholesaleGpsCells = useCallback(
    (updates: Array<{ rowId: string; colKey: keyof SoWholesaleRecord; value: string }>) =>
      bulkUpdateSoWholesaleCells('soWholesaleGpsRecords', '/api/so-wholesale-gps', updates),
    [bulkUpdateSoWholesaleCells]
  );
  const bulkDeleteSoWholesaleGps = useCallback(
    (ids: string[]) => bulkDeleteSoWholesale('soWholesaleGpsRecords', '/api/so-wholesale-gps', ids),
    [bulkDeleteSoWholesale]
  );
  const importSoWholesaleGpsRows = useCallback(
    (rows: Array<Omit<SoWholesaleRecord, 'id'>>, mode: 'append' | 'replace') =>
      importSoWholesaleRows(
        'soWholesaleGpsRecords',
        '/api/so-wholesale-gps',
        'sowg',
        rows,
        mode
      ),
    [importSoWholesaleRows]
  );
  const resetSoWholesaleGpsTable = useCallback(
    (action: 'empty' | 'restore') =>
      resetSoWholesaleTable(
        'soWholesaleGpsRecords',
        '/api/so-wholesale-gps',
        'so_wholesale_gps_records',
        action
      ),
    [resetSoWholesaleTable]
  );

  // ---------------------------------------------------------------------------
  // 3. SO
  // ---------------------------------------------------------------------------
  const updateSoReport = useCallback(
    async (id: string, patch: Partial<PoReportRecord>) => {
      const wsId = workspaceIdRef.current;
      const current = stateRef.current;
      const existingRec = current.soReportRecords.find((r) => r.id === id);
      let effectivePatch: Partial<PoReportRecord> = { ...patch };

      if (existingRec) {
        const draftWithBrand = syncDeliveryBrandAfterBrandEdit(
          existingRec,
          { ...existingRec, ...effectivePatch },
          patch.brand !== undefined,
          patch.deliveryBrand !== undefined
        );
        if (draftWithBrand.deliveryBrand !== (effectivePatch.deliveryBrand ?? existingRec.deliveryBrand)) {
          effectivePatch = { ...effectivePatch, deliveryBrand: draftWithBrand.deliveryBrand };
        }
      }

      if (
        wsId &&
        existingRec &&
        (patch.storeCode !== undefined ||
          patch.poGps !== undefined ||
          patch.soYuna !== undefined ||
          patch.toNumber !== undefined)
      ) {
        const draft: PoReportRecord = { ...existingRec, ...effectivePatch };
        let synced = applyDeliveryBrandRule(applyPoGpsFilterRule([draft]));
        synced = syncItrListToPoReport(synced, current.itrListRecords).updatedRecords;
        synced = syncSoWholesaleToPoReport(synced, current.soWholesaleYunaRecords, {
          matchBySoNumberOnly: true,
        }).updatedRecords;
        synced = syncStoresToPoReport(synced, current.stores).updatedRecords;
        synced = syncIntercompanyToPoReport(synced, current.intercompanyReportRecords).updatedRecords;
        synced = applyDeliveryBrandRule(applyPoGpsFilterRule(synced));
        if (synced[0]) {
          effectivePatch = { ...synced[0] };
        }
      }

      const nowIso = new Date().toISOString();
      const nextRows = current.soReportRecords.map((r) =>
        r.id === id ? { ...r, ...effectivePatch, updatedAt: nowIso } : r
      );
      commitLocalPatch({ soReportRecords: nextRows });

      if (wsId) {
        await updateRowsInChunks(
          wsId,
          ownerIdRef.current || wsId,
          'soReportRecords',
          nextRows,
          [id]
        );
        return;
      }
      try {
        await patchJson(`/api/po-reports/${encodeURIComponent(id)}`, patch);
      } catch (err) {
        void fetchLocalState();
        throw err;
      }
    },
    [patchJson, fetchLocalState, commitLocalPatch]
  );

  const bulkUpdateSoReportCells = useCallback(
    async (updates: Array<{ rowId: string; colKey: keyof PoReportRecord; value: string }>) => {
      const wsId = workspaceIdRef.current;
      const byRow = new Map<string, Array<{ colKey: keyof PoReportRecord; value: string }>>();
      for (const u of updates) {
        let list = byRow.get(u.rowId);
        if (!list) {
          list = [];
          byRow.set(u.rowId, list);
        }
        list.push({ colKey: u.colKey, value: u.value });
      }
      const nowIso = new Date().toISOString();
      const current = stateRef.current;
      let nextRows = current.soReportRecords.map((r) => {
        const rowUpdates = byRow.get(r.id);
        if (!rowUpdates) return r;
        const next: PoReportRecord = { ...r, updatedAt: nowIso };
        let touchedFilter = false;
        let touchedBrand = false;
        let touchedDeliveryBrand = false;
        for (const u of rowUpdates) {
          if (u.colKey === 'filter') touchedFilter = true;
          if (u.colKey === 'brand') touchedBrand = true;
          if (u.colKey === 'deliveryBrand') touchedDeliveryBrand = true;
          if (PO_NUMERIC_KEYS.has(u.colKey)) {
            (next as unknown as Record<string, unknown>)[u.colKey] = parseDecimal(u.value);
          } else if (u.colKey !== 'id' && u.colKey !== 'rowNo' && u.colKey !== 'updatedAt') {
            (next as unknown as Record<string, unknown>)[u.colKey] = u.value;
          }
        }
        if (next.poGps && next.poGps.trim() !== '' && !touchedFilter) {
          next.filter = 'YUNA REGULAR';
        }
        return syncDeliveryBrandAfterBrandEdit(r, next, touchedBrand, touchedDeliveryBrand);
      });
      if (wsId) {
        nextRows = syncSoWholesaleToPoReport(nextRows, current.soWholesaleYunaRecords, {
          matchBySoNumberOnly: true,
        }).updatedRecords;
        nextRows = syncIntercompanyToPoReport(
          nextRows,
          current.intercompanyReportRecords
        ).updatedRecords;
        nextRows = applyDeliveryBrandRule(applyPoGpsFilterRule(nextRows));
      }
      commitLocalPatch({ soReportRecords: nextRows });

      if (wsId) {
        await updateRowsInChunks(
          wsId,
          ownerIdRef.current || wsId,
          'soReportRecords',
          nextRows,
          Array.from(byRow.keys())
        );
        return;
      }
      try {
        await postJson('/api/po-reports/bulk-cells', { updates });
      } catch (err) {
        void fetchLocalState();
        throw err;
      }
    },
    [postJson, fetchLocalState, commitLocalPatch]
  );

  const bulkDeleteSoReport = useCallback(
    async (ids: string[]) => {
      const wsId = workspaceIdRef.current;
      const idSet = new Set(ids);
      const nextRows = stateRef.current.soReportRecords.filter((r) => !idSet.has(r.id));
      commitLocalPatch({ soReportRecords: nextRows });
      if (wsId) {
        await writeTableChunks(wsId, ownerIdRef.current || wsId, 'soReportRecords', nextRows);
        return;
      }
      try {
        await postJson('/api/po-reports/bulk-delete', { ids });
      } catch (err) {
        void fetchLocalState();
        throw err;
      }
    },
    [postJson, fetchLocalState, commitLocalPatch]
  );

  const importSoReportRows = useCallback(
    async (rows: Array<Omit<PoReportRecord, 'id'>>, mode: 'append' | 'replace') => {
      const wsId = workspaceIdRef.current;
      const current = stateRef.current;
      const prevLen = current.soReportRecords.length;
      const baseRowNo =
        mode === 'replace'
          ? 0
          : current.soReportRecords.reduce((max, r) => Math.max(max, r.rowNo || 0), 0);
      const nowIso = new Date().toISOString();
      const batchStamp = Date.now().toString(36);
      const prepared: PoReportRecord[] = new Array(rows.length);
      for (let idx = 0; idx < rows.length; idx += 1) {
        prepared[idx] = {
          ...rows[idx],
          id: makeBatchRowId('so', batchStamp, idx),
          rowNo: baseRowNo + idx + 1,
          updatedAt: nowIso,
        };
      }
      let synced = applyDeliveryBrandRule(applyPoGpsFilterRule(prepared));
      synced = syncItrListToPoReport(synced, current.itrListRecords).updatedRecords;
      synced = syncSoWholesaleToPoReport(synced, current.soWholesaleYunaRecords, {
        matchBySoNumberOnly: true,
      }).updatedRecords;
      synced = syncStoresToPoReport(synced, current.stores).updatedRecords;
      synced = syncIntercompanyToPoReport(synced, current.intercompanyReportRecords).updatedRecords;
      synced = applyDeliveryBrandRule(applyPoGpsFilterRule(synced));

      const nextRows = mode === 'replace' ? synced : [...current.soReportRecords, ...synced];
      commitLocalPatch({ soReportRecords: nextRows });

      if (wsId) {
        await persistCloudImport(
          wsId,
          ownerIdRef.current || wsId,
          'soReportRecords',
          mode,
          synced,
          nextRows,
          `SO YUNA (${synced.length.toLocaleString('id-ID')} baris)`
        );
        return synced.length;
      }
      return postCompactImport('/api/po-reports/import', 'soReportRecords', synced, mode, prevLen);
    },
    [postCompactImport, persistCloudImport, commitLocalPatch]
  );

  const syncSoItrAndStores = useCallback(async () => {
    const wsId = workspaceIdRef.current;
    if (wsId) {
      const current = stateRef.current;
      const listRes = syncItrListToPoReport(current.soReportRecords, current.itrListRecords);
      const storeRes = syncStoresToPoReport(listRes.updatedRecords, current.stores);
      const finalRows = applyDeliveryBrandRule(applyPoGpsFilterRule(storeRes.updatedRecords));
      const prevById = new Map(current.soReportRecords.map((r) => [r.id, r]));
      const changedCount = finalRows.filter((r) => prevById.get(r.id) !== r).length;
      if (changedCount === 0) return 0;
      commitLocalPatch({ soReportRecords: finalRows });
      await writeTableChunks(wsId, ownerIdRef.current || wsId, 'soReportRecords', finalRows);
      return changedCount;
    }
    const data = await postJson<{ syncedCount: number }>('/api/po-reports/sync-itr-stores');
    return data.syncedCount;
  }, [postJson, commitLocalPatch]);

  const syncSoFromIntercompany = useCallback(async () => {
    const wsId = workspaceIdRef.current;
    if (wsId) {
      const current = stateRef.current;
      const res = syncIntercompanyToPoReport(
        current.soReportRecords,
        current.intercompanyReportRecords
      );
      if (res.syncedCount === 0) return 0;
      commitLocalPatch({ soReportRecords: res.updatedRecords });
      await writeTableChunks(wsId, ownerIdRef.current || wsId, 'soReportRecords', res.updatedRecords);
      return res.syncedCount;
    }
    const data = await postJson<{ syncedCount: number }>('/api/po-reports/sync-intercompany');
    return data.syncedCount;
  }, [postJson, commitLocalPatch]);

  const syncSoFromSoWholesaleYuna = useCallback(async () => {
    const wsId = workspaceIdRef.current;
    if (wsId) {
      const current = stateRef.current;
      const res = syncSoWholesaleToPoReport(
        current.soReportRecords,
        current.soWholesaleYunaRecords,
        { matchBySoNumberOnly: true }
      );
      if (res.syncedCount === 0) return 0;
      const finalRows = applyDeliveryBrandRule(applyPoGpsFilterRule(res.updatedRecords));
      commitLocalPatch({ soReportRecords: finalRows });
      await writeTableChunks(wsId, ownerIdRef.current || wsId, 'soReportRecords', finalRows);
      return res.syncedCount;
    }
    const data = await postJson<{ syncedCount: number }>('/api/po-reports/sync-so-wholesale-yuna');
    return data.syncedCount;
  }, [postJson, commitLocalPatch]);

  const resetSoReportTable = useCallback(
    async (action: 'empty' | 'restore') => {
      const computeNextRows = (): PoReportRecord[] => {
        if (action !== 'restore') return [];
        const current = stateRef.current;
        let restored = applyDeliveryBrandRule(
          applyPoGpsFilterRule(
            getSeedRecordsForCollection('so_report_records') as PoReportRecord[]
          )
        );
        restored = syncItrListToPoReport(restored, current.itrListRecords).updatedRecords;
        restored = syncSoWholesaleToPoReport(restored, current.soWholesaleYunaRecords, {
          matchBySoNumberOnly: true,
        }).updatedRecords;
        restored = syncStoresToPoReport(restored, current.stores).updatedRecords;
        restored = syncIntercompanyToPoReport(
          restored,
          current.intercompanyReportRecords
        ).updatedRecords;
        return applyDeliveryBrandRule(applyPoGpsFilterRule(restored));
      };

      const wsId = workspaceIdRef.current;
      if (wsId) {
        const nextRows = computeNextRows();
        commitLocalPatch({ soReportRecords: nextRows });
        await writeTableChunks(wsId, ownerIdRef.current || wsId, 'soReportRecords', nextRows);
        return;
      }
      try {
        await postJson('/api/po-reports/reset', { action });
      } catch (err) {
        if (!isLocalServerUnavailableError(err)) throw err;
        commitLocalPatch({ soReportRecords: computeNextRows() });
      }
    },
    [postJson, commitLocalPatch]
  );

  // ---------------------------------------------------------------------------
  // 3b. SO GPS (Duplicate of SO linked to SO WHOLESALE GPS)
  // ---------------------------------------------------------------------------
  const updateSoGpsReport = useCallback(
    async (id: string, patch: Partial<PoReportRecord>) => {
      const wsId = workspaceIdRef.current;
      const current = stateRef.current;
      const existingRec = current.soGpsReportRecords.find((r) => r.id === id);
      let effectivePatch: Partial<PoReportRecord> = { ...patch };

      if (existingRec) {
        const draftWithBrand = syncDeliveryBrandAfterBrandEdit(
          existingRec,
          { ...existingRec, ...effectivePatch },
          patch.brand !== undefined,
          patch.deliveryBrand !== undefined
        );
        if (
          draftWithBrand.deliveryBrand !== (effectivePatch.deliveryBrand ?? existingRec.deliveryBrand)
        ) {
          effectivePatch = { ...effectivePatch, deliveryBrand: draftWithBrand.deliveryBrand };
        }
      }

      if (
        wsId &&
        existingRec &&
        (patch.storeCode !== undefined ||
          patch.poGps !== undefined ||
          patch.soYuna !== undefined ||
          patch.doYuna !== undefined)
      ) {
        const draft: PoReportRecord = { ...existingRec, ...effectivePatch };
        let synced = applyDeliveryBrandRule(applyPoGpsFilterRule([draft]));
        synced = syncItrListToPoReport(synced, current.itrListRecords).updatedRecords;
        synced = syncSoWholesaleToPoReport(synced, current.soWholesaleGpsRecords).updatedRecords;
        synced = syncStoresToPoReport(synced, current.stores).updatedRecords;
        synced = applyDeliveryBrandRule(applyPoGpsFilterRule(synced));
        if (synced[0]) {
          effectivePatch = { ...synced[0] };
        }
      }

      const nowIso = new Date().toISOString();
      const nextRows = current.soGpsReportRecords.map((r) =>
        r.id === id ? { ...r, ...effectivePatch, updatedAt: nowIso } : r
      );
      commitLocalPatch({ soGpsReportRecords: nextRows });

      if (wsId) {
        await updateRowsInChunks(
          wsId,
          ownerIdRef.current || wsId,
          'soGpsReportRecords',
          nextRows,
          [id]
        );
        return;
      }
      try {
        await patchJson(`/api/po-reports-gps/${encodeURIComponent(id)}`, patch);
      } catch (err) {
        void fetchLocalState();
        throw err;
      }
    },
    [patchJson, fetchLocalState, commitLocalPatch]
  );

  const bulkUpdateSoGpsReportCells = useCallback(
    async (updates: Array<{ rowId: string; colKey: keyof PoReportRecord; value: string }>) => {
      const wsId = workspaceIdRef.current;
      const byRow = new Map<string, Array<{ colKey: keyof PoReportRecord; value: string }>>();
      for (const u of updates) {
        let list = byRow.get(u.rowId);
        if (!list) {
          list = [];
          byRow.set(u.rowId, list);
        }
        list.push({ colKey: u.colKey, value: u.value });
      }
      const nowIso = new Date().toISOString();
      const current = stateRef.current;
      let nextRows = current.soGpsReportRecords.map((r) => {
        const rowUpdates = byRow.get(r.id);
        if (!rowUpdates) return r;
        const next: PoReportRecord = { ...r, updatedAt: nowIso };
        let touchedFilter = false;
        let touchedBrand = false;
        let touchedDeliveryBrand = false;
        for (const u of rowUpdates) {
          if (u.colKey === 'filter') touchedFilter = true;
          if (u.colKey === 'brand') touchedBrand = true;
          if (u.colKey === 'deliveryBrand') touchedDeliveryBrand = true;
          if (PO_NUMERIC_KEYS.has(u.colKey)) {
            (next as unknown as Record<string, unknown>)[u.colKey] = parseDecimal(u.value);
          } else if (u.colKey !== 'id' && u.colKey !== 'rowNo' && u.colKey !== 'updatedAt') {
            (next as unknown as Record<string, unknown>)[u.colKey] = u.value;
          }
        }
        if (next.poGps && next.poGps.trim() !== '' && !touchedFilter) {
          next.filter = 'YUNA REGULAR';
        }
        return syncDeliveryBrandAfterBrandEdit(r, next, touchedBrand, touchedDeliveryBrand);
      });
      if (wsId) {
        nextRows = syncSoWholesaleToPoReport(nextRows, current.soWholesaleGpsRecords).updatedRecords;
        nextRows = applyDeliveryBrandRule(applyPoGpsFilterRule(nextRows));
      }
      commitLocalPatch({ soGpsReportRecords: nextRows });

      if (wsId) {
        await updateRowsInChunks(
          wsId,
          ownerIdRef.current || wsId,
          'soGpsReportRecords',
          nextRows,
          Array.from(byRow.keys())
        );
        return;
      }
      try {
        await postJson('/api/po-reports-gps/bulk-cells', { updates });
      } catch (err) {
        void fetchLocalState();
        throw err;
      }
    },
    [postJson, fetchLocalState, commitLocalPatch]
  );

  const bulkDeleteSoGpsReport = useCallback(
    async (ids: string[]) => {
      const wsId = workspaceIdRef.current;
      const idSet = new Set(ids);
      const nextRows = stateRef.current.soGpsReportRecords.filter((r) => !idSet.has(r.id));
      commitLocalPatch({ soGpsReportRecords: nextRows });
      if (wsId) {
        await writeTableChunks(wsId, ownerIdRef.current || wsId, 'soGpsReportRecords', nextRows);
        return;
      }
      try {
        await postJson('/api/po-reports-gps/bulk-delete', { ids });
      } catch (err) {
        void fetchLocalState();
        throw err;
      }
    },
    [postJson, fetchLocalState, commitLocalPatch]
  );

  const importSoGpsReportRows = useCallback(
    async (rows: Array<Omit<PoReportRecord, 'id'>>, mode: 'append' | 'replace') => {
      const wsId = workspaceIdRef.current;
      const current = stateRef.current;
      const prevLen = current.soGpsReportRecords.length;
      const baseRowNo =
        mode === 'replace'
          ? 0
          : current.soGpsReportRecords.reduce((max, r) => Math.max(max, r.rowNo || 0), 0);
      const nowIso = new Date().toISOString();
      const batchStamp = Date.now().toString(36);
      const prepared: PoReportRecord[] = new Array(rows.length);
      for (let idx = 0; idx < rows.length; idx += 1) {
        prepared[idx] = {
          ...rows[idx],
          id: makeBatchRowId('sogps', batchStamp, idx),
          rowNo: baseRowNo + idx + 1,
          updatedAt: nowIso,
        };
      }
      let synced = applyDeliveryBrandRule(applyPoGpsFilterRule(prepared));
      synced = syncItrListToPoReport(synced, current.itrListRecords).updatedRecords;
      synced = syncSoWholesaleToPoReport(synced, current.soWholesaleGpsRecords).updatedRecords;
      synced = syncStoresToPoReport(synced, current.stores).updatedRecords;
      synced = applyDeliveryBrandRule(applyPoGpsFilterRule(synced));

      const nextRows = mode === 'replace' ? synced : [...current.soGpsReportRecords, ...synced];
      commitLocalPatch({ soGpsReportRecords: nextRows });

      if (wsId) {
        await persistCloudImport(
          wsId,
          ownerIdRef.current || wsId,
          'soGpsReportRecords',
          mode,
          synced,
          nextRows,
          `SO GPS (${synced.length.toLocaleString('id-ID')} baris)`
        );
        return synced.length;
      }
      return postCompactImport(
        '/api/po-reports-gps/import',
        'soGpsReportRecords',
        synced,
        mode,
        prevLen
      );
    },
    [postCompactImport, persistCloudImport, commitLocalPatch]
  );

  const syncSoGpsItrAndStores = useCallback(async () => {
    const wsId = workspaceIdRef.current;
    if (wsId) {
      const current = stateRef.current;
      const listRes = syncItrListToPoReport(current.soGpsReportRecords, current.itrListRecords);
      const storeRes = syncStoresToPoReport(listRes.updatedRecords, current.stores);
      const finalRows = applyDeliveryBrandRule(applyPoGpsFilterRule(storeRes.updatedRecords));
      const prevById = new Map(current.soGpsReportRecords.map((r) => [r.id, r]));
      const changedCount = finalRows.filter((r) => prevById.get(r.id) !== r).length;
      if (changedCount === 0) return 0;
      commitLocalPatch({ soGpsReportRecords: finalRows });
      await writeTableChunks(wsId, ownerIdRef.current || wsId, 'soGpsReportRecords', finalRows);
      return changedCount;
    }
    const data = await postJson<{ syncedCount: number }>('/api/po-reports-gps/sync-itr-stores');
    return data.syncedCount;
  }, [postJson, commitLocalPatch]);

  const syncSoGpsFromSoWholesaleGps = useCallback(async () => {
    const wsId = workspaceIdRef.current;
    if (wsId) {
      const current = stateRef.current;
      const res = syncSoWholesaleToPoReport(
        current.soGpsReportRecords,
        current.soWholesaleGpsRecords
      );
      if (res.syncedCount === 0) return 0;
      const finalRows = applyDeliveryBrandRule(applyPoGpsFilterRule(res.updatedRecords));
      commitLocalPatch({ soGpsReportRecords: finalRows });
      await writeTableChunks(wsId, ownerIdRef.current || wsId, 'soGpsReportRecords', finalRows);
      return res.syncedCount;
    }
    const data = await postJson<{ syncedCount: number }>(
      '/api/po-reports-gps/sync-so-wholesale-gps'
    );
    return data.syncedCount;
  }, [postJson, commitLocalPatch]);

  const resetSoGpsReportTable = useCallback(
    async (action: 'empty' | 'restore') => {
      const computeNextRows = (): PoReportRecord[] => {
        if (action !== 'restore') return [];
        const current = stateRef.current;
        let restored = applyDeliveryBrandRule(
          applyPoGpsFilterRule(
            getSeedRecordsForCollection('so_gps_report_records') as PoReportRecord[]
          )
        );
        restored = syncItrListToPoReport(restored, current.itrListRecords).updatedRecords;
        restored = syncSoWholesaleToPoReport(
          restored,
          current.soWholesaleGpsRecords
        ).updatedRecords;
        restored = syncStoresToPoReport(restored, current.stores).updatedRecords;
        return applyDeliveryBrandRule(applyPoGpsFilterRule(restored));
      };

      const wsId = workspaceIdRef.current;
      if (wsId) {
        const nextRows = computeNextRows();
        commitLocalPatch({ soGpsReportRecords: nextRows });
        await writeTableChunks(wsId, ownerIdRef.current || wsId, 'soGpsReportRecords', nextRows);
        return;
      }
      try {
        await postJson('/api/po-reports-gps/reset', { action });
      } catch (err) {
        if (!isLocalServerUnavailableError(err)) throw err;
        commitLocalPatch({ soGpsReportRecords: computeNextRows() });
      }
    },
    [postJson, commitLocalPatch]
  );

  // ---------------------------------------------------------------------------
  // 4. Intercompany Report
  // ---------------------------------------------------------------------------
  const updateIntercompany = useCallback(
    async (id: string, patch: Partial<PoReportRecord>) => {
      const wsId = workspaceIdRef.current;
      const nowIso = new Date().toISOString();
      const nextRows = stateRef.current.intercompanyReportRecords.map((r) =>
        r.id === id ? { ...r, ...patch, updatedAt: nowIso } : r
      );
      commitLocalPatch({ intercompanyReportRecords: nextRows });
      if (wsId) {
        await updateRowsInChunks(
          wsId,
          ownerIdRef.current || wsId,
          'intercompanyReportRecords',
          nextRows,
          [id]
        );
        return;
      }
      try {
        await patchJson(`/api/intercompany-reports/${encodeURIComponent(id)}`, patch);
      } catch (err) {
        void fetchLocalState();
        throw err;
      }
    },
    [patchJson, fetchLocalState, commitLocalPatch]
  );

  const bulkUpdateIntercompanyCells = useCallback(
    async (updates: Array<{ rowId: string; colKey: keyof PoReportRecord; value: string }>) => {
      const wsId = workspaceIdRef.current;
      const byRow = new Map<string, Array<{ colKey: keyof PoReportRecord; value: string }>>();
      for (const u of updates) {
        let list = byRow.get(u.rowId);
        if (!list) {
          list = [];
          byRow.set(u.rowId, list);
        }
        list.push({ colKey: u.colKey, value: u.value });
      }
      const nowIso = new Date().toISOString();
      const nextRows = stateRef.current.intercompanyReportRecords.map((r) => {
        const rowUpdates = byRow.get(r.id);
        if (!rowUpdates) return r;
        const next: PoReportRecord = { ...r, updatedAt: nowIso };
        for (const u of rowUpdates) {
          if (PO_NUMERIC_KEYS.has(u.colKey)) {
            (next as unknown as Record<string, unknown>)[u.colKey] = parseDecimal(u.value);
          } else if (u.colKey !== 'id' && u.colKey !== 'rowNo' && u.colKey !== 'updatedAt') {
            (next as unknown as Record<string, unknown>)[u.colKey] = u.value;
          }
        }
        return next;
      });
      commitLocalPatch({ intercompanyReportRecords: nextRows });
      if (wsId) {
        await updateRowsInChunks(
          wsId,
          ownerIdRef.current || wsId,
          'intercompanyReportRecords',
          nextRows,
          Array.from(byRow.keys())
        );
        return;
      }
      try {
        await postJson('/api/intercompany-reports/bulk-cells', { updates });
      } catch (err) {
        void fetchLocalState();
        throw err;
      }
    },
    [postJson, fetchLocalState, commitLocalPatch]
  );

  const bulkDeleteIntercompany = useCallback(
    async (ids: string[]) => {
      const wsId = workspaceIdRef.current;
      const idSet = new Set(ids);
      const nextRows = stateRef.current.intercompanyReportRecords.filter((r) => !idSet.has(r.id));
      commitLocalPatch({ intercompanyReportRecords: nextRows });
      if (wsId) {
        await writeTableChunks(
          wsId,
          ownerIdRef.current || wsId,
          'intercompanyReportRecords',
          nextRows
        );
        return;
      }
      try {
        await postJson('/api/intercompany-reports/bulk-delete', { ids });
      } catch (err) {
        void fetchLocalState();
        throw err;
      }
    },
    [postJson, fetchLocalState, commitLocalPatch]
  );

  const importIntercompanyRows = useCallback(
    async (rows: Array<Omit<PoReportRecord, 'id'>>, mode: 'append' | 'replace') => {
      const wsId = workspaceIdRef.current;
      const current = stateRef.current;
      const prevLen = current.intercompanyReportRecords.length;
      const baseRowNo =
        mode === 'replace'
          ? 0
          : current.intercompanyReportRecords.reduce((max, r) => Math.max(max, r.rowNo || 0), 0);
      const nowIso = new Date().toISOString();
      const batchStamp = Date.now().toString(36);
      const prepared: PoReportRecord[] = new Array(rows.length);
      for (let idx = 0; idx < rows.length; idx += 1) {
        prepared[idx] = {
          ...rows[idx],
          id: makeBatchRowId('ic', batchStamp, idx),
          rowNo: baseRowNo + idx + 1,
          updatedAt: nowIso,
        };
      }
      const nextRows =
        mode === 'replace' ? prepared : [...current.intercompanyReportRecords, ...prepared];
      const syncRes = syncIntercompanyToPoReport(current.soReportRecords, nextRows);
      const localPatch: Partial<AppStatePayload> = { intercompanyReportRecords: nextRows };
      if (syncRes.syncedCount > 0) {
        localPatch.soReportRecords = syncRes.updatedRecords;
      }
      commitLocalPatch(localPatch);

      if (wsId) {
        const callerUid = ownerIdRef.current || wsId;
        const extraWrites: Array<() => Promise<unknown>> = [];
        if (syncRes.syncedCount > 0) {
          extraWrites.push(() =>
            writeTableChunks(wsId, callerUid, 'soReportRecords', syncRes.updatedRecords)
          );
        }
        await persistCloudImport(
          wsId,
          callerUid,
          'intercompanyReportRecords',
          mode,
          prepared,
          nextRows,
          `Intercompany (${prepared.length.toLocaleString('id-ID')} baris)`,
          extraWrites
        );
        return prepared.length;
      }
      return postCompactImport(
        '/api/intercompany-reports/import',
        'intercompanyReportRecords',
        prepared,
        mode,
        prevLen
      );
    },
    [postCompactImport, persistCloudImport, commitLocalPatch]
  );

  const resetIntercompanyTable = useCallback(
    async (action: 'empty' | 'restore') => {
      const computeNextRows = (): PoReportRecord[] =>
        action === 'empty'
          ? []
          : (getSeedRecordsForCollection('intercompany_report_records') as PoReportRecord[]);

      const wsId = workspaceIdRef.current;
      if (wsId) {
        const nextRows = computeNextRows();
        commitLocalPatch({ intercompanyReportRecords: nextRows });
        await writeTableChunks(
          wsId,
          ownerIdRef.current || wsId,
          'intercompanyReportRecords',
          nextRows
        );
        return;
      }
      try {
        await postJson('/api/intercompany-reports/reset', { action });
      } catch (err) {
        if (!isLocalServerUnavailableError(err)) throw err;
        commitLocalPatch({ intercompanyReportRecords: computeNextRows() });
      }
    },
    [postJson, commitLocalPatch]
  );

  // ---------------------------------------------------------------------------
  // 5. List of SO / ITR
  // ---------------------------------------------------------------------------
  const updateItrList = useCallback(
    async (id: string, patch: Partial<ItrListRecord>) => {
      const wsId = workspaceIdRef.current;
      const nowIso = new Date().toISOString();
      const nextRows = stateRef.current.itrListRecords.map((r) =>
        r.id === id ? { ...r, ...patch, updatedAt: nowIso } : r
      );
      commitLocalPatch({ itrListRecords: nextRows });
      if (wsId) {
        await updateRowsInChunks(
          wsId,
          ownerIdRef.current || wsId,
          'itrListRecords',
          nextRows,
          [id]
        );
        return;
      }
      try {
        await patchJson(`/api/itr-list/${encodeURIComponent(id)}`, patch);
      } catch (err) {
        void fetchLocalState();
        throw err;
      }
    },
    [patchJson, fetchLocalState, commitLocalPatch]
  );

  const bulkUpdateItrListCells = useCallback(
    async (updates: Array<{ rowId: string; colKey: keyof ItrListRecord; value: string }>) => {
      const wsId = workspaceIdRef.current;
      const byRow = new Map<string, Array<{ colKey: keyof ItrListRecord; value: string }>>();
      for (const u of updates) {
        let list = byRow.get(u.rowId);
        if (!list) {
          list = [];
          byRow.set(u.rowId, list);
        }
        list.push({ colKey: u.colKey, value: u.value });
      }
      const nowIso = new Date().toISOString();
      const nextRows = stateRef.current.itrListRecords.map((r) => {
        const rowUpdates = byRow.get(r.id);
        if (!rowUpdates) return r;
        const next: ItrListRecord = { ...r, updatedAt: nowIso };
        for (const u of rowUpdates) {
          if (u.colKey === 'totalQuantity') {
            next.totalQuantity = parseDecimal(u.value);
          } else if (u.colKey !== 'id' && u.colKey !== 'rowNo' && u.colKey !== 'updatedAt') {
            (next as unknown as Record<string, unknown>)[u.colKey] = u.value;
          }
        }
        return next;
      });
      commitLocalPatch({ itrListRecords: nextRows });
      if (wsId) {
        await updateRowsInChunks(
          wsId,
          ownerIdRef.current || wsId,
          'itrListRecords',
          nextRows,
          Array.from(byRow.keys())
        );
        return;
      }
      try {
        await postJson('/api/itr-list/bulk-cells', { updates });
      } catch (err) {
        void fetchLocalState();
        throw err;
      }
    },
    [postJson, fetchLocalState, commitLocalPatch]
  );

  const bulkDeleteItrList = useCallback(
    async (ids: string[]) => {
      const wsId = workspaceIdRef.current;
      const idSet = new Set(ids);
      const nextRows = stateRef.current.itrListRecords.filter((r) => !idSet.has(r.id));
      commitLocalPatch({ itrListRecords: nextRows });
      if (wsId) {
        await writeTableChunks(wsId, ownerIdRef.current || wsId, 'itrListRecords', nextRows);
        return;
      }
      try {
        await postJson('/api/itr-list/bulk-delete', { ids });
      } catch (err) {
        void fetchLocalState();
        throw err;
      }
    },
    [postJson, fetchLocalState, commitLocalPatch]
  );

  const importItrListRows = useCallback(
    async (rows: Array<Omit<ItrListRecord, 'id'>>, mode: 'append' | 'replace') => {
      const wsId = workspaceIdRef.current;
      const current = stateRef.current;
      const prevLen = current.itrListRecords.length;
      const baseRowNo =
        mode === 'replace'
          ? 0
          : current.itrListRecords.reduce((max, r) => Math.max(max, r.rowNo || 0), 0);
      const nowIso = new Date().toISOString();
      const batchStamp = Date.now().toString(36);
      const prepared: ItrListRecord[] = new Array(rows.length);
      for (let idx = 0; idx < rows.length; idx += 1) {
        prepared[idx] = {
          ...rows[idx],
          id: makeBatchRowId('lst', batchStamp, idx),
          rowNo: baseRowNo + idx + 1,
          updatedAt: nowIso,
        };
      }
      const nextRows = mode === 'replace' ? prepared : [...current.itrListRecords, ...prepared];
      commitLocalPatch({ itrListRecords: nextRows });

      if (wsId) {
        await persistCloudImport(
          wsId,
          ownerIdRef.current || wsId,
          'itrListRecords',
          mode,
          prepared,
          nextRows,
          `List of SO / ITR (${prepared.length.toLocaleString('id-ID')} baris)`
        );
        return prepared.length;
      }
      return postCompactImport('/api/itr-list/import', 'itrListRecords', prepared, mode, prevLen);
    },
    [postCompactImport, persistCloudImport, commitLocalPatch]
  );

  const syncItrListToTargets = useCallback(async () => {
    const wsId = workspaceIdRef.current;
    if (wsId) {
      const callerUid = ownerIdRef.current || wsId;
      const current = stateRef.current;
      const itrRes = syncItrListToItr(current.itrRecords, current.itrListRecords, current.stores);
      const itrGpsRes = syncItrListToItr(
        current.itrGpsRecords,
        current.itrListRecords,
        current.stores
      );
      const soRes = syncItrListToPoReport(current.soReportRecords, current.itrListRecords);
      const soGpsRes = syncItrListToPoReport(current.soGpsReportRecords, current.itrListRecords);
      const writes: Promise<unknown>[] = [];
      const patch: Partial<AppStatePayload> = {};
      if (itrRes.syncedCount > 0) {
        patch.itrRecords = itrRes.updatedRecords;
        writes.push(writeTableChunks(wsId, callerUid, 'itrRecords', itrRes.updatedRecords));
      }
      if (itrGpsRes.syncedCount > 0) {
        patch.itrGpsRecords = itrGpsRes.updatedRecords;
        writes.push(writeTableChunks(wsId, callerUid, 'itrGpsRecords', itrGpsRes.updatedRecords));
      }
      if (soRes.syncedCount > 0) {
        patch.soReportRecords = soRes.updatedRecords;
        writes.push(writeTableChunks(wsId, callerUid, 'soReportRecords', soRes.updatedRecords));
      }
      if (soGpsRes.syncedCount > 0) {
        patch.soGpsReportRecords = soGpsRes.updatedRecords;
        writes.push(
          writeTableChunks(wsId, callerUid, 'soGpsReportRecords', soGpsRes.updatedRecords)
        );
      }
      if (writes.length > 0) {
        commitLocalPatch(patch);
        await Promise.all(writes);
      }
      return (
        itrRes.syncedCount + itrGpsRes.syncedCount + soRes.syncedCount + soGpsRes.syncedCount
      );
    }
    const data = await postJson<{ syncedCount: number }>('/api/itr-list/sync');
    return data.syncedCount;
  }, [postJson, commitLocalPatch]);

  const resetItrListTable = useCallback(
    async (action: 'empty' | 'restore') => {
      const computeNextRows = (): ItrListRecord[] =>
        action === 'empty'
          ? []
          : (getSeedRecordsForCollection('itr_list_records') as ItrListRecord[]);

      const wsId = workspaceIdRef.current;
      if (wsId) {
        const nextRows = computeNextRows();
        commitLocalPatch({ itrListRecords: nextRows });
        await writeTableChunks(wsId, ownerIdRef.current || wsId, 'itrListRecords', nextRows);
        return;
      }
      try {
        await postJson('/api/itr-list/reset', { action });
      } catch (err) {
        if (!isLocalServerUnavailableError(err)) throw err;
        commitLocalPatch({ itrListRecords: computeNextRows() });
      }
    },
    [postJson, commitLocalPatch]
  );

  // ---------------------------------------------------------------------------
  // 6. Store Name (Master Warehouse)
  // ---------------------------------------------------------------------------
  const createStore = useCallback(
    async (payload: Partial<StoreItem>) => {
      const wsId = workspaceIdRef.current;
      if (wsId) {
        const docId = sanitizeDocId(undefined, 'str');
        const store: StoreItem = {
          id: docId,
          warehouseCode: payload.warehouseCode ?? '',
          warehouseName: payload.warehouseName ?? '',
          street: payload.street ?? '',
          block: payload.block ?? '',
          zipCode: payload.zipCode ?? '',
          city: payload.city ?? '',
          county: payload.county ?? '',
          country: payload.country ?? '',
          state: payload.state ?? '',
          location: payload.location ?? '',
          buildingFloorRoom: payload.buildingFloorRoom ?? '',
          defaultBinInternalNumber: payload.defaultBinInternalNumber ?? '',
          inactive: payload.inactive ?? 'N',
          warehouseType: payload.warehouseType ?? '',
          taxOffice: payload.taxOffice ?? '',
          addressName2: payload.addressName2 ?? '',
          addressName3: payload.addressName3 ?? '',
          businessPartnerCode: payload.businessPartnerCode ?? '',
          storePhoneNumber: payload.storePhoneNumber ?? '',
          closeDate1: payload.closeDate1 ?? '',
          closeDate2: payload.closeDate2 ?? '',
          sqm: payload.sqm ?? '',
          staff: payload.staff ?? '',
          openStore: payload.openStore ?? '',
          conceptStore: payload.conceptStore ?? '',
          channel: payload.channel ?? '',
          creationDateHistory: payload.creationDateHistory ?? '',
        };
        const nextRows = [...stateRef.current.stores, store].sort((a, b) =>
          a.warehouseCode.localeCompare(b.warehouseCode)
        );
        commitLocalPatch({ stores: nextRows });
        await writeTableChunks(wsId, ownerIdRef.current || wsId, 'stores', nextRows);
        return;
      }
      await postJson('/api/stores', payload);
    },
    [postJson, commitLocalPatch]
  );

  const updateStore = useCallback(
    async (id: string, patch: Partial<StoreItem>) => {
      const wsId = workspaceIdRef.current;
      const nextRows = stateRef.current.stores.map((s) => (s.id === id ? { ...s, ...patch } : s));
      commitLocalPatch({ stores: nextRows });
      if (wsId) {
        await updateRowsInChunks(wsId, ownerIdRef.current || wsId, 'stores', nextRows, [id]);
        return;
      }
      try {
        await patchJson(`/api/stores/${encodeURIComponent(id)}`, patch);
      } catch (err) {
        void fetchLocalState();
        throw err;
      }
    },
    [patchJson, fetchLocalState, commitLocalPatch]
  );

  const bulkUpdateStoreCells = useCallback(
    async (updates: Array<{ rowId: string; colKey: keyof StoreItem; value: string }>) => {
      const wsId = workspaceIdRef.current;
      const byRow = new Map<string, Array<{ colKey: keyof StoreItem; value: string }>>();
      for (const u of updates) {
        let list = byRow.get(u.rowId);
        if (!list) {
          list = [];
          byRow.set(u.rowId, list);
        }
        list.push({ colKey: u.colKey, value: u.value });
      }
      const nextRows = stateRef.current.stores.map((s) => {
        const rowUpdates = byRow.get(s.id);
        if (!rowUpdates) return s;
        const next: StoreItem = { ...s };
        for (const u of rowUpdates) {
          if (u.colKey === 'id') continue;
          (next as unknown as Record<string, unknown>)[u.colKey] = u.value;
        }
        return next;
      });
      commitLocalPatch({ stores: nextRows });
      if (wsId) {
        await updateRowsInChunks(
          wsId,
          ownerIdRef.current || wsId,
          'stores',
          nextRows,
          Array.from(byRow.keys())
        );
        return;
      }
      try {
        await postJson('/api/stores/bulk-cells', { updates });
      } catch (err) {
        void fetchLocalState();
        throw err;
      }
    },
    [postJson, fetchLocalState, commitLocalPatch]
  );

  const bulkDeleteStores = useCallback(
    async (ids: string[]) => {
      const wsId = workspaceIdRef.current;
      const idSet = new Set(ids);
      const nextRows = stateRef.current.stores.filter((s) => !idSet.has(s.id));
      commitLocalPatch({ stores: nextRows });
      if (wsId) {
        await writeTableChunks(wsId, ownerIdRef.current || wsId, 'stores', nextRows);
        return;
      }
      try {
        await postJson('/api/stores/bulk-delete', { ids });
      } catch (err) {
        void fetchLocalState();
        throw err;
      }
    },
    [postJson, fetchLocalState, commitLocalPatch]
  );

  const importStores = useCallback(
    async (rows: Array<Omit<StoreItem, 'id'>>, mode: 'append' | 'replace') => {
      const wsId = workspaceIdRef.current;
      const current = stateRef.current;
      const prevLen = current.stores.length;
      const batchStamp = Date.now().toString(36);
      const prepared: StoreItem[] = new Array(rows.length);
      for (let idx = 0; idx < rows.length; idx += 1) {
        prepared[idx] = {
          ...rows[idx],
          id: makeBatchRowId('str', batchStamp, idx),
        };
      }
      const nextRows = mode === 'replace' ? prepared : [...current.stores, ...prepared];
      commitLocalPatch({ stores: nextRows });

      if (wsId) {
        await persistCloudImport(
          wsId,
          ownerIdRef.current || wsId,
          'stores',
          mode,
          prepared,
          nextRows,
          `Store Name (${prepared.length.toLocaleString('id-ID')} baris)`
        );
        return prepared.length;
      }
      return postCompactImport('/api/stores/import', 'stores', prepared, mode, prevLen);
    },
    [postCompactImport, persistCloudImport, commitLocalPatch]
  );

  const syncStoresToTargets = useCallback(async () => {
    const wsId = workspaceIdRef.current;
    if (wsId) {
      const callerUid = ownerIdRef.current || wsId;
      const current = stateRef.current;
      const itrRes = syncStoresToItr(current.itrRecords, current.stores);
      const itrGpsRes = syncStoresToItr(current.itrGpsRecords, current.stores);
      const soRes = syncStoresToPoReport(current.soReportRecords, current.stores);
      const soGpsRes = syncStoresToPoReport(current.soGpsReportRecords, current.stores);
      const writes: Promise<unknown>[] = [];
      const patch: Partial<AppStatePayload> = {};
      if (itrRes.syncedCount > 0) {
        patch.itrRecords = itrRes.updatedRecords;
        writes.push(writeTableChunks(wsId, callerUid, 'itrRecords', itrRes.updatedRecords));
      }
      if (itrGpsRes.syncedCount > 0) {
        patch.itrGpsRecords = itrGpsRes.updatedRecords;
        writes.push(writeTableChunks(wsId, callerUid, 'itrGpsRecords', itrGpsRes.updatedRecords));
      }
      if (soRes.syncedCount > 0) {
        patch.soReportRecords = soRes.updatedRecords;
        writes.push(writeTableChunks(wsId, callerUid, 'soReportRecords', soRes.updatedRecords));
      }
      if (soGpsRes.syncedCount > 0) {
        patch.soGpsReportRecords = soGpsRes.updatedRecords;
        writes.push(
          writeTableChunks(wsId, callerUid, 'soGpsReportRecords', soGpsRes.updatedRecords)
        );
      }
      if (writes.length > 0) {
        commitLocalPatch(patch);
        await Promise.all(writes);
      }
      return (
        itrRes.syncedCount + itrGpsRes.syncedCount + soRes.syncedCount + soGpsRes.syncedCount
      );
    }
    const data = await postJson<{ syncedCount: number }>('/api/stores/sync');
    return data.syncedCount;
  }, [postJson, commitLocalPatch]);

  const resetStoresTable = useCallback(
    async (action: 'empty' | 'restore') => {
      const computeNextRows = (): StoreItem[] =>
        action === 'empty' ? [] : (getSeedRecordsForCollection('stores') as StoreItem[]);

      const wsId = workspaceIdRef.current;
      if (wsId) {
        const nextRows = computeNextRows();
        commitLocalPatch({ stores: nextRows });
        await writeTableChunks(wsId, ownerIdRef.current || wsId, 'stores', nextRows);
        return;
      }
      try {
        await postJson('/api/stores/reset', { action });
      } catch (err) {
        if (!isLocalServerUnavailableError(err)) throw err;
        commitLocalPatch({ stores: computeNextRows() });
      }
    },
    [postJson, commitLocalPatch]
  );

  const saveCustomization = useCallback(
    async (
      nextConfig: AppCustomization
    ): Promise<{ savedTo: 'cloud' | 'local'; savedAt: string }> => {
      const savedAt = new Date().toISOString();
      const normalized = normalizeAppCustomization({
        ...nextConfig,
        updatedAt: savedAt,
      });
      customizationRef.current = normalized;
      setCustomization(normalized);
      writeLocalCachedCustomization(normalized);

      const wsId = workspaceIdRef.current;
      if (wsId) {
        await writeAppCustomizationChunk(wsId, ownerIdRef.current || wsId, normalized);
        return { savedTo: 'cloud', savedAt };
      }

      const res = await fetch('/api/customization', {
        method: 'PUT',
        headers: {
          'Content-Type': 'application/json',
          'X-Client-Id': clientIdRef.current,
        },
        body: JSON.stringify({ customization: normalized }),
      });
      if (!res.ok) {
        throw new Error('Gagal menyimpan pengaturan Mode Edit ke server.');
      }
      return { savedTo: 'local', savedAt };
    },
    []
  );

  return {
    state,
    customization,
    saveCustomization,
    loading,
    readyTables,
    syncInfo,
    workspaceCode,
    invitedWorkspaceCode,
    workspaceRole,
    switchingWorkspace,
    uploadingToCloud,
    localSummary,
    switchWorkspace,
    uploadLocalToCloud,
    refreshLocalSummary,
    refresh,
    cloudSaveProgress,
    clearCloudSaveError: useCallback(() => setCloudSaveProgress(null), []),
    // ITR
    createItr,
    updateItr,
    bulkUpdateItrCells,
    bulkDeleteItr,
    importItrRows,
    syncToFromReport,
    resetItrTable,
    // ITR GPS
    createItrGps,
    updateItrGps,
    bulkUpdateItrGpsCells,
    bulkDeleteItrGps,
    importItrGpsRows,
    syncGpsToFromReportGps,
    resetItrGpsTable,
    // ITR Report
    updateItrReport,
    bulkUpdateItrReportCells,
    bulkDeleteItrReport,
    importItrReportRows,
    resetItrReportTable,
    // ITR Report GPS
    updateItrReportGps,
    bulkUpdateItrReportGpsCells,
    bulkDeleteItrReportGps,
    importItrReportGpsRows,
    resetItrReportGpsTable,
    // SO
    updateSoReport,
    bulkUpdateSoReportCells,
    bulkDeleteSoReport,
    importSoReportRows,
    syncSoItrAndStores,
    syncSoFromIntercompany,
    syncSoFromSoWholesaleYuna,
    resetSoReportTable,
    // SO GPS
    updateSoGpsReport,
    bulkUpdateSoGpsReportCells,
    bulkDeleteSoGpsReport,
    importSoGpsReportRows,
    syncSoGpsItrAndStores,
    syncSoGpsFromSoWholesaleGps,
    resetSoGpsReportTable,
    // SO WHOLESALE YUNA
    updateSoWholesaleYuna,
    bulkUpdateSoWholesaleYunaCells,
    bulkDeleteSoWholesaleYuna,
    importSoWholesaleYunaRows,
    resetSoWholesaleYunaTable,
    // SO WHOLESALE GPS
    updateSoWholesaleGps,
    bulkUpdateSoWholesaleGpsCells,
    bulkDeleteSoWholesaleGps,
    importSoWholesaleGpsRows,
    resetSoWholesaleGpsTable,
    // Intercompany
    updateIntercompany,
    bulkUpdateIntercompanyCells,
    bulkDeleteIntercompany,
    importIntercompanyRows,
    resetIntercompanyTable,
    // List of SO / ITR
    updateItrList,
    bulkUpdateItrListCells,
    bulkDeleteItrList,
    importItrListRows,
    syncItrListToTargets,
    resetItrListTable,
    // Store Name
    createStore,
    updateStore,
    bulkUpdateStoreCells,
    bulkDeleteStores,
    importStores,
    syncStoresToTargets,
    resetStoresTable,
  };
}
