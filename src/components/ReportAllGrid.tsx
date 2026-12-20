import React, { useCallback, useDeferredValue, useEffect, useMemo, useState } from 'react';
import { Download, RefreshCw, Search, X } from 'lucide-react';
import type {
  AppStatePayload,
  ColumnFilterValue,
  ITRRecord,
  ITRReportRecord,
  PoReportRecord,
  ReportAllRecord,
  ReportAllSourceKey,
  SoWholesaleRecord,
} from '../types/transfer';
import {
  filterAndSortGeneric,
  ID_NUMERIC_COLLATOR,
} from '../utils/transferLogic';
import {
  applyReportAllDisplayResolution,
  filterReportAllOpenRows,
  getDisplayedReportAllRows,
  loadManualSummaryDocMap,
  loadManualToOrDoMap,
  manualSummaryDocValueForRow,
  REPORT_ALL_LIVE_LINK_ENABLED,
  REPORT_ALL_MANUAL_SUMMARY_DOC_STORAGE_KEY,
  REPORT_ALL_MANUAL_TODO_STORAGE_KEY,
  mapReportAllEditToSourcePatch,
  parseReportAllRowId,
  REPORT_ALL_COLUMNS,
  REPORT_ALL_SOURCES,
  sortReportAllRows,
  type ReportAllSortPreset,
} from '../utils/reportAllLogic';
import { downloadReportAllExcel } from '../utils/reportAllExcelExport';
import { SpreadsheetGrid } from './SpreadsheetGrid';

const REPORT_ALL_SEARCH_KEYS = [
  'sourceTemplate',
  'brand',
  'storeName',
  'storeCodeOrToWh',
  'fromWh',
  'poGps',
  'docNumber',
  'docStatus',
  'refNumber',
  'doNumber',
  'grpoGps',
  'toNumber',
  'iReapToDocNumber',
  'tiNumber',
  'iReapTiDocNumber',
  'toReturNumber',
  'awb',
  'driver',
];

export interface ReportAllWriteBackHandlers {
  updateItr: (id: string, patch: Partial<ITRRecord>) => Promise<void>;
  bulkUpdateItrCells: (
    updates: Array<{ rowId: string; colKey: keyof ITRRecord; value: string }>
  ) => Promise<void>;
  bulkDeleteItr: (ids: string[]) => Promise<void>;

  updateItrGps: (id: string, patch: Partial<ITRRecord>) => Promise<void>;
  bulkUpdateItrGpsCells: (
    updates: Array<{ rowId: string; colKey: keyof ITRRecord; value: string }>
  ) => Promise<void>;
  bulkDeleteItrGps: (ids: string[]) => Promise<void>;

  updateItrReport: (id: string, patch: Partial<ITRReportRecord>) => Promise<void>;
  bulkUpdateItrReportCells: (
    updates: Array<{ rowId: string; colKey: keyof ITRReportRecord; value: string }>
  ) => Promise<void>;
  bulkDeleteItrReport: (ids: string[]) => Promise<void>;

  updateItrReportGps: (id: string, patch: Partial<ITRReportRecord>) => Promise<void>;
  bulkUpdateItrReportGpsCells: (
    updates: Array<{ rowId: string; colKey: keyof ITRReportRecord; value: string }>
  ) => Promise<void>;
  bulkDeleteItrReportGps: (ids: string[]) => Promise<void>;

  updateSoReport: (id: string, patch: Partial<PoReportRecord>) => Promise<void>;
  bulkUpdateSoReportCells: (
    updates: Array<{ rowId: string; colKey: keyof PoReportRecord; value: string }>
  ) => Promise<void>;
  bulkDeleteSoReport: (ids: string[]) => Promise<void>;

  updateSoGpsReport: (id: string, patch: Partial<PoReportRecord>) => Promise<void>;
  bulkUpdateSoGpsReportCells: (
    updates: Array<{ rowId: string; colKey: keyof PoReportRecord; value: string }>
  ) => Promise<void>;
  bulkDeleteSoGpsReport: (ids: string[]) => Promise<void>;

  updateSoWholesaleYuna: (id: string, patch: Partial<SoWholesaleRecord>) => Promise<void>;
  bulkUpdateSoWholesaleYunaCells: (
    updates: Array<{ rowId: string; colKey: keyof SoWholesaleRecord; value: string }>
  ) => Promise<void>;
  bulkDeleteSoWholesaleYuna: (ids: string[]) => Promise<void>;

  updateSoWholesaleGps: (id: string, patch: Partial<SoWholesaleRecord>) => Promise<void>;
  bulkUpdateSoWholesaleGpsCells: (
    updates: Array<{ rowId: string; colKey: keyof SoWholesaleRecord; value: string }>
  ) => Promise<void>;
  bulkDeleteSoWholesaleGps: (ids: string[]) => Promise<void>;

  updateIntercompany: (id: string, patch: Partial<PoReportRecord>) => Promise<void>;
  bulkUpdateIntercompanyCells: (
    updates: Array<{ rowId: string; colKey: keyof PoReportRecord; value: string }>
  ) => Promise<void>;
  bulkDeleteIntercompany: (ids: string[]) => Promise<void>;
}

interface ReportAllGridProps {
  state: AppStatePayload;
  writeBack: ReportAllWriteBackHandlers;
  onRefresh: () => void;
  onNotify: (msg: string) => void;
  title?: string;
  lockedStatus?: 'Open';
  exportFilePrefix?: string;
}

const ALL_SOURCE_KEYS: ReportAllSourceKey[] = REPORT_ALL_SOURCES.map((s) => s.key);

export const ReportAllGrid = React.memo(function ReportAllGrid({
  state,
  writeBack,
  onRefresh,
  onNotify,
  title = 'Report All',
  lockedStatus,
  exportFilePrefix = 'report-all',
}: ReportAllGridProps) {
  const [search, setSearch] = useState('');
  const deferredSearch = useDeferredValue(search);
  const [selectedSources, setSelectedSources] = useState<Set<ReportAllSourceKey>>(
    () => new Set(ALL_SOURCE_KEYS)
  );

  const [brandFilter, setBrandFilter] = useState('ALL');
  const [statusFilter, setStatusFilter] = useState(lockedStatus ?? 'ALL');

  useEffect(() => {
    setStatusFilter(lockedStatus ?? 'ALL');
  }, [lockedStatus]);
  const [columnFilters, setColumnFilters] = useState<
    Partial<Record<keyof ReportAllRecord & string, ColumnFilterValue>>
  >({});
  const [sortPreset, setSortPreset] = useState<ReportAllSortPreset>('latest-number');
  const [sortBy, setSortBy] = useState<(keyof ReportAllRecord & string) | 'rowNo' | null>(null);
  const [sortDir, setSortDir] = useState<'asc' | 'desc'>('asc');
  const [exportingExcel, setExportingExcel] = useState(false);

  const [manualToOrDoMap, setManualToOrDoMap] = useState(() => loadManualToOrDoMap());
  const [manualSummaryDocMap, setManualSummaryDocMap] = useState(() => loadManualSummaryDocMap());

  const persistManualToOrDoMap = useCallback(
    (
      updater: (
        prev: Record<string, { toOrDoNumber?: string; doSectionToOrDoNumber?: string }>
      ) => Record<string, { toOrDoNumber?: string; doSectionToOrDoNumber?: string }>
    ) => {
      setManualToOrDoMap((prev) => {
        const next = updater(prev);
        try {
          if (typeof window !== 'undefined') {
            window.localStorage.setItem(REPORT_ALL_MANUAL_TODO_STORAGE_KEY, JSON.stringify(next));
          }
        } catch {
          // Ignore storage quota / restricted iframe errors
        }
        return next;
      });
    },
    []
  );

  const baseRows = useMemo(
    () => getDisplayedReportAllRows(state, selectedSources),
    [state, selectedSources]
  );

  const persistManualSummaryDocMap = useCallback(
    (updater: (prev: Record<string, string>) => Record<string, string>) => {
      setManualSummaryDocMap((prev) => {
        const next = updater(prev);
        try {
          if (typeof window !== 'undefined') {
            window.localStorage.setItem(
              REPORT_ALL_MANUAL_SUMMARY_DOC_STORAGE_KEY,
              JSON.stringify(next)
            );
          }
        } catch {
          // Ignore storage quota / restricted iframe errors
        }
        return next;
      });
    },
    []
  );

  const scopedBaseRows = useMemo(
    () => (lockedStatus === 'Open' ? filterReportAllOpenRows(baseRows) : baseRows),
    [baseRows, lockedStatus]
  );

  const allRows = useMemo(
    () => applyReportAllDisplayResolution(scopedBaseRows, manualSummaryDocMap, manualToOrDoMap),
    [scopedBaseRows, manualSummaryDocMap, manualToOrDoMap]
  );

  const rowById = useMemo(() => {
    const map = new Map<string, ReportAllRecord>();
    for (let i = 0; i < allRows.length; i++) {
      map.set(allRows[i].id, allRows[i]);
    }
    return map;
  }, [allRows]);

  const { uniqueBrands, uniqueStatuses } = useMemo(() => {
    const brands = new Set<string>();
    const statuses = new Set<string>();
    for (let i = 0; i < scopedBaseRows.length; i++) {
      const r = scopedBaseRows[i];
      if (r.brand) brands.add(r.brand);
      if (r.docStatus) statuses.add(r.docStatus);
    }
    return {
      uniqueBrands: Array.from(brands).sort(ID_NUMERIC_COLLATOR.compare),
      uniqueStatuses: Array.from(statuses).sort(ID_NUMERIC_COLLATOR.compare),
    };
  }, [scopedBaseRows]);

  const orderedBaseRows = useMemo(
    () => sortReportAllRows(scopedBaseRows, sortPreset),
    [scopedBaseRows, sortPreset]
  );

  const filteredBaseRows = useMemo(
    () =>
      filterAndSortGeneric(orderedBaseRows as unknown as Array<Record<string, unknown>>, {
        search: deferredSearch,
        searchKeys: REPORT_ALL_SEARCH_KEYS,
        columnFilters: columnFilters as Partial<Record<string, ColumnFilterValue>>,
        sortBy: sortBy as string | null,
        sortDir,
        extraPredicate:
          brandFilter === 'ALL' && statusFilter === 'ALL'
            ? undefined
            : (row) => {
                const r = row as unknown as ReportAllRecord;
                if (brandFilter !== 'ALL' && r.brand !== brandFilter) return false;
                if (statusFilter !== 'ALL' && r.docStatus !== statusFilter) return false;
                return true;
              },
      }) as unknown as ReportAllRecord[],
    [orderedBaseRows, deferredSearch, brandFilter, statusFilter, columnFilters, sortBy, sortDir]
  );

  const filteredRows = useMemo(
    () => applyReportAllDisplayResolution(filteredBaseRows, manualSummaryDocMap, manualToOrDoMap),
    [filteredBaseRows, manualSummaryDocMap, manualToOrDoMap]
  );

  const isSummaryDocFilled = useCallback(
    (rowId: string) => {
      const row = rowById.get(rowId);
      if (!row) return Boolean((manualSummaryDocMap[rowId] ?? '').trim());
      return Boolean(manualSummaryDocValueForRow(row, manualSummaryDocMap));
    },
    [rowById, manualSummaryDocMap]
  );

  const handleSortChange = useCallback((colKey: (keyof ReportAllRecord & string) | 'rowNo') => {
    setSortBy((prev) => {
      if (prev === colKey) {
        setSortDir((d) => (d === 'asc' ? 'desc' : 'asc'));
        return prev;
      }
      setSortDir('asc');
      return colKey;
    });
  }, []);

  const handleColumnFilterChange = useCallback(
    (k: string, v: ColumnFilterValue | undefined) => {
      setColumnFilters((prev) => ({ ...prev, [k]: v }));
    },
    []
  );

  const handleResetColumnFilters = useCallback(() => setColumnFilters({}), []);

  const dispatchSingleWriteBack = useCallback(
    async (sourceKey: ReportAllSourceKey, recordId: string, field: string, value: string | number) => {
      const patch = { [field]: value };
      switch (sourceKey) {
        case 'itr':
          await writeBack.updateItr(recordId, patch as Partial<ITRRecord>);
          break;
        case 'itr-gps':
          await writeBack.updateItrGps(recordId, patch as Partial<ITRRecord>);
          break;
        case 'report':
          await writeBack.updateItrReport(recordId, patch as Partial<ITRReportRecord>);
          break;
        case 'report-gps':
          await writeBack.updateItrReportGps(recordId, patch as Partial<ITRReportRecord>);
          break;
        case 'so':
          await writeBack.updateSoReport(recordId, patch as Partial<PoReportRecord>);
          break;
        case 'so-gps':
          await writeBack.updateSoGpsReport(recordId, patch as Partial<PoReportRecord>);
          break;
        case 'so-wholesale-yuna':
          await writeBack.updateSoWholesaleYuna(recordId, patch as Partial<SoWholesaleRecord>);
          break;
        case 'so-wholesale-gps':
          await writeBack.updateSoWholesaleGps(recordId, patch as Partial<SoWholesaleRecord>);
          break;
        case 'intercompany':
          await writeBack.updateIntercompany(recordId, patch as Partial<PoReportRecord>);
          break;
      }
    },
    [writeBack]
  );

  // Direct 2-way write-back to primary report template AND/OR linked operational template
  const handleUpdateCell = useCallback(
    async (rowId: string, colKey: keyof ReportAllRecord & string, value: string) => {
      if (!REPORT_ALL_LIVE_LINK_ENABLED) {
        onNotify(`${title} tidak menampilkan data dan tidak terhubung ke template lain.`);
        return;
      }
      const row = rowById.get(rowId);
      if (row?.isRemainderRow) {
        onNotify(
          'Baris sisa Qty dihitung otomatis dari selisih SO/ITR Qty dan TO/DO Qty, sehingga tidak dapat diedit langsung.'
        );
        return;
      }
      if (colKey === 'summaryDocNumber') {
        persistManualSummaryDocMap((prev) => ({
          ...prev,
          [rowId]: value,
        }));
        return;
      }
      if (!isSummaryDocFilled(rowId)) {
        onNotify(
          'Isi kolom SO YUNA / ITR Number / SO Number / SO GPS secara manual dulu agar data baris ini muncul.'
        );
        return;
      }
      if (colKey === 'toOrDoNumber' || colKey === 'doSectionToOrDoNumber') {
        persistManualToOrDoMap((prev) => ({
          ...prev,
          [rowId]: {
            ...prev[rowId],
            [colKey]: value,
          },
        }));
        return;
      }

      const parsed = row
        ? { sourceKey: row.sourceKey, sourceRecordId: row.sourceRecordId }
        : parseReportAllRowId(rowId);
      if (!parsed) return;

      const primaryMapped = mapReportAllEditToSourcePatch(parsed.sourceKey, colKey, value);
      const linkedMapped =
        row?.linkedOperationalKey && row.linkedOperationalRecordId
          ? mapReportAllEditToSourcePatch(row.linkedOperationalKey, colKey, value)
          : null;

      if (!primaryMapped && !linkedMapped) {
        const srcMeta = REPORT_ALL_SOURCES.find((s) => s.key === parsed.sourceKey);
        onNotify(
          `Kolom ini tidak tersedia pada template sumber ${row?.sourceTemplate ?? srcMeta?.label ?? parsed.sourceKey}.`
        );
        return;
      }

      const tasks: Array<Promise<void>> = [];
      if (primaryMapped) {
        tasks.push(
          dispatchSingleWriteBack(
            parsed.sourceKey,
            parsed.sourceRecordId,
            primaryMapped.field,
            primaryMapped.value
          )
        );
      }
      if (linkedMapped && row?.linkedOperationalKey && row.linkedOperationalRecordId) {
        tasks.push(
          dispatchSingleWriteBack(
            row.linkedOperationalKey,
            row.linkedOperationalRecordId,
            linkedMapped.field,
            linkedMapped.value
          )
        );
      }
      await Promise.all(tasks);
    },
    [rowById, dispatchSingleWriteBack, onNotify, persistManualToOrDoMap, persistManualSummaryDocMap, isSummaryDocFilled, title]
  );

  const handleBulkUpdateCells = useCallback(
    async (
      updates: Array<{ rowId: string; colKey: keyof ReportAllRecord & string; value: string }>
    ) => {
      if (!REPORT_ALL_LIVE_LINK_ENABLED) {
        onNotify(`${title} tidak menampilkan data dan tidak terhubung ke template lain.`);
        return;
      }
      const buckets = new Map<
        ReportAllSourceKey,
        Array<{ rowId: string; colKey: string; value: string }>
      >();
      const manualUpdates: Array<{
        rowId: string;
        colKey: 'toOrDoNumber' | 'doSectionToOrDoNumber';
        value: string;
      }> = [];
      const manualSummaryUpdates: Array<{ rowId: string; value: string }> = [];
      let skipped = 0;

      const pushToBucket = (
        srcKey: ReportAllSourceKey,
        recId: string,
        field: string,
        val: string | number
      ) => {
        const list = buckets.get(srcKey) ?? [];
        list.push({ rowId: recId, colKey: field, value: String(val) });
        buckets.set(srcKey, list);
      };

      for (const u of updates) {
        const row = rowById.get(u.rowId);
        if (row?.isRemainderRow) {
          skipped++;
          continue;
        }
        if (u.colKey === 'summaryDocNumber') {
          manualSummaryUpdates.push({ rowId: u.rowId, value: u.value });
          continue;
        }
        if (!isSummaryDocFilled(u.rowId)) {
          skipped++;
          continue;
        }
        if (u.colKey === 'toOrDoNumber' || u.colKey === 'doSectionToOrDoNumber') {
          manualUpdates.push({
            rowId: u.rowId,
            colKey: u.colKey,
            value: u.value,
          });
          continue;
        }
        const parsed = row
          ? { sourceKey: row.sourceKey, sourceRecordId: row.sourceRecordId }
          : parseReportAllRowId(u.rowId);
        if (!parsed) {
          skipped++;
          continue;
        }
        const primaryMapped = mapReportAllEditToSourcePatch(parsed.sourceKey, u.colKey, u.value);
        const linkedMapped =
          row?.linkedOperationalKey && row.linkedOperationalRecordId
            ? mapReportAllEditToSourcePatch(row.linkedOperationalKey, u.colKey, u.value)
            : null;
        if (!primaryMapped && !linkedMapped) {
          skipped++;
          continue;
        }
        if (primaryMapped) {
          pushToBucket(parsed.sourceKey, parsed.sourceRecordId, primaryMapped.field, primaryMapped.value);
        }
        if (linkedMapped && row?.linkedOperationalKey && row.linkedOperationalRecordId) {
          pushToBucket(
            row.linkedOperationalKey,
            row.linkedOperationalRecordId,
            linkedMapped.field,
            linkedMapped.value
          );
        }
      }

      if (manualSummaryUpdates.length > 0) {
        persistManualSummaryDocMap((prev) => {
          const next = { ...prev };
          for (const mu of manualSummaryUpdates) {
            next[mu.rowId] = mu.value;
          }
          return next;
        });
      }

      if (manualUpdates.length > 0) {
        persistManualToOrDoMap((prev) => {
          const next = { ...prev };
          for (const mu of manualUpdates) {
            next[mu.rowId] = {
              ...next[mu.rowId],
              [mu.colKey]: mu.value,
            };
          }
          return next;
        });
      }

      const tasks: Array<Promise<void>> = [];
      for (const [srcKey, list] of buckets.entries()) {
        if (list.length === 0) continue;
        switch (srcKey) {
          case 'itr':
            tasks.push(writeBack.bulkUpdateItrCells(list as never));
            break;
          case 'itr-gps':
            tasks.push(writeBack.bulkUpdateItrGpsCells(list as never));
            break;
          case 'report':
            tasks.push(writeBack.bulkUpdateItrReportCells(list as never));
            break;
          case 'report-gps':
            tasks.push(writeBack.bulkUpdateItrReportGpsCells(list as never));
            break;
          case 'so':
            tasks.push(writeBack.bulkUpdateSoReportCells(list as never));
            break;
          case 'so-gps':
            tasks.push(writeBack.bulkUpdateSoGpsReportCells(list as never));
            break;
          case 'so-wholesale-yuna':
            tasks.push(writeBack.bulkUpdateSoWholesaleYunaCells(list as never));
            break;
          case 'so-wholesale-gps':
            tasks.push(writeBack.bulkUpdateSoWholesaleGpsCells(list as never));
            break;
          case 'intercompany':
            tasks.push(writeBack.bulkUpdateIntercompanyCells(list as never));
            break;
        }
      }

      await Promise.all(tasks);
      if (skipped > 0 && tasks.length === 0) {
        onNotify('Kolom yang diblok tidak tersedia pada template sumber baris tersebut.');
      } else if (skipped > 0) {
        onNotify(
          `Perubahan diterapkan ke template sumber (${skipped} sel dilewati karena kolom tidak dimiliki template sumbernya).`
        );
      }
    },
    [rowById, writeBack, onNotify, persistManualToOrDoMap, persistManualSummaryDocMap, isSummaryDocFilled, title]
  );

  const handleBulkDeleteRows = useCallback(
    async (ids: string[]) => {
      if (!REPORT_ALL_LIVE_LINK_ENABLED) {
        onNotify(`${title} tidak menampilkan data dan tidak terhubung ke template lain.`);
        return;
      }
      const buckets = new Map<ReportAllSourceKey, string[]>();
      let blocked = 0;
      for (const id of ids) {
        if (rowById.get(id)?.isRemainderRow) continue;
        if (!isSummaryDocFilled(id)) {
          blocked++;
          continue;
        }
        const parsed = parseReportAllRowId(id);
        if (!parsed) continue;
        const list = buckets.get(parsed.sourceKey) ?? [];
        list.push(parsed.sourceRecordId);
        buckets.set(parsed.sourceKey, list);
      }

      const tasks: Array<Promise<void>> = [];
      for (const [srcKey, srcIds] of buckets.entries()) {
        if (srcIds.length === 0) continue;
        switch (srcKey) {
          case 'itr':
            tasks.push(writeBack.bulkDeleteItr(srcIds));
            break;
          case 'itr-gps':
            tasks.push(writeBack.bulkDeleteItrGps(srcIds));
            break;
          case 'report':
            tasks.push(writeBack.bulkDeleteItrReport(srcIds));
            break;
          case 'report-gps':
            tasks.push(writeBack.bulkDeleteItrReportGps(srcIds));
            break;
          case 'so':
            tasks.push(writeBack.bulkDeleteSoReport(srcIds));
            break;
          case 'so-gps':
            tasks.push(writeBack.bulkDeleteSoGpsReport(srcIds));
            break;
          case 'so-wholesale-yuna':
            tasks.push(writeBack.bulkDeleteSoWholesaleYuna(srcIds));
            break;
          case 'so-wholesale-gps':
            tasks.push(writeBack.bulkDeleteSoWholesaleGps(srcIds));
            break;
          case 'intercompany':
            tasks.push(writeBack.bulkDeleteIntercompany(srcIds));
            break;
        }
      }
      await Promise.all(tasks);
      if (blocked > 0 && tasks.length === 0) {
        onNotify(
          'Isi kolom SO YUNA / ITR Number / SO Number / SO GPS secara manual dulu sebelum menghapus baris.'
        );
      }
    },
    [writeBack, rowById, isSummaryDocFilled, onNotify, title]
  );

  const handleExportExcel = async () => {
    if (exportingExcel) return;
    setExportingExcel(true);
    try {
      // Yield 1 paint frame so the button label updates before generating large Excel files
      await new Promise<void>((resolve) => {
        if (typeof requestAnimationFrame === 'function') {
          requestAnimationFrame(() => resolve());
        } else {
          setTimeout(resolve, 0);
        }
      });
      await downloadReportAllExcel(
        filteredRows,
        `${exportFilePrefix}-${new Date().toISOString().slice(0, 10)}.xlsx`,
        title
      );
      onNotify(
        `Berhasil mengunduh Excel ${title} (${filteredRows.length.toLocaleString('id-ID')} baris).`
      );
    } catch (err) {
      onNotify(
        err instanceof Error
          ? `Gagal membuat file Excel: ${err.message}`
          : `Gagal membuat file Excel ${title}.`
      );
    } finally {
      setExportingExcel(false);
    }
  };

  const handleOpenImportHint = useCallback(() => {
    onNotify(`${title} tidak menampilkan data dan tidak terhubung ke template lain.`);
  }, [onNotify, title]);

  const handleRestoreAllSources = useCallback(async () => {
    setSelectedSources(new Set(ALL_SOURCE_KEYS));
    setBrandFilter('ALL');
    setStatusFilter(lockedStatus ?? 'ALL');
    setSearch('');
    setColumnFilters({});
    setSortBy(null);
    setSortPreset('latest-number');
    onRefresh();
  }, [lockedStatus, onRefresh]);

  return (
    <div className="flex-1 min-h-0 flex flex-col bg-white">
      <section
        aria-label={`Filter dan Aksi ${title}`}
        className="shrink-0 bg-white border-b border-neutral-200/80 px-4 sm:px-6 py-3 space-y-2.5"
      >
        <div className="flex flex-wrap items-center gap-2">
          <div className="relative flex-1 min-w-[210px]">
            <Search className="w-3.5 h-3.5 text-neutral-400 absolute left-2.5 top-1/2 -translate-y-1/2 pointer-events-none" />
            <input
              type="text"
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              placeholder="Cari Brand, Store, ITR/SO/DO/PO/TO/TI Number, AWB, Driver, atau Template..."
              className="saas-input w-full h-8 pl-8 pr-8 text-[12.5px] rounded-md placeholder:text-neutral-400"
            />
            {search && (
              <button
                type="button"
                onClick={() => setSearch('')}
                aria-label="Hapus pencarian"
                className="absolute right-1.5 top-1/2 -translate-y-1/2 p-1 text-neutral-400 hover:text-neutral-800 rounded"
              >
                <X className="w-3.5 h-3.5" />
              </button>
            )}
          </div>

          <select
            value={brandFilter}
            onChange={(e) => setBrandFilter(e.target.value)}
            aria-label={`Filter Brand ${title}`}
            className="saas-input w-full sm:w-auto h-8 px-2.5 text-[12.5px] rounded-md min-w-[140px]"
          >
            <option value="ALL">Semua Brand</option>
            {uniqueBrands.map((b) => (
              <option key={b} value={b}>
                {b}
              </option>
            ))}
          </select>

          {lockedStatus ? (
            <div
              aria-label={`Filter Status ${title}`}
              className="saas-input inline-flex items-center h-8 px-2.5 text-[12.5px] rounded-md min-w-[132px] text-neutral-800"
            >
              Status: {lockedStatus} saja
            </div>
          ) : (
            <select
              value={statusFilter}
              onChange={(e) => setStatusFilter(e.target.value)}
              aria-label="Filter Status Report All"
              className="saas-input w-full sm:w-auto h-8 px-2.5 text-[12.5px] rounded-md min-w-[132px]"
            >
              <option value="ALL">Semua Status</option>
              {uniqueStatuses.map((st) => (
                <option key={st} value={st}>
                  {st}
                </option>
              ))}
            </select>
          )}

          <select
            value={sortBy ? '__custom__' : sortPreset}
            onChange={(e) => {
              const val = e.target.value;
              if (val === '__custom__') return;
              setSortBy(null);
              setSortPreset(val as ReportAllSortPreset);
            }}
            aria-label={`Urutan Data ${title}`}
            data-testid="report-all-sort-preset"
            className="saas-input w-full sm:w-auto h-8 px-2.5 text-[12.5px] rounded-md min-w-[178px] font-medium text-neutral-800"
          >
            <option value="latest-number">Number Terbaru (Tertinggi)</option>
            <option value="latest-date-number">Terbaru (Tanggal &amp; Number)</option>
            <option value="latest-date">Tanggal Terbaru</option>
            <option value="original">Urutan Asli Template</option>
            {sortBy && <option value="__custom__">Urutan Kolom Manual</option>}
          </select>
        </div>

        <div className="flex flex-wrap items-center justify-between gap-2 pt-2 border-t border-neutral-100">
          <div className="flex flex-wrap items-center gap-x-3 gap-y-1 text-[12px] text-neutral-500 min-w-0">
            <span>
              Menampilkan{' '}
              <strong className="font-mono text-neutral-900">
                {filteredRows.length.toLocaleString('id-ID')}
              </strong>{' '}
              baris. Template ini tidak terhubung ke template lain.
            </span>
            <span className="hidden md:inline text-neutral-300">|</span>
            <span className="inline-flex items-center gap-2 text-[11px] text-neutral-500">
              <span className="inline-flex items-center gap-1">
                <span className="w-2.5 h-2.5 rounded-xs bg-amber-200 border border-amber-300 inline-block" />
                Kolom Sama
              </span>
              <span className="inline-flex items-center gap-1">
                <span className="w-2.5 h-2.5 rounded-xs bg-sky-200 border border-sky-300 inline-block" />
                Kolom Gabungan
              </span>
              <span className="inline-flex items-center gap-1">
                <span className="w-2.5 h-2.5 rounded-xs bg-white border border-neutral-300 inline-block" />
                Delivery &amp; Manual
              </span>
            </span>
          </div>

          <div className="flex flex-wrap items-center gap-1.5">
            <button
              type="button"
              onClick={onRefresh}
              className="saas-btn-ghost inline-flex items-center gap-1.5 h-7 px-2.5 rounded-md text-[12px] font-medium whitespace-nowrap"
            >
              <RefreshCw className="w-3.5 h-3.5 text-neutral-500" />
              <span>Muat Ulang</span>
            </button>

            <button
              type="button"
              disabled={exportingExcel}
              onClick={handleExportExcel}
              data-testid="report-all-export-excel"
              className="saas-btn-primary inline-flex items-center gap-1.5 h-7 px-2.5 rounded-md text-[12px] font-medium whitespace-nowrap disabled:opacity-50"
            >
              <Download className="w-3.5 h-3.5" />
              <span>{exportingExcel ? 'Menyiapkan Excel...' : 'Export Excel (.xlsx)'}</span>
            </button>
          </div>
        </div>
      </section>

      <SpreadsheetGrid
        title={
          lockedStatus === 'Open'
            ? `${title} · Status Open saja`
            : `${title} · Tidak terhubung`
        }
        allRows={allRows as unknown as Array<ReportAllRecord & Record<string, unknown>>}
        filteredRows={filteredRows as unknown as Array<ReportAllRecord & Record<string, unknown>>}
        columns={REPORT_ALL_COLUMNS as never}
        columnFilters={columnFilters as never}
        sortBy={sortBy as never}
        sortDir={sortDir}
        onColumnFilterChange={handleColumnFilterChange as never}
        onResetColumnFilters={handleResetColumnFilters}
        onSortChange={handleSortChange as never}
        onUpdateCell={handleUpdateCell as never}
        onBulkUpdateCells={handleBulkUpdateCells as never}
        onBulkDeleteRows={handleBulkDeleteRows}
        onOpenImport={handleOpenImportHint}
        onRestoreDemo={handleRestoreAllSources}
        onNotify={onNotify}
        emptyTitle={`Belum ada baris di ${title}`}
        emptyDescription="Template ini tidak menampilkan data dan tidak terhubung ke template lain."
        hideEmptyActions
        showQueryStructureToggle
        rowLabelKey="docNumber"
      />
    </div>
  );
});
