import React, { useCallback, useDeferredValue, useMemo, useState } from 'react';
import {
  Download,
  Link2,
  RefreshCw,
  Search,
  Trash2,
  Upload,
  X,
} from 'lucide-react';
import type { ColumnFilterValue, PoReportRecord } from '../types/transfer';
import {
  buildRowsFromPastedCells,
  createEmptyPoReportDefaults,
  filterAndSortGeneric,
  ID_NUMERIC_COLLATOR,
  mapParsedRowsToPoReport,
  PO_REPORT_COLUMNS,
} from '../utils/transferLogic';
import { downloadStyledTableExcel } from '../utils/reportAllExcelExport';
import { SpreadsheetGrid } from './SpreadsheetGrid';
import { GenericImportModal } from './GenericImportModal';

const SO_SEARCH_KEYS = [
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
  'storeCode',
  'customerVendorCode',
  'poGps',
  'soYuna',
  'soRemarks',
  'soStatus',
  'doYuna',
  'grpoGps',
  'toNumber',
  'tiNumber',
  'iReapTiDocNumber',
  'toReturNumber',
  'reason',
];

interface PoReportGridProps {
  title?: string;
  gridTitle?: string;
  exportFilePrefix?: string;
  secondarySyncLabel?: string;
  secondarySyncSourceLabel?: string;
  tertiarySyncLabel?: string;
  tertiarySyncSourceLabel?: string;
  subtitle?: React.ReactNode;
  importTitle?: string;
  importDescription?: string;
  importPlaceholder?: string;
  records: PoReportRecord[];
  onRefresh: () => void;
  onUpdateCell: (id: string, patch: Partial<PoReportRecord>) => Promise<void>;
  onBulkUpdateCells: (
    updates: Array<{ rowId: string; colKey: keyof PoReportRecord; value: string }>
  ) => Promise<void>;
  onBulkDeleteRows: (ids: string[]) => Promise<void>;
  onImportRows: (
    rows: Array<Omit<PoReportRecord, 'id'>>,
    mode: 'append' | 'replace'
  ) => Promise<number>;
  onSyncItrAndStores: () => Promise<number>;
  onSyncFromIntercompany: () => Promise<number>;
  onSyncTertiary?: () => Promise<number>;
  onResetTable: (action: 'empty' | 'restore') => Promise<void>;
  onNotify: (msg: string) => void;
}

export const PoReportGrid = React.memo(function PoReportGrid({
  title = 'SO YUNA',
  gridTitle = 'SO · PO–GRPO',
  exportFilePrefix = 'so-po-grpo-report',
  secondarySyncLabel = 'Sinkronkan dari Intercompany',
  secondarySyncSourceLabel = 'Intercompany Report',
  tertiarySyncLabel,
  tertiarySyncSourceLabel,
  subtitle,
  importTitle,
  importDescription,
  importPlaceholder,
  records,
  onRefresh,
  onUpdateCell,
  onBulkUpdateCells,
  onBulkDeleteRows,
  onImportRows,
  onSyncItrAndStores,
  onSyncFromIntercompany,
  onSyncTertiary,
  onResetTable,
  onNotify,
}: PoReportGridProps) {
  const [search, setSearch] = useState('');
  const deferredSearch = useDeferredValue(search);
  const [brandFilter, setBrandFilter] = useState('ALL');
  const [storeCodeFilter, setStoreCodeFilter] = useState('ALL');
  const [reasonFilter, setReasonFilter] = useState('ALL');
  const [columnFilters, setColumnFilters] = useState<
    Partial<Record<keyof PoReportRecord & string, ColumnFilterValue>>
  >({});
  const [sortBy, setSortBy] = useState<(keyof PoReportRecord & string) | 'rowNo' | null>('soYuna');
  const [sortDir, setSortDir] = useState<'asc' | 'desc'>('desc');
  const [confirmResetOpen, setConfirmResetOpen] = useState(false);
  const [importOpen, setImportOpen] = useState(false);
  const [syncingItr, setSyncingItr] = useState(false);
  const [syncingIc, setSyncingIc] = useState(false);
  const [syncingTertiary, setSyncingTertiary] = useState(false);

  const { uniqueBrands, uniqueStoreCodes, uniqueReasons } = useMemo(() => {
    const brands = new Set<string>();
    const storeCodes = new Set<string>();
    const reasons = new Set<string>();
    for (let i = 0; i < records.length; i++) {
      const r = records[i];
      if (r.brand) brands.add(r.brand);
      if (r.storeCode) storeCodes.add(r.storeCode);
      if (r.reason) reasons.add(r.reason);
    }
    return {
      uniqueBrands: Array.from(brands).sort(ID_NUMERIC_COLLATOR.compare),
      uniqueStoreCodes: Array.from(storeCodes).sort(ID_NUMERIC_COLLATOR.compare),
      uniqueReasons: Array.from(reasons).sort(ID_NUMERIC_COLLATOR.compare),
    };
  }, [records]);

  const filteredRows = useMemo(
    () =>
      filterAndSortGeneric(records as unknown as Array<Record<string, unknown>>, {
        search: deferredSearch,
        searchKeys: SO_SEARCH_KEYS,
        columnFilters: columnFilters as Partial<Record<string, ColumnFilterValue>>,
        sortBy: sortBy as string | null,
        sortDir,
        extraPredicate:
          brandFilter === 'ALL' && storeCodeFilter === 'ALL' && reasonFilter === 'ALL'
            ? undefined
            : (row) => {
                const r = row as unknown as PoReportRecord;
                if (brandFilter !== 'ALL' && r.brand !== brandFilter) return false;
                if (storeCodeFilter !== 'ALL' && r.storeCode !== storeCodeFilter) return false;
                if (reasonFilter !== 'ALL' && r.reason !== reasonFilter) return false;
                return true;
              },
      }) as unknown as PoReportRecord[],
    [records, deferredSearch, brandFilter, storeCodeFilter, reasonFilter, columnFilters, sortBy, sortDir]
  );

  const handleSortChange = useCallback((colKey: (keyof PoReportRecord & string) | 'rowNo') => {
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

  const handleUpdateCell = useCallback(
    async (id: string, colKey: string, value: string) => {
      const isQty = colKey.endsWith('Qty');
      await onUpdateCell(id, {
        [colKey]: isQty ? Number.parseFloat(value.replace(/,/g, '')) || 0 : value,
      });
    },
    [onUpdateCell]
  );

  const handleAppendRowsFromPaste = useCallback(
    async (cellMaps: Array<Record<string, string>>) => {
      const newRows = buildRowsFromPastedCells(
        PO_REPORT_COLUMNS,
        cellMaps,
        (rowNo) => createEmptyPoReportDefaults(rowNo),
        records.length + 1
      );
      await onImportRows(newRows, 'append');
    },
    [records.length, onImportRows]
  );

  const handleOpenImport = useCallback(() => setImportOpen(true), []);
  const handleCloseImport = useCallback(() => setImportOpen(false), []);
  const handleRestoreDemo = useCallback(() => onResetTable('restore'), [onResetTable]);
  const mapImportRows = useCallback(
    (parsed: string[][]) => mapParsedRowsToPoReport(parsed, records.length + 1, false) as never,
    [records.length]
  );

  const handleExportExcel = async () => {
    try {
      await downloadStyledTableExcel(
        filteredRows as unknown as Array<Record<string, unknown>>,
        PO_REPORT_COLUMNS as never,
        `${exportFilePrefix}-${new Date().toISOString().slice(0, 10)}.xlsx`,
        { sheetName: title, freezeCols: 2 }
      );
      onNotify(`Berhasil mengekspor ${filteredRows.length} baris ${title} ke Excel (.xlsx).`);
    } catch {
      onNotify(`Gagal mengekspor ${title} ke Excel (.xlsx).`);
    }
  };

  const handleSyncItr = async () => {
    setSyncingItr(true);
    try {
      const count = await onSyncItrAndStores();
      onNotify(
        count > 0
          ? `Sinkronkan List of SO/ITR & Store Name selesai: ${count} pembaruan.`
          : `Semua baris ${title} sudah tersinkronisasi dengan List of SO / ITR & Store Name.`
      );
    } finally {
      setSyncingItr(false);
    }
  };

  const handleSyncIc = async () => {
    setSyncingIc(true);
    try {
      const count = await onSyncFromIntercompany();
      onNotify(
        count > 0
          ? `Sinkronkan dari ${secondarySyncSourceLabel} selesai: ${count} baris ${title} disesuaikan.`
          : `Semua baris ${title} sudah selaras dengan ${secondarySyncSourceLabel}.`
      );
    } finally {
      setSyncingIc(false);
    }
  };

  const handleSyncTertiary = async () => {
    if (!onSyncTertiary) return;
    setSyncingTertiary(true);
    try {
      const count = await onSyncTertiary();
      const sourceName = tertiarySyncSourceLabel ?? 'sumber tambahan';
      onNotify(
        count > 0
          ? `Sinkronkan dari ${sourceName} selesai: ${count} baris ${title} disesuaikan.`
          : `Semua baris ${title} sudah selaras dengan ${sourceName}.`
      );
    } finally {
      setSyncingTertiary(false);
    }
  };

  return (
    <div className="flex-1 min-h-0 flex flex-col bg-white">
      <section
        aria-label={`Filter dan Aksi ${title}`}
        className="shrink-0 bg-white border-b border-neutral-200/80 px-4 sm:px-6 py-3 space-y-2.5"
      >
        <div className="flex flex-wrap items-center gap-2">
          <div className="relative flex-1 min-w-[200px]">
            <Search className="w-3.5 h-3.5 text-neutral-400 absolute left-2.5 top-1/2 -translate-y-1/2 pointer-events-none" />
            <input
              type="text"
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              placeholder="Cari Document Number, Store Name, Customer/Vendor Code, Remarks, BRAND..."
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
            aria-label="Filter Brand SO"
            className="saas-input w-full sm:w-auto h-8 px-2.5 text-[12.5px] rounded-md min-w-[136px]"
          >
            <option value="ALL">Semua Brand</option>
            {uniqueBrands.map((b) => (
              <option key={b} value={b}>
                {b}
              </option>
            ))}
          </select>

          <select
            value={storeCodeFilter}
            onChange={(e) => setStoreCodeFilter(e.target.value)}
            aria-label="Filter Store Code SO"
            className="saas-input w-full sm:w-auto h-8 px-2.5 text-[12.5px] rounded-md min-w-[152px]"
          >
            <option value="ALL">Semua Store Code</option>
            {uniqueStoreCodes.map((s) => (
              <option key={s} value={s}>
                {s}
              </option>
            ))}
          </select>

          <select
            value={reasonFilter}
            onChange={(e) => setReasonFilter(e.target.value)}
            aria-label="Filter Reason SO"
            className="saas-input w-full sm:w-auto h-8 px-2.5 text-[12.5px] rounded-md min-w-[144px]"
          >
            <option value="ALL">Semua Reason</option>
            {uniqueReasons.map((r) => (
              <option key={r} value={r}>
                {r}
              </option>
            ))}
          </select>
        </div>

        <div className="flex flex-wrap items-center justify-between gap-2 pt-2 border-t border-neutral-100">
          <div className="text-[12px] text-neutral-500 min-w-0">
            {subtitle ?? (
              <>
                Template <span className="font-mono font-medium text-neutral-700">13 kolom</span> SAP · Document Number s/d BRAND
              </>
            )}
          </div>

          <div className="flex flex-wrap items-center gap-1.5 min-w-0">
            <button
              type="button"
              disabled={syncingItr}
              onClick={handleSyncItr}
              className="saas-btn-subtle inline-flex items-center gap-1.5 h-7 px-2.5 rounded-md text-[12px] font-medium whitespace-nowrap"
            >
              <Link2 className="w-3.5 h-3.5 text-neutral-500 shrink-0" />
              <span>{syncingItr ? 'Menyinkronkan...' : 'Sinkronkan ITR & Toko'}</span>
            </button>

            <button
              type="button"
              disabled={syncingIc}
              onClick={handleSyncIc}
              className="saas-btn-subtle inline-flex items-center gap-1.5 h-7 px-2.5 rounded-md text-[12px] font-medium whitespace-nowrap"
            >
              <Link2 className="w-3.5 h-3.5 text-neutral-500 shrink-0" />
              <span>{syncingIc ? 'Menyinkronkan...' : secondarySyncLabel}</span>
            </button>

            {onSyncTertiary && tertiarySyncLabel && (
              <button
                type="button"
                disabled={syncingTertiary}
                onClick={handleSyncTertiary}
                className="saas-btn-subtle inline-flex items-center gap-1.5 h-7 px-2.5 rounded-md text-[12px] font-medium whitespace-nowrap"
              >
                <Link2 className="w-3.5 h-3.5 text-neutral-500 shrink-0" />
                <span>{syncingTertiary ? 'Menyinkronkan...' : tertiarySyncLabel}</span>
              </button>
            )}

            <button
              type="button"
              onClick={() => {
                onRefresh();
                onNotify(`Data ${title} diperbarui dari server.`);
              }}
              title={`Refresh data ${title}`}
              aria-label="Refresh"
              className="saas-btn-ghost inline-flex items-center justify-center w-7 h-7 rounded-md shrink-0"
            >
              <RefreshCw className="w-3.5 h-3.5" />
            </button>

            <button
              type="button"
              onClick={() => setImportOpen(true)}
              className="saas-btn-secondary inline-flex items-center gap-1.5 h-7 px-2.5 rounded-md text-[12px] font-medium text-neutral-900 whitespace-nowrap"
            >
              <Upload className="w-3.5 h-3.5 text-neutral-600 shrink-0" />
              <span>Import / Paste</span>
            </button>

            <button
              type="button"
              onClick={handleExportExcel}
              className="saas-btn-secondary inline-flex items-center gap-1.5 h-7 px-2.5 rounded-md text-[12px] font-medium whitespace-nowrap"
            >
              <Download className="w-3.5 h-3.5 text-neutral-500 shrink-0" />
              <span>Export Excel (.xlsx)</span>
            </button>

            <button
              type="button"
              onClick={() => setConfirmResetOpen((v) => !v)}
              className="saas-btn-ghost inline-flex items-center gap-1.5 h-7 px-2.5 rounded-md text-[12px] font-medium hover:!bg-rose-50 hover:!text-rose-700 whitespace-nowrap"
            >
              <Trash2 className="w-3.5 h-3.5 shrink-0" />
              <span>Reset Kosong</span>
            </button>
          </div>
        </div>

        {confirmResetOpen && (
          <div className="p-2.5 rounded-md bg-rose-50/80 border border-rose-200/80 flex flex-wrap items-center justify-between gap-2 text-xs">
            <span className="text-rose-900 font-medium">
              Kosongkan semua baris {title} (tetap kosong setelah refresh)?
            </span>
            <div className="flex items-center gap-2">
              <button
                type="button"
                onClick={async () => {
                  await onResetTable('empty');
                  setConfirmResetOpen(false);
                  onNotify(`Tabel ${title} dikosongkan.`);
                }}
                className="px-3 py-1 rounded-md bg-rose-600 hover:bg-rose-700 text-white font-medium whitespace-nowrap transition-colors"
              >
                Ya, Kosongkan Tabel
              </button>
              <button
                type="button"
                onClick={async () => {
                  await onResetTable('restore');
                  setConfirmResetOpen(false);
                  onNotify(`Data contoh ${title} dipulihkan.`);
                }}
                className="saas-btn-secondary px-3 py-1 rounded-md font-medium whitespace-nowrap"
              >
                Pulihkan Data Contoh
              </button>
              <button
                type="button"
                onClick={() => setConfirmResetOpen(false)}
                className="px-2 py-1 text-neutral-600 hover:text-neutral-900 font-medium"
              >
                Batal
              </button>
            </div>
          </div>
        )}
      </section>

      <SpreadsheetGrid
        title={gridTitle}
        allRows={records as unknown as Array<PoReportRecord & Record<string, unknown>>}
        filteredRows={filteredRows as unknown as Array<PoReportRecord & Record<string, unknown>>}
        columns={PO_REPORT_COLUMNS as never}
        columnFilters={columnFilters as never}
        sortBy={sortBy as never}
        sortDir={sortDir}
        onColumnFilterChange={handleColumnFilterChange as never}
        onResetColumnFilters={handleResetColumnFilters}
        onSortChange={handleSortChange as never}
        onUpdateCell={handleUpdateCell as never}
        onBulkUpdateCells={onBulkUpdateCells as never}
        onAppendRowsFromPaste={handleAppendRowsFromPaste}
        onBulkDeleteRows={onBulkDeleteRows}
        onOpenImport={handleOpenImport}
        onRestoreDemo={handleRestoreDemo}
        onNotify={onNotify}
        showQueryStructureToggle
        rowLabelKey="soYuna"
        emptyTitle={`Tabel ${title} kosong.`}
        emptyDescription="Klik kolom target di atas lalu Ctrl+V, impor format 13 kolom (Document Number s/d BRAND) via Import / Paste, atau muat data contoh."
      />

      {importOpen && (
        <GenericImportModal
          open={importOpen}
          title={importTitle ?? `Import / Paste — ${title} (13 Kolom)`}
          description={
            importDescription ??
            'Mendukung format 13 kolom SAP (Document Number, Posting Date, Date of Update, Due Date, Generation Time, Filter, To Warehouse Code, Store Name, Customer/Vendor Code, Total Quantity, Remarks, Document Status, BRAND) serta impor kompatibel dari format 41/50/72 kolom.'
          }
          placeholder={
            importPlaceholder ??
            'Document Number\tPosting Date\tDate of Update\tDue Date\tGeneration Time\tFilter\tTo Warehouse Code\tStore Name\tCustomer/Vendor Code\tTotal Quantity\tRemarks\tDocument Status\tBRAND\n261058337\t10.11.26\t10.11.26\t10.11.26\t17:25\t\t\t\tBUKIT MAS ABADI\t2\tIT HYD 2 PCS TO BUKIT MAS ABADI\tOpen\tHYDROFLASK'
          }
          previewColumns={PO_REPORT_COLUMNS as never}
          mapRows={mapImportRows}
          onClose={handleCloseImport}
          onImport={async (rows, mode) => {
            const count = await onImportRows(rows as unknown as Array<Omit<PoReportRecord, 'id'>>, mode);
            onNotify(`Berhasil mengimpor ${count} baris ke ${title}.`);
            return count;
          }}
        />
      )}
    </div>
  );
});
