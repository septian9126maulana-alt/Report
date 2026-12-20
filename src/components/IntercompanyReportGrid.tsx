import React, { useCallback, useDeferredValue, useMemo, useState } from 'react';
import { Download, RefreshCw, Search, Trash2, Upload, X } from 'lucide-react';
import type { ColumnFilterValue, PoReportRecord } from '../types/transfer';
import {
  buildRowsFromPastedCells,
  createEmptyPoReportDefaults,
  filterAndSortGeneric,
  ID_NUMERIC_COLLATOR,
  INTERCOMPANY_COLUMNS,
  mapParsedRowsToPoReport,
} from '../utils/transferLogic';
import { downloadStyledTableExcel } from '../utils/reportAllExcelExport';
import { SpreadsheetGrid } from './SpreadsheetGrid';
import { GenericImportModal } from './GenericImportModal';

const IC_SEARCH_KEYS = [
  'brand',
  'storeCode',
  'poGps',
  'soYuna',
  'doYuna',
  'grpoGps',
  'toNumber',
  'tiNumber',
  'iReapTiDocNumber',
  'toReturNumber',
  'reason',
];

interface IntercompanyReportGridProps {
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
  onResetTable: (action: 'empty' | 'restore') => Promise<void>;
  onNotify: (msg: string) => void;
}

export const IntercompanyReportGrid = React.memo(function IntercompanyReportGrid({
  records,
  onRefresh,
  onUpdateCell,
  onBulkUpdateCells,
  onBulkDeleteRows,
  onImportRows,
  onResetTable,
  onNotify,
}: IntercompanyReportGridProps) {
  const [search, setSearch] = useState('');
  const deferredSearch = useDeferredValue(search);
  const [brandFilter, setBrandFilter] = useState('ALL');
  const [storeCodeFilter, setStoreCodeFilter] = useState('ALL');
  const [reasonFilter, setReasonFilter] = useState('ALL');
  const [columnFilters, setColumnFilters] = useState<
    Partial<Record<keyof PoReportRecord & string, ColumnFilterValue>>
  >({});
  const [sortBy, setSortBy] = useState<(keyof PoReportRecord & string) | 'rowNo' | null>('poGps');
  const [sortDir, setSortDir] = useState<'asc' | 'desc'>('desc');
  const [confirmResetOpen, setConfirmResetOpen] = useState(false);
  const [importOpen, setImportOpen] = useState(false);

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
        searchKeys: IC_SEARCH_KEYS,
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
        INTERCOMPANY_COLUMNS,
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
    (parsed: string[][]) => mapParsedRowsToPoReport(parsed, records.length + 1, true) as never,
    [records.length]
  );

  const handleExportExcel = async () => {
    try {
      await downloadStyledTableExcel(
        filteredRows as unknown as Array<Record<string, unknown>>,
        INTERCOMPANY_COLUMNS as never,
        `intercompany-report-${new Date().toISOString().slice(0, 10)}.xlsx`,
        { sheetName: 'Intercompany Report', freezeCols: 2 }
      );
      onNotify(`Berhasil mengekspor ${filteredRows.length} baris Intercompany Report ke Excel (.xlsx).`);
    } catch {
      onNotify('Gagal mengekspor Intercompany Report ke Excel (.xlsx).');
    }
  };

  return (
    <div className="flex-1 min-h-0 flex flex-col bg-white">
      <section
        aria-label="Filter dan Aksi Intercompany Report"
        className="shrink-0 bg-white border-b border-neutral-200/80 px-4 sm:px-6 py-3 space-y-2.5"
      >
        <div className="flex flex-wrap items-center gap-2">
          <div className="relative flex-1 min-w-[200px]">
            <Search className="w-3.5 h-3.5 text-neutral-400 absolute left-2.5 top-1/2 -translate-y-1/2 pointer-events-none" />
            <input
              type="text"
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              placeholder="Cari Brand, Store Code, PO GPS, SO YUNA, DO YUNA, GRPO, TO/TI..."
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
            aria-label="Filter Brand Intercompany"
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
            aria-label="Filter Store Code Intercompany"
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
            aria-label="Filter Reason Intercompany"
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
            Menampilkan <strong className="font-mono text-neutral-900">{filteredRows.length.toLocaleString('id-ID')}</strong> baris · Sumber sinkronisasi <span className="font-mono font-medium text-neutral-700">DO YUNA</span> &amp; <span className="font-mono font-medium text-neutral-700">GRPO</span> ke SO
          </div>

          <div className="flex flex-wrap items-center gap-1.5 min-w-0">
            <button
              type="button"
              onClick={() => {
                onRefresh();
                onNotify('Data Intercompany Report diperbarui.');
              }}
              title="Refresh data Intercompany"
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
              Kosongkan semua baris Intercompany Report?
            </span>
            <div className="flex items-center gap-2">
              <button
                type="button"
                onClick={async () => {
                  await onResetTable('empty');
                  setConfirmResetOpen(false);
                  onNotify('Tabel Intercompany Report dikosongkan.');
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
                  onNotify('Data contoh Intercompany Report dipulihkan.');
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
        title="Intercompany Report"
        allRows={records as unknown as Array<PoReportRecord & Record<string, unknown>>}
        filteredRows={filteredRows as unknown as Array<PoReportRecord & Record<string, unknown>>}
        columns={INTERCOMPANY_COLUMNS as never}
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
        rowLabelKey="poGps"
        emptyTitle="Tabel Intercompany Report kosong."
        emptyDescription="Klik kolom target di atas lalu Ctrl+V, atau impor 41 kolom (PO GPS s/d TO & TI Retur) untuk memantau dan menyinkronkan data ke tab SO."
      />

      {importOpen && (
        <GenericImportModal
          open={importOpen}
          title="Import / Paste — Intercompany Report (41 Kolom)"
          description="Tempel 41 kolom data PO GPS, SO YUNA, DO YUNA, GRPO GPS, TO & TI, serta TO & TI Retur. Baris dengan TO Number yang cocok akan otomatis menyinkronkan kolom DO YUNA hingga TI Retur Qty di template SO."
          placeholder={'Brand\tStore Code\tPO GPS\tPO Status\tSO YUNA\tDO YUNA\tGRPO GPS\tTO Number\nTIMBUK2\tBPKDSCGI\tPO-GPS-9001\tClosed\t202100045\tDO-YUN-7001\tGRPO-8001\t193500000'}
          previewColumns={INTERCOMPANY_COLUMNS as never}
          mapRows={mapImportRows}
          onClose={handleCloseImport}
          onImport={async (rows, mode) => {
            const count = await onImportRows(rows as unknown as Array<Omit<PoReportRecord, 'id'>>, mode);
            onNotify(`Berhasil mengimpor ${count} baris ke Intercompany Report.`);
            return count;
          }}
        />
      )}
    </div>
  );
});
