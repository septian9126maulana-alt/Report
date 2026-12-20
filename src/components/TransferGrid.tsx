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
import type {
  ColumnFilterValue,
  GenericColumnDef,
  ITRRecord,
  KpiFilter,
} from '../types/transfer';
import {
  buildRowsFromPastedCells,
  createEmptyITRDefaults,
  filterAndSortGeneric,
  ID_NUMERIC_COLLATOR,
  ITR_COLUMNS,
  mapParsedRowsToITR,
} from '../utils/transferLogic';
import { downloadStyledTableExcel } from '../utils/reportAllExcelExport';
import { SpreadsheetGrid } from './SpreadsheetGrid';
import { GenericImportModal } from './GenericImportModal';

const ITR_SEARCH_KEYS = [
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
];

interface TransferGridProps {
  records: ITRRecord[];
  columns?: GenericColumnDef<ITRRecord>[];
  kpiFilter: KpiFilter;
  initialSearch?: string;
  title?: string;
  reportSourceLabel?: string;
  syncButtonLabel?: string;
  exportFilePrefix?: string;
  demoRowCountLabel?: string;
  importTitle?: string;
  importDescription?: string;
  importPlaceholder?: string;
  emptyTitle?: string;
  emptyDescription?: string;
  onClearKpiFilter: () => void;
  onRefresh: () => void;
  onUpdateCell: (id: string, patch: Partial<ITRRecord>) => Promise<void>;
  onBulkUpdateCells: (
    updates: Array<{ rowId: string; colKey: keyof ITRRecord; value: string }>
  ) => Promise<void>;
  onBulkDeleteRows: (ids: string[]) => Promise<void>;
  onImportRows: (
    rows: Array<Omit<ITRRecord, 'id'>>,
    mode: 'append' | 'replace'
  ) => Promise<number>;
  onSyncToFromReport: () => Promise<number>;
  onResetTable: (action: 'empty' | 'restore') => Promise<void>;
  onSelectItrDetail: (rec: ITRRecord) => void;
  onNotify: (msg: string) => void;
}

export const TransferGrid = React.memo(function TransferGrid({
  records,
  columns = ITR_COLUMNS,
  kpiFilter,
  initialSearch = '',
  title = 'ITR YUNA',
  reportSourceLabel = 'ITR - TOut - TIn Report YUNA',
  syncButtonLabel = 'Sinkronkan TO dari Report',
  exportFilePrefix = 'itr-master',
  demoRowCountLabel = '24 data contoh',
  importTitle,
  importDescription,
  importPlaceholder,
  emptyTitle,
  emptyDescription,
  onClearKpiFilter,
  onRefresh,
  onUpdateCell,
  onBulkUpdateCells,
  onBulkDeleteRows,
  onImportRows,
  onSyncToFromReport,
  onResetTable,
  onSelectItrDetail,
  onNotify,
}: TransferGridProps) {
  const [search, setSearch] = useState(initialSearch);
  const deferredSearch = useDeferredValue(search);
  const [brandFilter, setBrandFilter] = useState('ALL');
  const [warehouseFilter, setWarehouseFilter] = useState('ALL');
  const [reasonFilter, setReasonFilter] = useState('ALL');
  const [columnFilters, setColumnFilters] = useState<
    Partial<Record<keyof ITRRecord & string, ColumnFilterValue>>
  >({});
  const [sortBy, setSortBy] = useState<(keyof ITRRecord & string) | 'rowNo' | null>('itrNumber');
  const [sortDir, setSortDir] = useState<'asc' | 'desc'>('desc');
  const [confirmResetOpen, setConfirmResetOpen] = useState(false);
  const [importOpen, setImportOpen] = useState(false);
  const [syncingTo, setSyncingTo] = useState(false);

  React.useEffect(() => {
    if (initialSearch) setSearch(initialSearch);
  }, [initialSearch]);

  const { uniqueBrands, uniqueWarehouses, uniqueReasons } = useMemo(() => {
    const brands = new Set<string>();
    const warehouses = new Set<string>();
    const reasons = new Set<string>();
    for (let i = 0; i < records.length; i++) {
      const r = records[i];
      if (r.brand) brands.add(r.brand);
      if (r.fromWarehouse) warehouses.add(r.fromWarehouse);
      if (r.toWarehouse) warehouses.add(r.toWarehouse);
      if (r.storeName) warehouses.add(r.storeName);
      if (r.reason) reasons.add(r.reason);
    }
    return {
      uniqueBrands: Array.from(brands).sort(ID_NUMERIC_COLLATOR.compare),
      uniqueWarehouses: Array.from(warehouses).sort(ID_NUMERIC_COLLATOR.compare),
      uniqueReasons: Array.from(reasons).sort(ID_NUMERIC_COLLATOR.compare),
    };
  }, [records]);

  const filteredRows = useMemo(
    () =>
      filterAndSortGeneric(records as unknown as Array<Record<string, unknown>>, {
        search: deferredSearch,
        searchKeys: ITR_SEARCH_KEYS,
        columnFilters: columnFilters as Partial<Record<string, ColumnFilterValue>>,
        sortBy: sortBy as string | null,
        sortDir,
        extraPredicate:
          kpiFilter === 'ALL' &&
          brandFilter === 'ALL' &&
          warehouseFilter === 'ALL' &&
          reasonFilter === 'ALL'
            ? undefined
            : (row) => {
                const r = row as unknown as ITRRecord;
                if (kpiFilter !== 'ALL' && r.status !== kpiFilter) return false;
                if (brandFilter !== 'ALL' && r.brand !== brandFilter) return false;
                if (warehouseFilter !== 'ALL') {
                  const hit =
                    r.fromWarehouse === warehouseFilter ||
                    r.toWarehouse === warehouseFilter ||
                    r.storeName === warehouseFilter;
                  if (!hit) return false;
                }
                if (reasonFilter !== 'ALL' && r.reason !== reasonFilter) return false;
                return true;
              },
      }) as unknown as ITRRecord[],
    [records, deferredSearch, brandFilter, warehouseFilter, reasonFilter, kpiFilter, columnFilters, sortBy, sortDir]
  );

  const handleSortChange = useCallback((colKey: (keyof ITRRecord & string) | 'rowNo') => {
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
      const isQty =
        colKey === 'itrQty' ||
        colKey === 'totalQty' ||
        colKey === 'tOutQty' ||
        colKey === 'tInQty';
      await onUpdateCell(id, {
        [colKey]: isQty ? Number.parseFloat(value.replace(/,/g, '')) || 0 : value,
      });
    },
    [onUpdateCell]
  );

  const handleAppendRowsFromPaste = useCallback(
    async (cellMaps: Array<Record<string, string>>) => {
      const newRows = buildRowsFromPastedCells(
        columns,
        cellMaps,
        (rowNo) => createEmptyITRDefaults(rowNo),
        records.length + 1
      );
      await onImportRows(newRows, 'append');
    },
    [columns, records.length, onImportRows]
  );

  const handleOpenImport = useCallback(() => setImportOpen(true), []);
  const handleCloseImport = useCallback(() => setImportOpen(false), []);
  const handleRestoreDemo = useCallback(() => onResetTable('restore'), [onResetTable]);
  const handleClickDocLink = useCallback(
    (row: ITRRecord & Record<string, unknown>) => onSelectItrDetail(row as unknown as ITRRecord),
    [onSelectItrDetail]
  );
  const mapImportRows = useCallback(
    (parsed: string[][]) => mapParsedRowsToITR(parsed, records.length + 1, undefined, columns) as never,
    [columns, records.length]
  );

  const handleSyncTo = async () => {
    setSyncingTo(true);
    try {
      const count = await onSyncToFromReport();
      onNotify(
        count > 0
          ? `${syncButtonLabel} selesai: ${count} baris ${title} diperbarui.`
          : `Semua TO Number di ${title} sudah selaras dengan ${reportSourceLabel}.`
      );
    } finally {
      setSyncingTo(false);
    }
  };

  const handleExportExcel = async () => {
    try {
      await downloadStyledTableExcel(
        filteredRows as unknown as Array<Record<string, unknown>>,
        columns as unknown as GenericColumnDef<Record<string, unknown>>[],
        `${exportFilePrefix}-${new Date().toISOString().slice(0, 10)}.xlsx`,
        { sheetName: title, freezeCols: 2 }
      );
      onNotify(`Berhasil mengekspor ${filteredRows.length} baris ${title} ke Excel (.xlsx).`);
    } catch {
      onNotify(`Gagal mengekspor ${title} ke Excel (.xlsx).`);
    }
  };

  const hasAnyFilter =
    kpiFilter !== 'ALL' ||
    brandFilter !== 'ALL' ||
    warehouseFilter !== 'ALL' ||
    reasonFilter !== 'ALL' ||
    Boolean(search) ||
    Object.values(columnFilters).some(Boolean);

  return (
    <div className="flex-1 min-h-0 flex flex-col bg-white">
      <section
        aria-label="Filter dan Aksi Tabel ITR"
        className="shrink-0 bg-white border-b border-neutral-200/80 px-4 sm:px-6 py-3 space-y-2.5"
      >
        <div className="flex flex-wrap items-center gap-2">
          <div className="relative flex-1 min-w-[200px]">
            <Search className="w-3.5 h-3.5 text-neutral-400 absolute left-2.5 top-1/2 -translate-y-1/2 pointer-events-none" />
            <input
              type="text"
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              placeholder="Cari Document Number, Filter, To Warehouse Code, Store Name, Customer/Vendor, Remarks..."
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
            aria-label="Filter Brand ITR"
            className="saas-input w-full sm:w-auto h-8 px-2.5 text-[12.5px] rounded-md min-w-[136px] sm:max-w-[180px]"
          >
            <option value="ALL">Semua Brand</option>
            {uniqueBrands.map((b) => (
              <option key={b} value={b}>
                {b}
              </option>
            ))}
          </select>

          <select
            value={warehouseFilter}
            onChange={(e) => setWarehouseFilter(e.target.value)}
            aria-label="Filter Gudang ITR"
            className="saas-input w-full sm:w-auto h-8 px-2.5 text-[12.5px] rounded-md min-w-[144px] sm:max-w-[190px]"
          >
            <option value="ALL">Semua Gudang</option>
            {uniqueWarehouses.map((w) => (
              <option key={w} value={w}>
                {w}
              </option>
            ))}
          </select>

          <select
            value={reasonFilter}
            onChange={(e) => setReasonFilter(e.target.value)}
            aria-label="Filter Reason ITR"
            className="saas-input w-full sm:w-auto h-8 px-2.5 text-[12.5px] rounded-md min-w-[144px] sm:max-w-[190px]"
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
            {hasAnyFilter ? (
              <span className="inline-flex flex-wrap items-center gap-2">
                <span>
                  Filter aktif ·{' '}
                  <strong className="font-mono text-neutral-900">{filteredRows.length.toLocaleString('id-ID')}</strong> dari{' '}
                  <strong className="font-mono text-neutral-900">{records.length.toLocaleString('id-ID')}</strong> baris
                </span>
                <button
                  type="button"
                  onClick={() => {
                    onClearKpiFilter();
                    setBrandFilter('ALL');
                    setWarehouseFilter('ALL');
                    setReasonFilter('ALL');
                    setSearch('');
                    setColumnFilters({});
                  }}
                  className="text-indigo-600 hover:text-indigo-800 hover:underline font-medium whitespace-nowrap"
                >
                  Reset semua filter
                </button>
              </span>
            ) : (
              <span>
                Template <span className="font-mono font-medium text-neutral-700">{columns.length} kolom</span> SAP · Klik{' '}
                <span className="font-mono font-medium text-neutral-700">Document Number</span> untuk melihat detail
              </span>
            )}
          </div>

          <div className="flex flex-wrap items-center gap-1.5 min-w-0">
            <button
              type="button"
              disabled={syncingTo}
              onClick={handleSyncTo}
              className="saas-btn-subtle inline-flex items-center gap-1.5 h-7 px-2.5 rounded-md text-[12px] font-medium whitespace-nowrap"
            >
              <Link2 className="w-3.5 h-3.5 text-neutral-500 shrink-0" />
              <span>{syncingTo ? 'Menyinkronkan...' : syncButtonLabel}</span>
            </button>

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
              Kosongkan semua baris {title} (tetap kosong setelah F5/Refresh)?
            </span>
            <div className="flex items-center gap-2">
              <button
                type="button"
                onClick={async () => {
                  await onResetTable('empty');
                  setConfirmResetOpen(false);
                  onNotify(`Tabel ${title} telah dikosongkan.`);
                }}
                className="px-3 py-1.5 rounded-lg bg-rose-600 hover:bg-rose-700 text-white font-semibold whitespace-nowrap transition-colors"
              >
                Ya, Kosongkan Tabel
              </button>
              <button
                type="button"
                onClick={async () => {
                  await onResetTable('restore');
                  setConfirmResetOpen(false);
                  onNotify(`${demoRowCountLabel} ${title} dipulihkan.`);
                }}
                className="saas-btn-secondary px-3 py-1.5 rounded-lg font-medium whitespace-nowrap"
              >
                Pulihkan Data Contoh
              </button>
              <button
                type="button"
                onClick={() => setConfirmResetOpen(false)}
                className="px-2.5 py-1.5 text-slate-600 hover:text-slate-900 font-medium"
              >
                Batal
              </button>
            </div>
          </div>
        )}
      </section>

      <SpreadsheetGrid
        title={title}
        allRows={records as unknown as Array<ITRRecord & Record<string, unknown>>}
        filteredRows={filteredRows as unknown as Array<ITRRecord & Record<string, unknown>>}
        columns={columns as never}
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
        docLinkColKey="itrNumber"
        onClickDocLink={handleClickDocLink as never}
        rowLabelKey="itrNumber"
        emptyTitle={emptyTitle ?? `Tabel ${title} kosong.`}
        emptyDescription={
          emptyDescription ??
          `Gunakan Buat ${title} Baru, tempel langsung (Ctrl+V) pada baris target di atas, Import / Paste data dari Excel, atau pulihkan data contoh.`
        }
      />

      {importOpen && (
        <GenericImportModal
          open={importOpen}
          title={importTitle ?? `Import / Paste — ${title} (${columns.length} Kolom)`}
          description={
            importDescription ??
            `Tempel baris Excel/CSV mulai dari Document Number, Posting Date, Date of Update, Due Date, Generation Time, Filter, To Warehouse Code, Store Name, Customer/Vendor Code, Total Quantity, Remarks, hingga Document Status. Tetap mendukung sinkronisasi otomatis dengan master Store Name dan ${reportSourceLabel}.`
          }
          placeholder={
            importPlaceholder ??
            'Document Number\tPosting Date\tDate of Update\tDue Date\tGeneration Time\tFilter\tTo Warehouse Code\tStore Name\tCustomer/Vendor Code\tTotal Quantity\tRemarks\tDocument Status\n233302707\t16.10.23\t16.10.23\t16.10.23\t15:01\tSBS (CV SUMBER BERKAT SEJAHTERA)\tYUNA REGULAR\t\t\t1\tIRV-HYD-TRANSFER TO HF BW-1\tOpen'
          }
          previewColumns={columns as never}
          mapRows={mapImportRows}
          onClose={handleCloseImport}
          onImport={async (rows, mode) => {
            const count = await onImportRows(rows as unknown as Array<Omit<ITRRecord, 'id'>>, mode);
            onNotify(`Berhasil mengimpor ${count} baris dokumen ${title}.`);
            return count;
          }}
        />
      )}
    </div>
  );
});
