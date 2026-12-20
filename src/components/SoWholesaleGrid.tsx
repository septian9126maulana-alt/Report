import React, { useCallback, useDeferredValue, useMemo, useState } from 'react';
import { Download, RefreshCw, Search, Trash2, Upload, X } from 'lucide-react';
import type { ColumnFilterValue, GenericColumnDef, SoWholesaleRecord } from '../types/transfer';
import {
  buildRowsFromPastedCells,
  createEmptySoWholesaleDefaults,
  filterAndSortGeneric,
  ID_NUMERIC_COLLATOR,
  mapParsedRowsToSoWholesale,
  SO_WHOLESALE_COLUMNS,
} from '../utils/transferLogic';
import { downloadStyledTableExcel } from '../utils/reportAllExcelExport';
import { SpreadsheetGrid } from './SpreadsheetGrid';
import { GenericImportModal } from './GenericImportModal';

const SO_WHOLESALE_SEARCH_KEYS = [
  'brand',
  'customerCode',
  'customerName',
  'soNumber',
  'soStatus',
  'refNumber',
  'remarksSo',
  'doNumber',
  'doStatus',
  'remarksDelivery',
];

interface SoWholesaleGridProps {
  records: SoWholesaleRecord[];
  columns?: GenericColumnDef<SoWholesaleRecord>[];
  title: string;
  subtitle: React.ReactNode;
  exportFilePrefix: string;
  demoRowCountLabel?: string;
  importDescription: string;
  importPlaceholder?: string;
  onRefresh: () => void;
  onUpdateCell: (id: string, patch: Partial<SoWholesaleRecord>) => Promise<void>;
  onBulkUpdateCells: (
    updates: Array<{ rowId: string; colKey: keyof SoWholesaleRecord; value: string }>
  ) => Promise<void>;
  onBulkDeleteRows: (ids: string[]) => Promise<void>;
  onImportRows: (
    rows: Array<Omit<SoWholesaleRecord, 'id'>>,
    mode: 'append' | 'replace'
  ) => Promise<number>;
  onResetTable: (action: 'empty' | 'restore') => Promise<void>;
  onNotify: (msg: string) => void;
}

export const SoWholesaleGrid = React.memo(function SoWholesaleGrid({
  records,
  columns = SO_WHOLESALE_COLUMNS,
  title,
  subtitle,
  exportFilePrefix,
  demoRowCountLabel = '31 data contoh',
  importDescription,
  importPlaceholder = 'Brand\tCustomer Code\tCustomer Name\tSO Number\tSO Status\tSO Status Cancel\tRef Number\tSO Date\tSO Qty\tRemarks SO\tDO Number\tDO Status\tDO Status Cancel\tDO Date\tDO Qty\tRemarks Delivery\nHERSCHEL\tCWOD0001\tPT GRANDIA PRIMATAMA SENTOSA\t191000000\tClosed\tN\t192100000\t10.04.19\t22.00\tSHE - HERSCHEL BP STM\t191100985\tClosed\tN\t16.04.19\t22.00\tSHE - HERSCHEL BP STM Based On Sales Orders 191000000.',
  onRefresh,
  onUpdateCell,
  onBulkUpdateCells,
  onBulkDeleteRows,
  onImportRows,
  onResetTable,
  onNotify,
}: SoWholesaleGridProps) {
  const [search, setSearch] = useState('');
  const deferredSearch = useDeferredValue(search);
  const [brandFilter, setBrandFilter] = useState('ALL');
  const [customerFilter, setCustomerFilter] = useState('ALL');
  const [statusFilter, setStatusFilter] = useState('ALL');
  const [columnFilters, setColumnFilters] = useState<
    Partial<Record<keyof SoWholesaleRecord & string, ColumnFilterValue>>
  >({});
  const [sortBy, setSortBy] = useState<(keyof SoWholesaleRecord & string) | 'rowNo' | null>('soNumber');
  const [sortDir, setSortDir] = useState<'asc' | 'desc'>('desc');
  const [confirmResetOpen, setConfirmResetOpen] = useState(false);
  const [importOpen, setImportOpen] = useState(false);

  const { uniqueBrands, uniqueCustomers, uniqueStatuses } = useMemo(() => {
    const brands = new Set<string>();
    const customers = new Set<string>();
    const statuses = new Set<string>();
    for (let i = 0; i < records.length; i += 1) {
      const r = records[i];
      if (r.brand) brands.add(r.brand);
      if (r.customerName) customers.add(r.customerName);
      if (r.soStatus) statuses.add(r.soStatus);
    }
    return {
      uniqueBrands: Array.from(brands).sort(ID_NUMERIC_COLLATOR.compare),
      uniqueCustomers: Array.from(customers).sort(ID_NUMERIC_COLLATOR.compare),
      uniqueStatuses: Array.from(statuses).sort(ID_NUMERIC_COLLATOR.compare),
    };
  }, [records]);

  const filteredRows = useMemo(
    () =>
      filterAndSortGeneric(records as unknown as Array<Record<string, unknown>>, {
        search: deferredSearch,
        searchKeys: SO_WHOLESALE_SEARCH_KEYS,
        columnFilters: columnFilters as Partial<Record<string, ColumnFilterValue>>,
        sortBy: sortBy as string | null,
        sortDir,
        extraPredicate:
          brandFilter === 'ALL' && customerFilter === 'ALL' && statusFilter === 'ALL'
            ? undefined
            : (row) => {
                const r = row as unknown as SoWholesaleRecord;
                if (brandFilter !== 'ALL' && r.brand !== brandFilter) return false;
                if (customerFilter !== 'ALL' && r.customerName !== customerFilter) return false;
                if (statusFilter !== 'ALL' && r.soStatus !== statusFilter) return false;
                return true;
              },
      }) as unknown as SoWholesaleRecord[],
    [records, deferredSearch, brandFilter, customerFilter, statusFilter, columnFilters, sortBy, sortDir]
  );

  const handleSortChange = useCallback((colKey: (keyof SoWholesaleRecord & string) | 'rowNo') => {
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
      const isQty = colKey === 'soQty' || colKey === 'doQty';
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
        (rowNo) => createEmptySoWholesaleDefaults(rowNo),
        records.length + 1
      );
      await onImportRows(newRows, 'append');
    },
    [columns, records.length, onImportRows]
  );

  const handleOpenImport = useCallback(() => setImportOpen(true), []);
  const handleCloseImport = useCallback(() => setImportOpen(false), []);
  const handleRestoreDemo = useCallback(() => onResetTable('restore'), [onResetTable]);
  const mapImportRows = useCallback(
    (parsed: string[][]) => mapParsedRowsToSoWholesale(parsed, records.length + 1) as never,
    [records.length]
  );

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
    brandFilter !== 'ALL' ||
    customerFilter !== 'ALL' ||
    statusFilter !== 'ALL' ||
    Boolean(search) ||
    Object.values(columnFilters).some(Boolean);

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
              placeholder="Cari Brand, Customer, SO Number, Ref Number, DO Number, Remarks..."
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
            value={customerFilter}
            onChange={(e) => setCustomerFilter(e.target.value)}
            aria-label={`Filter Customer ${title}`}
            className="saas-input w-full sm:w-auto h-8 px-2.5 text-[12.5px] rounded-md min-w-[152px] sm:max-w-[220px]"
          >
            <option value="ALL">Semua Customer</option>
            {uniqueCustomers.map((c) => (
              <option key={c} value={c}>
                {c}
              </option>
            ))}
          </select>

          <select
            value={statusFilter}
            onChange={(e) => setStatusFilter(e.target.value)}
            aria-label={`Filter SO Status ${title}`}
            className="saas-input w-full sm:w-auto h-8 px-2.5 text-[12.5px] rounded-md min-w-[132px] sm:max-w-[165px]"
          >
            <option value="ALL">Semua SO Status</option>
            {uniqueStatuses.map((s) => (
              <option key={s} value={s}>
                {s}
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
                  <strong className="font-mono text-neutral-900">
                    {filteredRows.length.toLocaleString('id-ID')}
                  </strong>{' '}
                  dari{' '}
                  <strong className="font-mono text-neutral-900">
                    {records.length.toLocaleString('id-ID')}
                  </strong>{' '}
                  baris
                </span>
                <button
                  type="button"
                  onClick={() => {
                    setBrandFilter('ALL');
                    setCustomerFilter('ALL');
                    setStatusFilter('ALL');
                    setSearch('');
                    setColumnFilters({});
                  }}
                  className="text-indigo-600 hover:text-indigo-800 hover:underline font-medium whitespace-nowrap"
                >
                  Reset semua filter
                </button>
              </span>
            ) : (
              <span>{subtitle}</span>
            )}
          </div>

          <div className="flex flex-wrap items-center gap-1.5 min-w-0">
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
              Kosongkan seluruh baris {title} (tetap kosong setelah refresh)?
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
                  onNotify(`${demoRowCountLabel} ${title} dipulihkan.`);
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
        title={title}
        allRows={records as unknown as Array<SoWholesaleRecord & Record<string, unknown>>}
        filteredRows={filteredRows as unknown as Array<SoWholesaleRecord & Record<string, unknown>>}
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
        rowLabelKey="soNumber"
        emptyTitle={`Tabel ${title} kosong.`}
        emptyDescription="Klik kolom pada baris target di atas lalu Ctrl+V, gunakan Import / Paste (16 kolom mulai Brand hingga Remarks Delivery), atau klik Muat Data Contoh."
      />

      {importOpen && (
        <GenericImportModal
          open={importOpen}
          title={`Import / Paste — ${title} (16 Kolom)`}
          description={importDescription}
          placeholder={importPlaceholder}
          previewColumns={columns as never}
          mapRows={mapImportRows}
          onClose={handleCloseImport}
          onImport={async (rows, mode) => {
            const count = await onImportRows(
              rows as unknown as Array<Omit<SoWholesaleRecord, 'id'>>,
              mode
            );
            onNotify(`Berhasil mengimpor ${count} baris ke ${title}.`);
            return count;
          }}
        />
      )}
    </div>
  );
});
