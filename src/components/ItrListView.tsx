import React, { useCallback, useDeferredValue, useMemo, useState } from 'react';
import {
  ArrowUpRight,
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
  ITRRecord,
  ItrListRecord,
} from '../types/transfer';
import {
  buildRowsFromPastedCells,
  createEmptyItrListDefaults,
  filterAndSortGeneric,
  ITR_LIST_COLUMNS,
  mapParsedRowsToItrList,
} from '../utils/transferLogic';
import { downloadStyledTableExcel } from '../utils/reportAllExcelExport';
import { SpreadsheetGrid } from './SpreadsheetGrid';
import { GenericImportModal } from './GenericImportModal';

const ITR_LIST_SEARCH_KEYS = [
  'dateCopy',
  'documentNumber',
  'filter',
  'toWarehouseCode',
  'storeName',
  'customerVendorCode',
  'remarks',
  'documentStatus',
];

interface ItrListViewProps {
  records: ItrListRecord[];
  itrRecords: ITRRecord[];
  onRefresh: () => void;
  onUpdateCell: (id: string, patch: Partial<ItrListRecord>) => Promise<void>;
  onBulkUpdateCells: (
    updates: Array<{ rowId: string; colKey: keyof ItrListRecord; value: string }>
  ) => Promise<void>;
  onBulkDeleteRows: (ids: string[]) => Promise<void>;
  onImportRows: (
    rows: Array<Omit<ItrListRecord, 'id'>>,
    mode: 'append' | 'replace'
  ) => Promise<number>;
  onSyncTargets: () => Promise<number>;
  onResetTable: (action: 'empty' | 'restore') => Promise<void>;
  onJumpToItr: (docNumber: string) => void;
  onNotify: (msg: string) => void;
}

export const ItrListView = React.memo(function ItrListView({
  records,
  itrRecords,
  onRefresh,
  onUpdateCell,
  onBulkUpdateCells,
  onBulkDeleteRows,
  onImportRows,
  onSyncTargets,
  onResetTable,
  onJumpToItr,
  onNotify,
}: ItrListViewProps) {
  const [findQuery, setFindQuery] = useState('');
  const deferredQuery = useDeferredValue(findQuery);
  const [columnFilters, setColumnFilters] = useState<
    Partial<Record<keyof ItrListRecord & string, ColumnFilterValue>>
  >({});
  const [sortBy, setSortBy] = useState<(keyof ItrListRecord & string) | 'rowNo' | null>('documentNumber');
  const [sortDir, setSortDir] = useState<'asc' | 'desc'>('desc');
  const [confirmResetOpen, setConfirmResetOpen] = useState(false);
  const [importOpen, setImportOpen] = useState(false);
  const [syncing, setSyncing] = useState(false);

  const itrDocSet = useMemo(() => {
    const set = new Set<string>();
    for (let i = 0; i < itrRecords.length; i++) {
      const doc = itrRecords[i].itrNumber.trim();
      if (doc) set.add(doc);
    }
    return set;
  }, [itrRecords]);

  const filteredRows = useMemo(
    () =>
      filterAndSortGeneric(records as unknown as Array<Record<string, unknown>>, {
        search: deferredQuery,
        searchKeys: ITR_LIST_SEARCH_KEYS,
        columnFilters: columnFilters as Partial<Record<string, ColumnFilterValue>>,
        sortBy: sortBy as string | null,
        sortDir,
      }) as unknown as ItrListRecord[],
    [records, deferredQuery, columnFilters, sortBy, sortDir]
  );

  const handleSortChange = useCallback((colKey: (keyof ItrListRecord & string) | 'rowNo') => {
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
      await onUpdateCell(id, {
        [colKey]:
          colKey === 'totalQuantity'
            ? Number.parseFloat(value.replace(/,/g, '')) || 0
            : value,
      });
    },
    [onUpdateCell]
  );

  const handleAppendRowsFromPaste = useCallback(
    async (cellMaps: Array<Record<string, string>>) => {
      const newRows = buildRowsFromPastedCells(
        ITR_LIST_COLUMNS,
        cellMaps,
        (rowNo) => createEmptyItrListDefaults(rowNo),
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
    (parsed: string[][]) => mapParsedRowsToItrList(parsed, records.length + 1) as never,
    [records.length]
  );

  const renderExtraCell = useCallback(
    (row: ItrListRecord & Record<string, unknown>) => {
      const item = row as unknown as ItrListRecord;
      const doc = item.documentNumber?.trim();
      if (!doc) return <span className="text-slate-300">—</span>;
      const linkedToItr = itrDocSet.has(doc);
      return linkedToItr ? (
        <button
          type="button"
          onClick={() => onJumpToItr(doc)}
          className="inline-flex items-center gap-1 text-indigo-600 hover:text-indigo-800 hover:underline font-medium text-xs"
        >
          <span>Lihat di ITR</span>
          <ArrowUpRight className="w-3 h-3 shrink-0" />
        </button>
      ) : (
        <span className="text-xs text-slate-400">SO / Belum di ITR</span>
      );
    },
    [itrDocSet, onJumpToItr]
  );

  const handleExportExcel = async () => {
    try {
      await downloadStyledTableExcel(
        filteredRows as unknown as Array<Record<string, unknown>>,
        ITR_LIST_COLUMNS as never,
        `list-of-so-itr-${new Date().toISOString().slice(0, 10)}.xlsx`,
        { sheetName: 'List of SO ITR', freezeCols: 2 }
      );
      onNotify(`Berhasil mengekspor ${filteredRows.length} baris List of SO / ITR ke Excel (.xlsx).`);
    } catch {
      onNotify('Gagal mengekspor List of SO / ITR ke Excel (.xlsx).');
    }
  };

  const handleSync = async () => {
    setSyncing(true);
    try {
      const count = await onSyncTargets();
      onNotify(
        count > 0
          ? `Sinkronisasi List of SO / ITR selesai: ${count} baris di ITR & SO diperbarui.`
          : 'Semua baris ITR & SO sudah selaras dengan List of SO / ITR.'
      );
    } finally {
      setSyncing(false);
    }
  };

  return (
    <div className="flex-1 min-h-0 flex flex-col bg-white">
      <section
        aria-label="Toolbar List of SO / ITR"
        className="shrink-0 bg-white border-b border-neutral-200/80 px-4 sm:px-6 py-3 space-y-2.5"
      >
        <div className="flex flex-wrap items-center justify-between gap-2.5">
          <div className="relative flex-1 min-w-[200px] max-w-lg">
            <Search className="w-3.5 h-3.5 text-neutral-400 absolute left-2.5 top-1/2 -translate-y-1/2 pointer-events-none" />
            <input
              type="text"
              value={findQuery}
              onChange={(e) => setFindQuery(e.target.value)}
              placeholder="Cari Document Number, Date Copy, Filter, To Warehouse, Store Name..."
              className="saas-input w-full h-8 pl-8 pr-8 text-[12.5px] rounded-md placeholder:text-neutral-400"
            />
            {findQuery && (
              <button
                type="button"
                onClick={() => setFindQuery('')}
                aria-label="Hapus pencarian"
                className="absolute right-1.5 top-1/2 -translate-y-1/2 p-1 text-neutral-400 hover:text-neutral-800 rounded"
              >
                <X className="w-3.5 h-3.5" />
              </button>
            )}
          </div>

          <div className="flex flex-wrap items-center gap-1.5 min-w-0">
            <button
              type="button"
              disabled={syncing}
              onClick={handleSync}
              className="saas-btn-subtle inline-flex items-center gap-1.5 h-8 px-2.5 rounded-md text-[12px] font-medium whitespace-nowrap"
            >
              <Link2 className="w-3.5 h-3.5 text-neutral-500 shrink-0" />
              <span>{syncing ? 'Menyinkronkan...' : 'Sinkronkan ke ITR & SO'}</span>
            </button>

            <button
              type="button"
              onClick={() => {
                onRefresh();
                onNotify('Data List of SO / ITR diperbarui.');
              }}
              title="Refresh data List of SO / ITR"
              aria-label="Refresh"
              className="saas-btn-ghost inline-flex items-center justify-center w-8 h-8 rounded-md shrink-0"
            >
              <RefreshCw className="w-3.5 h-3.5" />
            </button>

            <button
              type="button"
              onClick={() => setImportOpen(true)}
              className="saas-btn-secondary inline-flex items-center gap-1.5 h-8 px-2.5 rounded-md text-[12px] font-medium text-neutral-900 whitespace-nowrap"
            >
              <Upload className="w-3.5 h-3.5 text-neutral-600 shrink-0" />
              <span>Import / Paste</span>
            </button>

            <button
              type="button"
              onClick={handleExportExcel}
              className="saas-btn-secondary inline-flex items-center gap-1.5 h-8 px-2.5 rounded-md text-[12px] font-medium whitespace-nowrap"
            >
              <Download className="w-3.5 h-3.5 text-neutral-500 shrink-0" />
              <span>Export Excel (.xlsx)</span>
            </button>

            <button
              type="button"
              onClick={() => setConfirmResetOpen((v) => !v)}
              className="saas-btn-ghost inline-flex items-center gap-1.5 h-8 px-2.5 rounded-md text-[12px] font-medium hover:!bg-rose-50 hover:!text-rose-700 whitespace-nowrap"
            >
              <Trash2 className="w-3.5 h-3.5 shrink-0" />
              <span>Reset Kosong</span>
            </button>
          </div>
        </div>

        {confirmResetOpen && (
          <div className="p-2.5 rounded-md bg-rose-50/80 border border-rose-200/80 flex flex-wrap items-center justify-between gap-2 text-xs">
            <span className="text-rose-900 font-medium">
              Kosongkan semua baris List of SO / ITR?
            </span>
            <div className="flex items-center gap-2">
              <button
                type="button"
                onClick={async () => {
                  await onResetTable('empty');
                  setConfirmResetOpen(false);
                  onNotify('Tabel List of SO / ITR dikosongkan.');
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
                  onNotify('Data contoh List of SO / ITR dipulihkan.');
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
        title="List of SO / ITR"
        allRows={records as unknown as Array<ItrListRecord & Record<string, unknown>>}
        filteredRows={filteredRows as unknown as Array<ItrListRecord & Record<string, unknown>>}
        columns={ITR_LIST_COLUMNS as never}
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
        rowLabelKey="documentNumber"
        extraColumnHeader="Link Report"
        renderExtraCell={renderExtraCell as never}
        emptyTitle="Tabel List of SO / ITR kosong."
        emptyDescription="Impor data SAP List of Inventory Transfer Request (dimulai dari Date Copy lalu Document Number) atau klik Muat Data Contoh."
      />

      {importOpen && (
        <GenericImportModal
          open={importOpen}
          title="Import / Paste — List of SO / ITR"
          description="Urutan kolom dimulai dari Date Copy sebelum Document Number, Posting Date, Date of Update, Due Date, Generation Time, Filter, To Warehouse Code, Store Name, Customer/Vendor Code, Total Quantity, Remarks, hingga Document Status. Otomatis menyinkronkan ke ITR & SO."
          placeholder={'Date Copy\tDocument Number\tPosting Date\tDate of Update\tDue Date\tGeneration Time\tFilter\tTo Warehouse Code\tStore Name\tTotal Quantity\tDocument Status\n10.04.19\t193300001\t10.04.19\t12.04.19\t17.04.19\t08:45\tYUNA REGULAR\tBPKDSSPI\tBRATPACK PONDOK INDAH MALL\t22\tClosed'}
          previewColumns={ITR_LIST_COLUMNS as never}
          mapRows={mapImportRows}
          onClose={handleCloseImport}
          onImport={async (rows, mode) => {
            const count = await onImportRows(rows as unknown as Array<Omit<ItrListRecord, 'id'>>, mode);
            onNotify(`Berhasil mengimpor ${count} baris ke List of SO / ITR.`);
            return count;
          }}
        />
      )}
    </div>
  );
});
