import React, { useCallback, useDeferredValue, useMemo, useState } from 'react';
import {
  ArrowUpRight,
  Download,
  Link2,
  Plus,
  RefreshCw,
  Search,
  Trash2,
  Upload,
  X,
} from 'lucide-react';
import type { ColumnFilterValue, StoreItem } from '../types/transfer';
import {
  buildRowsFromPastedCells,
  createEmptyStoreDefaults,
  filterAndSortGeneric,
  ID_NUMERIC_COLLATOR,
  mapParsedRowsToStores,
  STORE_COLUMNS,
} from '../utils/transferLogic';
import { downloadStyledTableExcel } from '../utils/reportAllExcelExport';
import { SpreadsheetGrid } from './SpreadsheetGrid';
import { GenericImportModal } from './GenericImportModal';

const STORE_SEARCH_KEYS = [
  'warehouseCode',
  'warehouseName',
  'street',
  'block',
  'zipCode',
  'city',
  'county',
  'country',
  'state',
  'location',
  'warehouseType',
  'taxOffice',
  'addressName2',
  'addressName3',
  'businessPartnerCode',
  'conceptStore',
  'channel',
];

interface StoreListViewProps {
  stores: StoreItem[];
  onRefresh: () => void;
  onCreateStore: (payload: Partial<StoreItem>) => Promise<void>;
  onUpdateStore: (id: string, patch: Partial<StoreItem>) => Promise<void>;
  onBulkUpdateCells: (
    updates: Array<{ rowId: string; colKey: keyof StoreItem; value: string }>
  ) => Promise<void>;
  onBulkDeleteRows: (ids: string[]) => Promise<void>;
  onImportStores: (
    rows: Array<Omit<StoreItem, 'id'>>,
    mode: 'append' | 'replace'
  ) => Promise<number>;
  onSyncStoresToTargets: () => Promise<number>;
  onResetTable: (action: 'empty' | 'restore') => Promise<void>;
  onLinkToWarehouseInItr: (warehouseCode: string) => void;
  onNotify: (msg: string) => void;
}

export const StoreListView = React.memo(function StoreListView({
  stores,
  onRefresh,
  onCreateStore,
  onUpdateStore,
  onBulkUpdateCells,
  onBulkDeleteRows,
  onImportStores,
  onSyncStoresToTargets,
  onResetTable,
  onLinkToWarehouseInItr,
  onNotify,
}: StoreListViewProps) {
  const [search, setSearch] = useState('');
  const deferredSearch = useDeferredValue(search);
  const [channelFilter, setChannelFilter] = useState('ALL');
  const [columnFilters, setColumnFilters] = useState<
    Partial<Record<keyof StoreItem & string, ColumnFilterValue>>
  >({});
  const [sortBy, setSortBy] = useState<(keyof StoreItem & string) | 'rowNo' | null>('warehouseCode');
  const [sortDir, setSortDir] = useState<'asc' | 'desc'>('desc');

  const [showAddForm, setShowAddForm] = useState(false);
  const [warehouseCode, setWarehouseCode] = useState('');
  const [warehouseName, setWarehouseName] = useState('');
  const [city, setCity] = useState('Jakarta');
  const [channel, setChannel] = useState('SIS');
  const [warehouseType, setWarehouseType] = useState('Retail Store');

  const [confirmResetOpen, setConfirmResetOpen] = useState(false);
  const [importOpen, setImportOpen] = useState(false);
  const [syncing, setSyncing] = useState(false);

  const channels = useMemo(() => {
    const set = new Set<string>();
    for (let i = 0; i < stores.length; i++) {
      if (stores[i].channel) set.add(stores[i].channel);
    }
    return Array.from(set).sort(ID_NUMERIC_COLLATOR.compare);
  }, [stores]);

  const filteredRows = useMemo(
    () =>
      filterAndSortGeneric(stores as unknown as Array<Record<string, unknown>>, {
        search: deferredSearch,
        searchKeys: STORE_SEARCH_KEYS,
        columnFilters: columnFilters as Partial<Record<string, ColumnFilterValue>>,
        sortBy: sortBy as string | null,
        sortDir,
        extraPredicate:
          channelFilter === 'ALL'
            ? undefined
            : (row) => {
                const s = row as unknown as StoreItem;
                return s.channel === channelFilter;
              },
      }) as unknown as StoreItem[],
    [stores, deferredSearch, channelFilter, columnFilters, sortBy, sortDir]
  );

  const handleSortChange = useCallback((colKey: (keyof StoreItem & string) | 'rowNo') => {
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
      await onUpdateStore(id, { [colKey]: value });
    },
    [onUpdateStore]
  );

  const handleAppendRowsFromPaste = useCallback(
    async (cellMaps: Array<Record<string, string>>) => {
      const newRows = buildRowsFromPastedCells(
        STORE_COLUMNS,
        cellMaps,
        () => createEmptyStoreDefaults(),
        stores.length + 1
      );
      await onImportStores(newRows, 'append');
    },
    [stores.length, onImportStores]
  );

  const handleOpenImport = useCallback(() => setImportOpen(true), []);
  const handleCloseImport = useCallback(() => setImportOpen(false), []);
  const handleRestoreDemo = useCallback(() => onResetTable('restore'), [onResetTable]);
  const mapImportRows = useCallback((parsed: string[][]) => mapParsedRowsToStores(parsed) as never, []);

  const renderExtraCell = useCallback(
    (row: StoreItem & Record<string, unknown>) => {
      const s = row as unknown as StoreItem;
      return (
        <button
          type="button"
          onClick={() => onLinkToWarehouseInItr(s.warehouseCode)}
          className="inline-flex items-center gap-1 text-indigo-600 hover:text-indigo-800 hover:underline font-medium text-xs"
        >
          <span>Filter di ITR</span>
          <ArrowUpRight className="w-3 h-3 shrink-0" />
        </button>
      );
    },
    [onLinkToWarehouseInItr]
  );

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!warehouseName.trim()) return;
    await onCreateStore({
      warehouseCode: warehouseCode.trim(),
      warehouseName: warehouseName.trim(),
      city: city.trim(),
      channel: channel.trim(),
      warehouseType: warehouseType.trim(),
      inactive: 'N',
    });
    setWarehouseCode('');
    setWarehouseName('');
    setShowAddForm(false);
    onNotify('Master Store Name baru ditambahkan.');
  };

  const handleSync = async () => {
    setSyncing(true);
    try {
      const count = await onSyncStoresToTargets();
      onNotify(
        count > 0
          ? `Sinkronkan Store Name selesai: ${count} baris ITR & SO diperbarui.`
          : 'Semua Store Name & Filter pada ITR & SO sudah selaras.'
      );
    } finally {
      setSyncing(false);
    }
  };

  const handleExportExcel = async () => {
    try {
      await downloadStyledTableExcel(
        filteredRows as unknown as Array<Record<string, unknown>>,
        STORE_COLUMNS as never,
        `store-name-master-${new Date().toISOString().slice(0, 10)}.xlsx`,
        { sheetName: 'Store Name', freezeCols: 2 }
      );
      onNotify(`Berhasil mengekspor ${filteredRows.length} data Store Name ke Excel (.xlsx).`);
    } catch {
      onNotify('Gagal mengekspor Store Name ke Excel (.xlsx).');
    }
  };

  return (
    <div className="flex-1 min-h-0 flex flex-col bg-white">
      <section
        aria-label="Filter dan Aksi Store Name"
        className="shrink-0 bg-white border-b border-neutral-200/80 px-4 sm:px-6 py-3 space-y-2.5"
      >
        <div className="flex flex-wrap items-center justify-between gap-2.5">
          <div className="flex flex-wrap items-center gap-2 flex-1 min-w-[240px]">
            <div className="relative flex-1 min-w-[180px] max-w-md">
              <Search className="w-3.5 h-3.5 text-neutral-400 absolute left-2.5 top-1/2 -translate-y-1/2 pointer-events-none" />
              <input
                type="text"
                value={search}
                onChange={(e) => setSearch(e.target.value)}
                placeholder="Cari Warehouse Code, Warehouse Name, Street, City, BP Code, Channel..."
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
              value={channelFilter}
              onChange={(e) => setChannelFilter(e.target.value)}
              aria-label="Filter Channel Store Name"
              className="saas-input h-8 px-2.5 text-[12.5px] rounded-md min-w-[144px]"
            >
              <option value="ALL">Semua Channel</option>
              {channels.map((c) => (
                <option key={c} value={c}>
                  {c}
                </option>
              ))}
            </select>
          </div>

          <div className="flex flex-wrap items-center gap-1.5 min-w-0">
            <button
              type="button"
              onClick={() => setShowAddForm((v) => !v)}
              className="saas-btn-secondary inline-flex items-center gap-1.5 h-8 px-2.5 rounded-md text-[12px] font-medium text-neutral-900 whitespace-nowrap"
            >
              <Plus className="w-3.5 h-3.5 text-neutral-700 shrink-0" />
              <span>Tambah Store</span>
            </button>

            <button
              type="button"
              disabled={syncing}
              onClick={handleSync}
              className="saas-btn-subtle inline-flex items-center gap-1.5 h-8 px-2.5 rounded-md text-[12px] font-medium whitespace-nowrap"
            >
              <Link2 className="w-3.5 h-3.5 text-neutral-500 shrink-0" />
              <span>{syncing ? 'Menyinkronkan...' : 'Sinkronkan Store Name'}</span>
            </button>

            <button
              type="button"
              onClick={() => {
                onRefresh();
                onNotify('Data Store Name diperbarui.');
              }}
              title="Refresh data Store Name"
              aria-label="Refresh"
              className="saas-btn-ghost inline-flex items-center justify-center w-8 h-8 rounded-md shrink-0"
            >
              <RefreshCw className="w-3.5 h-3.5" />
            </button>

            <button
              type="button"
              onClick={() => setImportOpen(true)}
              className="saas-btn-secondary inline-flex items-center gap-1.5 h-8 px-2.5 rounded-md text-[12px] font-medium whitespace-nowrap"
            >
              <Upload className="w-3.5 h-3.5 text-neutral-500 shrink-0" />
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

        {showAddForm && (
          <form
            onSubmit={handleSubmit}
            className="pt-3 border-t border-neutral-100 grid grid-cols-1 md:grid-cols-6 gap-2.5 items-end"
          >
            <div>
              <label className="block text-[11.5px] font-medium text-neutral-600 mb-1">
                Warehouse Code *
              </label>
              <input
                type="text"
                required
                value={warehouseCode}
                onChange={(e) => setWarehouseCode(e.target.value)}
                placeholder="BPKDSCGI"
                className="saas-input w-full h-8 px-2.5 text-xs rounded-md font-mono"
              />
            </div>
            <div className="md:col-span-2">
              <label className="block text-[11.5px] font-medium text-neutral-600 mb-1">
                Warehouse Name (Store Name) *
              </label>
              <input
                type="text"
                required
                value={warehouseName}
                onChange={(e) => setWarehouseName(e.target.value)}
                placeholder="BRATPACK GRAND INDONESIA"
                className="saas-input w-full h-8 px-2.5 text-xs rounded-md"
              />
            </div>
            <div>
              <label className="block text-[11.5px] font-medium text-neutral-600 mb-1">City</label>
              <input
                type="text"
                value={city}
                onChange={(e) => setCity(e.target.value)}
                className="saas-input w-full h-8 px-2.5 text-xs rounded-md"
              />
            </div>
            <div>
              <label className="block text-[11.5px] font-medium text-neutral-600 mb-1">Channel</label>
              <input
                type="text"
                value={channel}
                onChange={(e) => setChannel(e.target.value)}
                className="saas-input w-full h-8 px-2.5 text-xs rounded-md"
              />
            </div>
            <div className="flex items-center gap-2">
              <button
                type="submit"
                className="saas-btn-primary h-8 px-3.5 rounded-md text-xs font-medium whitespace-nowrap"
              >
                Simpan
              </button>
              <button
                type="button"
                onClick={() => setShowAddForm(false)}
                className="saas-btn-secondary h-9 px-3 rounded-lg text-xs font-medium whitespace-nowrap"
              >
                Batal
              </button>
            </div>
          </form>
        )}

        {confirmResetOpen && (
          <div className="p-3 rounded-lg bg-rose-50/80 border border-rose-200 flex flex-wrap items-center justify-between gap-2 text-xs">
            <span className="text-rose-900 font-medium">Kosongkan semua baris Store Name?</span>
            <div className="flex items-center gap-2">
              <button
                type="button"
                onClick={async () => {
                  await onResetTable('empty');
                  setConfirmResetOpen(false);
                  onNotify('Tabel Store Name dikosongkan.');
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
                  onNotify('Data contoh Store Name dipulihkan.');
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
        title="Store Name (Master Warehouse)"
        allRows={stores as unknown as Array<StoreItem & Record<string, unknown>>}
        filteredRows={filteredRows as unknown as Array<StoreItem & Record<string, unknown>>}
        columns={STORE_COLUMNS as never}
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
        rowLabelKey="warehouseCode"
        extraColumnHeader="Link To WH"
        renderExtraCell={renderExtraCell as never}
        emptyTitle="Master Store Name kosong."
        emptyDescription="Tambahkan Store Name baru atau impor daftar 27 kolom master gudang SAP (Warehouse Code s/d Creation Date - History)."
      />

      {importOpen && (
        <GenericImportModal
          open={importOpen}
          title="Import / Paste — Store Name (Master Warehouse · 27 Kolom)"
          description="Tempel 27 kolom master gudang SAP (Warehouse Code, Warehouse Name, Street, Block, Zip Code, City, County, Country, State, Location, Building/Floor/Room, Default Bin Internal Number, Inactive, Warehouse Type, Tax Office, Address Name 2, Address Name 3, Business Partner Code, Store Phone Number, Close Date 1, Close Date 2, SQM, STAFF, OPEN STORE, CONCEPT STORE, CHANNEL, Creation Date - History). Otomatis menyinkronkan Store Name & Filter ke ITR dan SO."
          placeholder={'Warehouse Code\tWarehouse Name\tStreet\tBlock\tZip Code\tCity\tCounty\tCountry\tState\tLocation\n01\tGeneral Warehouse\t\t\t\t\t\tID\t\t\nAIG0001\tARCA INTRANSIT GPS\tJl. Thamrin\t\t10350\tJakarta Pusat\t\tID\tJK\t'}
          previewColumns={STORE_COLUMNS as never}
          mapRows={mapImportRows}
          onClose={handleCloseImport}
          onImport={async (rows, mode) => {
            const count = await onImportStores(rows as unknown as Array<Omit<StoreItem, 'id'>>, mode);
            onNotify(`Berhasil mengimpor ${count} Store Name ke master.`);
            return count;
          }}
        />
      )}
    </div>
  );
});
