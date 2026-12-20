import React, { useCallback, useDeferredValue, useMemo, useState } from 'react';
import { Columns3, Download, Plus, Search, Trash2, Upload, X } from 'lucide-react';
import type { CustomColumnType, CustomTableDef, CustomTableRow } from '../types/customization';
import type { ColumnFilterValue, GenericColumnDef } from '../types/transfer';
import { numberColumnPrefix } from '../utils/templateNumberFormat';
import { filterAndSortGeneric } from '../utils/transferLogic';
import { downloadStyledTableExcel } from '../utils/reportAllExcelExport';
import { useManualEdit } from '../contexts/ManualEditContext';
import { SpreadsheetGrid } from './SpreadsheetGrid';
import { GenericImportModal } from './GenericImportModal';

interface CustomTableGridProps {
  table: CustomTableDef;
  onNotify: (msg: string) => void;
}

function defaultNewestNumberSortKey(table: CustomTableDef): (keyof CustomTableRow & string) | null {
  for (const col of table.columns) {
    if (numberColumnPrefix(col.label, table.label)) return col.key;
  }
  for (const col of table.columns) {
    const label = col.label.trim().toUpperCase();
    if (label.includes('NUMBER') || label.includes('NOMOR') || label === 'DOCUMENT NUMBER') {
      return col.key;
    }
  }
  return null;
}

export function CustomTableGrid({ table, onNotify }: CustomTableGridProps) {
  const {
    editMode,
    getColumnLabel,
    addCustomTableColumn,
    deleteCustomTableColumn,
    updateCustomTableCell,
    bulkUpdateCustomTableCells,
    appendCustomTableRows,
    bulkDeleteCustomTableRows,
    resetCustomTableRows,
  } = useManualEdit();

  const [search, setSearch] = useState('');
  const deferredSearch = useDeferredValue(search);
  const [columnFilters, setColumnFilters] = useState<
    Partial<Record<keyof CustomTableRow & string, ColumnFilterValue>>
  >({});
  const defaultSortKey = defaultNewestNumberSortKey(table);
  const [sortBy, setSortBy] = useState<(keyof CustomTableRow & string) | 'rowNo' | null>(defaultSortKey);
  const [sortDir, setSortDir] = useState<'asc' | 'desc'>(defaultSortKey ? 'desc' : 'asc');
  const [importOpen, setImportOpen] = useState(false);
  const [addColOpen, setAddColOpen] = useState(false);
  const [newColLabel, setNewColLabel] = useState('');
  const [newColType, setNewColType] = useState<CustomColumnType>('text');
  const [confirmClear, setConfirmClear] = useState(false);

  const gridColumns = useMemo<GenericColumnDef<CustomTableRow>[]>(() => {
    return table.columns.map((c) => ({
      key: c.key as keyof CustomTableRow & string,
      label: c.label,
      group: 'TABEL KUSTOM',
      width: Number.parseInt(c.width || '160', 10) || 160,
      type: c.type,
      editable: true,
    }));
  }, [table.columns]);

  const searchKeys = useMemo(() => table.columns.map((c) => c.key), [table.columns]);

  const filteredRows = useMemo(
    () =>
      filterAndSortGeneric(table.rows as unknown as Array<Record<string, unknown>>, {
        search: deferredSearch,
        searchKeys,
        columnFilters: columnFilters as Partial<Record<string, ColumnFilterValue>>,
        sortBy: sortBy as string | null,
        sortDir,
      }) as unknown as CustomTableRow[],
    [table.rows, deferredSearch, searchKeys, columnFilters, sortBy, sortDir]
  );

  const handleColumnFilterChange = useCallback(
    (colKey: keyof CustomTableRow & string, val: ColumnFilterValue | undefined) => {
      setColumnFilters((prev) => {
        const next = { ...prev };
        if (val) {
          next[colKey] = val;
        } else {
          delete next[colKey];
        }
        return next;
      });
    },
    []
  );

  const handleResetColumnFilters = useCallback(() => {
    setColumnFilters({});
  }, []);

  const handleSortChange = useCallback((colKey: (keyof CustomTableRow & string) | 'rowNo') => {
    setSortBy((prev) => {
      if (prev === colKey) {
        setSortDir((d) => (d === 'asc' ? 'desc' : 'asc'));
        return prev;
      }
      setSortDir('asc');
      return colKey;
    });
  }, []);

  const handleExportExcel = useCallback(async () => {
    try {
      const exportCols: GenericColumnDef<Record<string, unknown>>[] = gridColumns.map((c) => ({
        ...c,
        label: getColumnLabel(table.label, c.key, c.label),
      }));
      await downloadStyledTableExcel(
        filteredRows as unknown as Array<Record<string, unknown>>,
        exportCols,
        `${table.label.toLowerCase().replace(/[^a-z0-9]+/g, '-') || 'tabel-kustom'}.xlsx`,
        { sheetName: table.label, freezeCols: 1 }
      );
      onNotify(`Berhasil export ${filteredRows.length} baris ke Excel (.xlsx).`);
    } catch {
      onNotify(`Gagal export ${table.label} ke Excel (.xlsx).`);
    }
  }, [gridColumns, table.label, filteredRows, getColumnLabel, onNotify]);

  const handleAddColSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    const clean = newColLabel.trim();
    if (!clean) return;
    addCustomTableColumn(table.id, clean, newColType);
    setNewColLabel('');
    setNewColType('text');
    setAddColOpen(false);
    onNotify(`Kolom "${clean}" ditambahkan ke ${table.label}.`);
  };

  const mapImportRows = useCallback(
    (parsedRows: string[][]): Array<Omit<CustomTableRow, 'id'>> => {
      if (parsedRows.length === 0) return [];
      const colLabelsLower = table.columns.map((c) =>
        getColumnLabel(table.label, c.key, c.label).toLowerCase().trim()
      );
      const firstRowLower = parsedRows[0].map((v) => String(v ?? '').toLowerCase().trim());
      const matchesHeader = firstRowLower.some((cell, idx) => cell && cell === colLabelsLower[idx]);
      const dataRows = matchesHeader ? parsedRows.slice(1) : parsedRows;
      const nowIso = new Date().toISOString();

      return dataRows
        .filter((r) => r.some((cell) => String(cell ?? '').trim() !== ''))
        .map((r, idx) => {
          const item: Omit<CustomTableRow, 'id'> = {
            rowNo: idx + 1,
            updatedAt: nowIso,
          };
          table.columns.forEach((col, cIdx) => {
            const raw = r[cIdx] ?? '';
            if (col.type === 'number' || col.type === 'decimal') {
              const num = Number.parseFloat(String(raw).replace(/,/g, ''));
              item[col.key] = Number.isFinite(num) ? num : 0;
            } else {
              item[col.key] = String(raw);
            }
          });
          return item;
        });
    },
    [table.columns, table.label, getColumnLabel]
  );

  return (
    <div className="flex min-h-0 flex-1 flex-col bg-white">
      {/* Toolbar */}
      <div className="flex flex-wrap items-center justify-between gap-2 border-b border-slate-200 bg-white px-4 py-2.5">
        <div className="flex min-w-[220px] flex-1 items-center gap-2">
          <div className="relative w-full max-w-sm">
            <Search className="pointer-events-none absolute top-1/2 left-2.5 h-3.5 w-3.5 -translate-y-1/2 text-slate-400" />
            <input
              type="text"
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              placeholder={`Cari di ${table.label}...`}
              className="h-8 w-full rounded-md border border-slate-200 bg-white pr-7 pl-8 text-[12.5px] text-slate-800 placeholder:text-slate-400 focus:border-blue-500 focus:outline-none"
            />
            {search && (
              <button
                type="button"
                onClick={() => setSearch('')}
                className="absolute top-1/2 right-2 -translate-y-1/2 text-slate-400 hover:text-slate-600"
              >
                <X className="h-3.5 w-3.5" />
              </button>
            )}
          </div>
          {table.subtitle && (
            <span className="hidden truncate text-[12px] text-slate-500 lg:inline">
              {table.subtitle}
            </span>
          )}
        </div>

        <div className="flex flex-wrap items-center gap-1.5">
          <button
            type="button"
            onClick={() => setAddColOpen((v) => !v)}
            className={`inline-flex h-8 items-center gap-1.5 rounded-md border px-2.5 text-[12px] font-medium transition-colors ${
              addColOpen
                ? 'border-blue-300 bg-blue-50 text-blue-700'
                : 'border-slate-200 bg-white text-slate-700 hover:bg-slate-50'
            }`}
          >
            <Columns3 className="h-3.5 w-3.5" />
            + Tambah Kolom
          </button>

          <button
            type="button"
            onClick={() => setImportOpen(true)}
            className="inline-flex h-8 items-center gap-1.5 rounded-md border border-slate-200 bg-white px-2.5 text-[12px] font-medium text-slate-700 hover:bg-slate-50"
          >
            <Upload className="h-3.5 w-3.5" />
            Import / Paste
          </button>

          <button
            type="button"
            onClick={handleExportExcel}
            className="inline-flex h-8 items-center gap-1.5 rounded-md border border-slate-200 bg-white px-2.5 text-[12px] font-medium text-slate-700 hover:bg-slate-50"
          >
            <Download className="h-3.5 w-3.5" />
            Export Excel (.xlsx)
          </button>

          {confirmClear ? (
            <div className="inline-flex items-center gap-1 rounded-md border border-rose-200 bg-rose-50 px-2 py-1 text-[11.5px]">
              <span className="text-rose-700">Kosongkan?</span>
              <button
                type="button"
                onClick={async () => {
                  await resetCustomTableRows(table.id);
                  setConfirmClear(false);
                  onNotify(`Semua baris di ${table.label} dikosongkan.`);
                }}
                className="rounded bg-rose-600 px-2 py-0.5 font-medium text-white hover:bg-rose-700"
              >
                Ya
              </button>
              <button
                type="button"
                onClick={() => setConfirmClear(false)}
                className="rounded px-1.5 py-0.5 text-slate-600 hover:bg-white"
              >
                Batal
              </button>
            </div>
          ) : (
            <button
              type="button"
              onClick={() => setConfirmClear(true)}
              className="inline-flex h-8 items-center gap-1.5 rounded-md border border-slate-200 bg-white px-2.5 text-[12px] font-medium text-slate-600 hover:border-rose-200 hover:bg-rose-50 hover:text-rose-700"
            >
              <Trash2 className="h-3.5 w-3.5" />
              Reset Kosong
            </button>
          )}
        </div>
      </div>

      {/* Add column inline drawer */}
      {addColOpen && (
        <form
          onSubmit={handleAddColSubmit}
          className="flex flex-wrap items-center gap-2 border-b border-blue-100 bg-blue-50/60 px-4 py-2"
        >
          <span className="text-[12px] font-medium text-blue-900">Kolom baru:</span>
          <input
            type="text"
            value={newColLabel}
            onChange={(e) => setNewColLabel(e.target.value)}
            placeholder="Nama kolom (mis. Gudang / Tanggal / Catatan)"
            autoFocus
            className="h-7 w-64 rounded border border-blue-200 bg-white px-2.5 text-[12px] text-slate-900 focus:border-blue-500 focus:outline-none"
          />
          <select
            value={newColType}
            onChange={(e) => setNewColType(e.target.value as CustomColumnType)}
            className="h-7 rounded border border-blue-200 bg-white px-2 text-[12px] text-slate-700 focus:border-blue-500 focus:outline-none"
          >
            <option value="text">Teks</option>
            <option value="number">Angka</option>
            <option value="decimal">Desimal</option>
            <option value="date">Tanggal</option>
            <option value="status">Status</option>
          </select>
          <button
            type="submit"
            className="inline-flex h-7 items-center gap-1 rounded bg-blue-600 px-3 text-[12px] font-medium text-white hover:bg-blue-700"
          >
            <Plus className="h-3.5 w-3.5" />
            Simpan Kolom
          </button>
          <button
            type="button"
            onClick={() => setAddColOpen(false)}
            className="h-7 rounded px-2 text-[12px] text-slate-600 hover:bg-white"
          >
            Tutup
          </button>
        </form>
      )}

      {/* Column quick-delete bar when in editMode */}
      {editMode && (
        <div className="flex flex-wrap items-center gap-1.5 border-b border-amber-200/80 bg-amber-50/70 px-4 py-1.5 text-[11.5px]">
          <span className="font-medium text-amber-900">Kelola kolom tabel kustom:</span>
          {table.columns.map((col) => (
            <span
              key={col.key}
              className="inline-flex items-center gap-1 rounded border border-amber-200 bg-white px-2 py-0.5 text-slate-700"
            >
              <span>{getColumnLabel(table.label, col.key, col.label)}</span>
              {table.columns.length > 1 && (
                <button
                  type="button"
                  onClick={() => {
                    deleteCustomTableColumn(table.id, col.key);
                    onNotify(`Kolom "${col.label}" dihapus.`);
                  }}
                  className="text-slate-400 hover:text-rose-600"
                  title={`Hapus kolom ${col.label}`}
                >
                  <X className="h-3 w-3" />
                </button>
              )}
            </span>
          ))}
        </div>
      )}

      {/* Spreadsheet Grid */}
      <div className="flex min-h-0 flex-1 flex-col">
        <SpreadsheetGrid<CustomTableRow>
          title={table.label}
          allRows={table.rows}
          filteredRows={filteredRows}
          columns={gridColumns}
          columnFilters={columnFilters}
          sortBy={sortBy}
          sortDir={sortDir}
          onColumnFilterChange={handleColumnFilterChange}
          onResetColumnFilters={handleResetColumnFilters}
          onSortChange={handleSortChange}
          onUpdateCell={(rowId, colKey, value) =>
            updateCustomTableCell(table.id, rowId, colKey, value)
          }
          onBulkUpdateCells={(updates) =>
            bulkUpdateCustomTableCells(
              table.id,
              updates.map((u) => ({
                rowId: u.rowId,
                colKey: String(u.colKey),
                value: u.value,
              }))
            )
          }
          onBulkDeleteRows={async (ids) => {
            const count = await bulkDeleteCustomTableRows(table.id, ids);
            if (count > 0) onNotify(`${count} baris dihapus dari ${table.label}.`);
          }}
          onAppendRowsFromPaste={async (cellMaps) => {
            await appendCustomTableRows(
              table.id,
              cellMaps as Array<Record<string, unknown>>,
              'append'
            );
          }}
          onOpenImport={() => setImportOpen(true)}
          onRestoreDemo={async () => {
            await appendCustomTableRows(table.id, [{}], 'append');
            onNotify('1 baris kosong ditambahkan — klik sel untuk mulai mengetik.');
          }}
          onNotify={onNotify}
          emptyTitle={`Tabel "${table.label}" masih kosong`}
          emptyDescription='Klik "+ Tambah Baris" di bilah atas atau "Import / Paste" untuk mulai mengisi data.'
        />
      </div>

      <GenericImportModal<CustomTableRow>
        open={importOpen}
        title={`Import / Paste ke ${table.label}`}
        description={`Tempel data dari Excel/CSV sesuai urutan kolom: ${table.columns
          .map((c) => getColumnLabel(table.label, c.key, c.label))
          .join(', ')}`}
        placeholder={table.columns.map((c) => c.label).join('\t')}
        previewColumns={gridColumns}
        mapRows={mapImportRows}
        onClose={() => setImportOpen(false)}
        onImport={(rows, mode) =>
          appendCustomTableRows(table.id, rows as Array<Record<string, unknown>>, mode)
        }
      />
    </div>
  );
}
