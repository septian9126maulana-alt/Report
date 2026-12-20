import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { ArrowUpRight, CheckCircle2, ChevronLeft, ChevronRight, Search, Truck, X } from 'lucide-react';
import type { ITRRecord } from '../types/transfer';
import { computeNextCellPosition, ID_NUMERIC_COLLATOR, paginateRecords } from '../utils/transferLogic';

interface ReportTabsViewProps {
  tab: 'sj-keluar' | 'sj-masuk';
  itrRecords: ITRRecord[];
  onUpdateItr: (id: string, patch: Partial<ITRRecord>) => Promise<void>;
  onSelectItrDetail: (record: ITRRecord) => void;
}

const PAGE_SIZE = 100;
const COL_COUNT = 8;

export const ReportTabsView = React.memo(function ReportTabsView({
  tab,
  itrRecords,
  onUpdateItr,
  onSelectItrDetail,
}: ReportTabsViewProps) {
  const [page, setPage] = useState(1);
  const [search, setSearch] = useState('');
  const [activeCell, setActiveCell] = useState<{ row: number; col: number } | null>(null);
  const rootRef = useRef<HTMLDivElement>(null);
  const skipAutoSelectRef = useRef(false);
  const today = new Date().toISOString().slice(0, 10);

  useEffect(() => {
    setPage(1);
    setSearch('');
    setActiveCell(null);
  }, [tab]);

  const baseRows = useMemo(() => {
    const filtered =
      tab === 'sj-keluar'
        ? itrRecords.filter((r) => r.toNumber || r.status === 'Open' || r.status === 'TIn')
        : itrRecords.filter((r) => r.status === 'TIn' || r.status === 'Closed' || r.tInNumber);
    return filtered.slice().sort((a, b) => {
      const as = a.itrNumber || '';
      const bs = b.itrNumber || '';
      if (as === bs) return 0;
      if (as === '') return 1;
      if (bs === '') return -1;
      return ID_NUMERIC_COLLATOR.compare(bs, as);
    });
  }, [tab, itrRecords]);

  const activeRows = useMemo(() => {
    const q = search.trim().toLowerCase();
    if (!q) return baseRows;
    return baseRows.filter((r) =>
      [r.itrNumber, r.toNumber, r.tInNumber, r.storeName, r.toWarehouse, r.brand, r.status]
        .filter(Boolean)
        .some((val) => String(val).toLowerCase().includes(q))
    );
  }, [baseRows, search]);

  const pagination = useMemo(
    () => paginateRecords(activeRows, page, PAGE_SIZE),
    [activeRows, page]
  );

  const visibleCount = pagination.slice.length;

  const focusCellEl = useCallback((row: number, col: number) => {
    requestAnimationFrame(() => {
      const td = rootRef.current?.querySelector<HTMLElement>(`td[data-cell="${row}:${col}"]`);
      td?.scrollIntoView({ block: 'nearest', inline: 'nearest' });
    });
  }, []);

  const handleKeyDown = useCallback(
    (e: React.KeyboardEvent<HTMLDivElement>) => {
      const target = e.target as HTMLElement | null;
      if (target && (target.tagName === 'INPUT' || target.tagName === 'TEXTAREA')) return;
      if (visibleCount === 0) return;
      if (
        e.key === 'ArrowRight' ||
        e.key === 'ArrowLeft' ||
        e.key === 'ArrowDown' ||
        e.key === 'ArrowUp' ||
        e.key === 'Tab' ||
        e.key === 'Home' ||
        e.key === 'End' ||
        e.key === 'PageDown' ||
        e.key === 'PageUp'
      ) {
        if (!activeCell) {
          e.preventDefault();
          setActiveCell({ row: 0, col: 0 });
          focusCellEl(0, 0);
          return;
        }
        const res = computeNextCellPosition({
          rowCount: visibleCount,
          colCount: COL_COUNT,
          currentRow: activeCell.row,
          currentCol: activeCell.col,
          key: e.key,
          shiftKey: e.shiftKey,
          ctrlOrMetaKey: e.ctrlKey || e.metaKey,
        });
        if (res.handled) {
          e.preventDefault();
          setActiveCell({ row: res.nextRow, col: res.nextCol });
          focusCellEl(res.nextRow, res.nextCol);
        }
        return;
      }

      if (e.key === 'Enter' && activeCell) {
        const td = rootRef.current?.querySelector<HTMLElement>(
          `td[data-cell="${activeCell.row}:${activeCell.col}"]`
        );
        const btn = td?.querySelector<HTMLButtonElement>('button');
        if (btn) {
          e.preventDefault();
          btn.click();
        }
      } else if (e.key === 'Escape' && activeCell) {
        e.preventDefault();
        setActiveCell(null);
      }
    },
    [activeCell, focusCellEl, visibleCount]
  );

  const cellHighlight = (row: number, col: number) =>
    activeCell?.row === row && activeCell?.col === col
      ? 'bg-indigo-50/70 ring-2 ring-inset ring-indigo-500'
      : '';

  const selectCell = (row: number, col: number) => {
    skipAutoSelectRef.current = true;
    setActiveCell({ row, col });
    rootRef.current?.focus({ preventScroll: true });
  };

  const handleRootFocus = (e: React.FocusEvent<HTMLDivElement>) => {
    if (skipAutoSelectRef.current) {
      skipAutoSelectRef.current = false;
      return;
    }
    if (e.target === rootRef.current && !activeCell && visibleCount > 0) {
      setActiveCell({ row: 0, col: 0 });
    }
  };

  const searchControl = (
    <div className="flex flex-wrap items-center gap-3">
      <div className="relative w-64 max-w-full">
        <Search className="w-3.5 h-3.5 text-neutral-400 absolute left-2.5 top-1/2 -translate-y-1/2 pointer-events-none" />
        <input
          type="text"
          value={search}
          onChange={(e) => {
            setSearch(e.target.value);
            setPage(1);
            setActiveCell(null);
          }}
          placeholder="Cari ITR, TO, TIn, Store Name..."
          aria-label={tab === 'sj-keluar' ? 'Cari dokumen SJ Keluar' : 'Cari dokumen SJ Masuk'}
          className="saas-input w-full h-8 pl-8 pr-8 text-[12.5px] rounded-md placeholder:text-neutral-400"
        />
        {search && (
          <button
            type="button"
            onClick={() => {
              setSearch('');
              setPage(1);
              setActiveCell(null);
            }}
            aria-label="Hapus pencarian"
            className="absolute right-1.5 top-1/2 -translate-y-1/2 p-1 text-neutral-400 hover:text-neutral-800 rounded"
          >
            <X className="w-3.5 h-3.5" />
          </button>
        )}
      </div>
      <span className="text-xs font-mono tabular-nums text-neutral-500 whitespace-nowrap">
        {activeRows.length} dokumen
      </span>
    </div>
  );

  const footer =
    activeRows.length > 0 ? (
      <div className="shrink-0 px-4 sm:px-6 py-2.5 border-t border-neutral-200/80 bg-white flex items-center justify-between text-xs text-neutral-600">
        <span className="text-[11.5px] text-neutral-500 font-mono tabular-nums">
          Menampilkan <strong className="text-neutral-900">{pagination.startIndex}–{pagination.endIndex}</strong> dari{' '}
          <strong className="text-neutral-900">{activeRows.length}</strong> dokumen
        </span>
        <div className="flex items-center gap-1.5">
          <button
            type="button"
            disabled={pagination.currentPage <= 1}
            onClick={() => setPage((p) => Math.max(1, p - 1))}
            aria-label="Halaman sebelumnya"
            className="saas-btn-secondary p-1.5 rounded-md disabled:opacity-40"
          >
            <ChevronLeft className="w-3.5 h-3.5" />
          </button>
          <span className="font-mono tabular-nums text-xs font-medium text-neutral-700 px-2">
            {pagination.currentPage} / {pagination.totalPages}
          </span>
          <button
            type="button"
            disabled={pagination.currentPage >= pagination.totalPages}
            onClick={() => setPage((p) => Math.min(pagination.totalPages, p + 1))}
            aria-label="Halaman berikutnya"
            className="saas-btn-secondary p-1.5 rounded-md disabled:opacity-40"
          >
            <ChevronRight className="w-3.5 h-3.5" />
          </button>
        </div>
      </div>
    ) : null;

  if (tab === 'sj-keluar') {
    return (
      <div
        ref={rootRef}
        tabIndex={0}
        data-spreadsheet-grid="true"
        onFocus={handleRootFocus}
        onKeyDown={handleKeyDown}
        className="flex-1 min-h-0 flex flex-col bg-white overflow-hidden focus:outline-none"
      >
        <div className="shrink-0 px-4 sm:px-6 py-3.5 border-b border-neutral-200/80 bg-white flex flex-wrap items-center justify-between gap-3">
          <div className="min-w-0">
            <h2 className="text-[13.5px] font-semibold text-neutral-900">SJ Keluar (Transfer Out / TOut)</h2>
            <p className="text-[12px] text-neutral-500 mt-0.5">
              Daftar dokumen siap kirim (Open) dan yang sudah diterbitkan Surat Jalan Keluar (TO).
            </p>
          </div>
          {searchControl}
        </div>
        <div className="grid-scroll flex-1 min-h-[280px] overflow-auto">
          <table className="w-full border-collapse text-xs">
            <thead className="sticky top-0 z-10 saas-thead-gradient">
              <tr className="saas-thead-gradient border-b border-slate-200/95 text-slate-700">
                <th className="px-4 py-2.5 text-left font-semibold border-r border-slate-200/80">ITR Number</th>
                <th className="px-4 py-2.5 text-left font-semibold border-r border-slate-200/80">Store Name</th>
                <th className="px-4 py-2.5 text-left font-semibold border-r border-slate-200/80">Brand</th>
                <th className="px-4 py-2.5 text-left font-semibold border-r border-slate-200/80">TO Number</th>
                <th className="px-4 py-2.5 text-left font-semibold border-r border-slate-200/80">TO Date</th>
                <th className="px-4 py-2.5 text-right font-semibold border-r border-slate-200/80">TO Qty</th>
                <th className="px-4 py-2.5 text-left font-semibold border-r border-slate-200/80">Status</th>
                <th className="px-4 py-2.5 text-right font-semibold">Aksi Cepat</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-200/75">
              {pagination.slice.length === 0 ? (
                <tr>
                  <td colSpan={COL_COUNT} className="px-6 py-12 text-center text-slate-500">
                    {search.trim()
                      ? `Tidak ada dokumen SJ Keluar yang cocok dengan "${search.trim()}".`
                      : 'Belum ada dokumen SJ Keluar.'}
                  </td>
                </tr>
              ) : (
                pagination.slice.map((r, idx) => (
                  <tr
                    key={r.id}
                    className={`${idx % 2 === 0 ? 'saas-row-odd' : 'saas-row-even'} transition-colors`}
                  >
                    <td data-cell={`${idx}:0`} onMouseDown={() => selectCell(idx, 0)} className={`px-4 py-2.5 border-r border-slate-200/75 font-mono cursor-cell ${cellHighlight(idx, 0)}`}>
                      <button
                        type="button"
                        onClick={() => onSelectItrDetail(r)}
                        className="inline-flex items-center gap-1 text-indigo-600 hover:text-indigo-800 hover:underline font-semibold"
                      >
                        <span>{r.itrNumber}</span>
                        <ArrowUpRight className="w-3 h-3 opacity-70 shrink-0" />
                      </button>
                    </td>
                    <td data-cell={`${idx}:1`} onMouseDown={() => selectCell(idx, 1)} className={`px-4 py-2.5 border-r border-slate-200/75 text-slate-800 cursor-cell ${cellHighlight(idx, 1)}`}>{r.storeName || r.toWarehouse}</td>
                    <td data-cell={`${idx}:2`} onMouseDown={() => selectCell(idx, 2)} className={`px-4 py-2.5 border-r border-slate-200/75 text-slate-600 cursor-cell ${cellHighlight(idx, 2)}`}>{r.brand}</td>
                    <td data-cell={`${idx}:3`} onMouseDown={() => selectCell(idx, 3)} className={`px-4 py-2.5 border-r border-slate-200/75 font-mono text-slate-800 cursor-cell ${cellHighlight(idx, 3)}`}>{r.toNumber || <span className="text-slate-400">Belum ada TO</span>}</td>
                    <td data-cell={`${idx}:4`} onMouseDown={() => selectCell(idx, 4)} className={`px-4 py-2.5 border-r border-slate-200/75 font-mono text-slate-500 cursor-cell ${cellHighlight(idx, 4)}`}>{r.tOutDate || '—'}</td>
                    <td data-cell={`${idx}:5`} onMouseDown={() => selectCell(idx, 5)} className={`px-4 py-2.5 border-r border-slate-200/75 text-right font-mono tabular-nums cursor-cell ${cellHighlight(idx, 5)}`}>{r.tOutQty || r.itrQty}</td>
                    <td data-cell={`${idx}:6`} onMouseDown={() => selectCell(idx, 6)} className={`px-4 py-2.5 border-r border-slate-200/75 font-semibold cursor-cell ${r.status === 'Open' ? 'text-blue-600' : r.status === 'TIn' ? 'text-amber-600' : r.status === 'Closed' ? 'text-emerald-600' : 'text-rose-600'} ${cellHighlight(idx, 6)}`}>{r.status}</td>
                    <td data-cell={`${idx}:7`} onMouseDown={() => selectCell(idx, 7)} className={`px-4 py-2.5 text-right cursor-cell ${cellHighlight(idx, 7)}`}>
                      {!r.toNumber && r.status === 'Open' ? (
                        <button
                          type="button"
                          onClick={() =>
                            onUpdateItr(r.id, {
                              toNumber: `1935${String(10000 + Math.max(0, pagination.startIndex - 1) + idx).padStart(5, '0')}`,
                              tOutDate: today,
                              tOutQty: r.itrQty || 10,
                              status: 'TIn',
                            })
                          }
                          className="saas-btn-primary inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-[11.5px] font-medium whitespace-nowrap"
                        >
                          <Truck className="w-3.5 h-3.5" />
                          Terbitkan TOut
                        </button>
                      ) : (
                        <span className="text-xs text-slate-400">Sudah TOut</span>
                      )}
                    </td>
                  </tr>
                ))
              )}
            </tbody>
          </table>
        </div>
        {footer}
      </div>
    );
  }

  return (
    <div
      ref={rootRef}
      tabIndex={0}
      data-spreadsheet-grid="true"
      onFocus={handleRootFocus}
      onKeyDown={handleKeyDown}
      className="flex-1 min-h-0 flex flex-col bg-white overflow-hidden focus:outline-none"
    >
      <div className="shrink-0 px-4 sm:px-6 py-3.5 border-b border-neutral-200/80 bg-white flex flex-wrap items-center justify-between gap-3">
        <div className="min-w-0">
          <h2 className="text-[13.5px] font-semibold text-neutral-900">SJ Masuk (Transfer In / TIn)</h2>
          <p className="text-[12px] text-neutral-500 mt-0.5">
            Konfirmasi penerimaan barang (TIn) di Store Name tujuan agar status dokumen menjadi Closed.
          </p>
        </div>
        {searchControl}
      </div>
      <div className="grid-scroll flex-1 min-h-[280px] overflow-auto">
        <table className="w-full border-collapse text-xs">
          <thead className="sticky top-0 z-10 saas-thead-gradient">
            <tr className="saas-thead-gradient border-b border-slate-200/95 text-slate-700">
              <th className="px-4 py-2.5 text-left font-semibold border-r border-slate-200/80">ITR Number</th>
              <th className="px-4 py-2.5 text-left font-semibold border-r border-slate-200/80">TO Number</th>
              <th className="px-4 py-2.5 text-left font-semibold border-r border-slate-200/80">Store Name</th>
              <th className="px-4 py-2.5 text-left font-semibold border-r border-slate-200/80">TIn Number</th>
              <th className="px-4 py-2.5 text-left font-semibold border-r border-slate-200/80">TIn Date</th>
              <th className="px-4 py-2.5 text-right font-semibold border-r border-slate-200/80">TIn Qty</th>
              <th className="px-4 py-2.5 text-left font-semibold border-r border-slate-200/80">Status</th>
              <th className="px-4 py-2.5 text-right font-semibold">Aksi Cepat</th>
            </tr>
          </thead>
          <tbody className="divide-y divide-slate-200/75">
            {pagination.slice.length === 0 ? (
              <tr>
                <td colSpan={COL_COUNT} className="px-6 py-12 text-center text-slate-500">
                  {search.trim()
                    ? `Tidak ada dokumen SJ Masuk yang cocok dengan "${search.trim()}".`
                    : 'Belum ada dokumen SJ Masuk.'}
                </td>
              </tr>
            ) : (
              pagination.slice.map((r, idx) => (
                <tr
                  key={r.id}
                  className={`${idx % 2 === 0 ? 'saas-row-odd' : 'saas-row-even'} transition-colors`}
                >
                  <td data-cell={`${idx}:0`} onMouseDown={() => selectCell(idx, 0)} className={`px-4 py-2.5 border-r border-slate-200/75 font-mono cursor-cell ${cellHighlight(idx, 0)}`}>
                    <button
                      type="button"
                      onClick={() => onSelectItrDetail(r)}
                      className="inline-flex items-center gap-1 text-indigo-600 hover:text-indigo-800 hover:underline font-semibold"
                    >
                      <span>{r.itrNumber}</span>
                      <ArrowUpRight className="w-3 h-3 opacity-70 shrink-0" />
                    </button>
                  </td>
                  <td data-cell={`${idx}:1`} onMouseDown={() => selectCell(idx, 1)} className={`px-4 py-2.5 border-r border-slate-200/75 font-mono text-slate-700 cursor-cell ${cellHighlight(idx, 1)}`}>{r.toNumber || '—'}</td>
                  <td data-cell={`${idx}:2`} onMouseDown={() => selectCell(idx, 2)} className={`px-4 py-2.5 border-r border-slate-200/75 text-slate-800 cursor-cell ${cellHighlight(idx, 2)}`}>{r.storeName || r.toWarehouse}</td>
                  <td data-cell={`${idx}:3`} onMouseDown={() => selectCell(idx, 3)} className={`px-4 py-2.5 border-r border-slate-200/75 font-mono text-slate-700 cursor-cell ${cellHighlight(idx, 3)}`}>{r.tInNumber || <span className="text-slate-400">Menunggu TIn</span>}</td>
                  <td data-cell={`${idx}:4`} onMouseDown={() => selectCell(idx, 4)} className={`px-4 py-2.5 border-r border-slate-200/75 font-mono text-slate-500 cursor-cell ${cellHighlight(idx, 4)}`}>{r.tInDate || '—'}</td>
                  <td data-cell={`${idx}:5`} onMouseDown={() => selectCell(idx, 5)} className={`px-4 py-2.5 border-r border-slate-200/75 text-right font-mono tabular-nums cursor-cell ${cellHighlight(idx, 5)}`}>{r.tInQty || '—'}</td>
                  <td data-cell={`${idx}:6`} onMouseDown={() => selectCell(idx, 6)} className={`px-4 py-2.5 border-r border-slate-200/75 font-semibold cursor-cell ${r.status === 'TIn' ? 'text-amber-600' : r.status === 'Closed' ? 'text-emerald-600' : 'text-slate-700'} ${cellHighlight(idx, 6)}`}>{r.status}</td>
                  <td data-cell={`${idx}:7`} onMouseDown={() => selectCell(idx, 7)} className={`px-4 py-2.5 text-right cursor-cell ${cellHighlight(idx, 7)}`}>
                    {r.status === 'TIn' ? (
                      <button
                        type="button"
                        onClick={() =>
                          onUpdateItr(r.id, {
                            tInNumber: `1937${String(10000 + Math.max(0, pagination.startIndex - 1) + idx).padStart(5, '0')}`,
                            tInDate: today,
                            tInQty: r.tOutQty || r.itrQty,
                            status: 'Closed',
                          })
                        }
                        className="saas-btn-primary inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-[11.5px] font-medium whitespace-nowrap"
                      >
                        <CheckCircle2 className="w-3.5 h-3.5" />
                        Konfirmasi TIn
                      </button>
                    ) : (
                      <span className="text-emerald-600 font-semibold text-xs">Closed</span>
                    )}
                  </td>
                </tr>
              ))
            )}
          </tbody>
        </table>
      </div>
      {footer}
    </div>
  );
});

