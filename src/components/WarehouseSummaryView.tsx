import React, { useCallback, useMemo, useRef, useState } from 'react';
import { ArrowUpRight, Search, X } from 'lucide-react';
import type { ITRRecord } from '../types/transfer';
import { computeNextCellPosition, computeWarehouseSummary } from '../utils/transferLogic';

interface WarehouseSummaryViewProps {
  records: ITRRecord[];
  onDrillDownStore: (storeName: string) => void;
}

const SUMMARY_COLS = 10;

export function WarehouseSummaryView({ records, onDrillDownStore }: WarehouseSummaryViewProps) {
  const allSummaryRows = useMemo(() => computeWarehouseSummary(records), [records]);
  const [search, setSearch] = useState('');
  const [activeCell, setActiveCell] = useState<{ row: number; col: number } | null>(null);
  const rootRef = useRef<HTMLDivElement>(null);
  const skipAutoSelectRef = useRef(false);

  const summaryRows = useMemo(() => {
    const q = search.trim().toLowerCase();
    if (!q) return allSummaryRows;
    return allSummaryRows.filter(
      (r) =>
        r.storeName.toLowerCase().includes(q) ||
        r.brand.toLowerCase().includes(q)
    );
  }, [allSummaryRows, search]);

  const totals = useMemo(
    () =>
      summaryRows.reduce(
        (acc, r) => ({
          docs: acc.docs + r.totalDocs,
          open: acc.open + r.openCount,
          tin: acc.tin + r.inTransitCount,
          closed: acc.closed + r.closedCount,
          cancel: acc.cancel + r.cancelledCount,
          itrQty: acc.itrQty + r.totalItrQty,
          tOutQty: acc.tOutQty + r.totalTOutQty,
          tInQty: acc.tInQty + r.totalTInQty,
        }),
        { docs: 0, open: 0, tin: 0, closed: 0, cancel: 0, itrQty: 0, tOutQty: 0, tInQty: 0 }
      ),
    [summaryRows]
  );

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
      if (summaryRows.length === 0) return;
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
          rowCount: summaryRows.length,
          colCount: SUMMARY_COLS,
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
        const rowTarget = summaryRows[activeCell.row];
        if (rowTarget) {
          e.preventDefault();
          onDrillDownStore(rowTarget.storeName);
        }
      } else if (e.key === 'Escape' && activeCell) {
        e.preventDefault();
        setActiveCell(null);
      }
    },
    [activeCell, focusCellEl, onDrillDownStore, summaryRows]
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
    if (e.target === rootRef.current && !activeCell && summaryRows.length > 0) {
      setActiveCell({ row: 0, col: 0 });
    }
  };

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
          <h2 className="text-[13.5px] font-semibold text-neutral-900">Ringkasan Gudang &amp; Store Name</h2>
          <p className="text-[12px] text-neutral-500 mt-0.5">
            Klik nama gudang untuk langsung menyaring dokumen ITR terkait.
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-3">
          <div className="relative w-64 max-w-full">
            <Search className="w-3.5 h-3.5 text-neutral-400 absolute left-2.5 top-1/2 -translate-y-1/2 pointer-events-none" />
            <input
              type="text"
              value={search}
              onChange={(e) => {
                setSearch(e.target.value);
                setActiveCell(null);
              }}
              placeholder="Cari Store Name atau Brand..."
              aria-label="Cari ringkasan gudang"
              className="saas-input w-full h-8 pl-8 pr-8 text-[12.5px] rounded-md placeholder:text-neutral-400"
            />
            {search && (
              <button
                type="button"
                onClick={() => {
                  setSearch('');
                  setActiveCell(null);
                }}
                aria-label="Hapus pencarian gudang"
                className="absolute right-1.5 top-1/2 -translate-y-1/2 p-1 text-neutral-400 hover:text-neutral-800 rounded"
              >
                <X className="w-3.5 h-3.5" />
              </button>
            )}
          </div>
          <div className="text-xs text-neutral-500 font-mono tabular-nums whitespace-nowrap">
            {summaryRows.length} kelompok · {totals.itrQty.toLocaleString('id-ID')} pcs ITR
          </div>
        </div>
      </div>

      <div className="grid-scroll flex-1 min-h-[280px] overflow-auto">
        <table className="w-full border-collapse text-xs">
          <thead className="sticky top-0 z-10 saas-thead-gradient">
            <tr className="saas-thead-gradient border-b border-slate-200/95 text-slate-700">
              <th className="px-4 py-2.5 text-left font-semibold border-r border-slate-200/80">Store Name / Gudang Tujuan</th>
              <th className="px-4 py-2.5 text-left font-semibold border-r border-slate-200/80">Brand</th>
              <th className="px-4 py-2.5 text-right font-semibold border-r border-slate-200/80">Total ITR</th>
              <th className="px-4 py-2.5 text-right font-semibold border-r border-slate-200/80 text-blue-600">Open</th>
              <th className="px-4 py-2.5 text-right font-semibold border-r border-slate-200/80 text-amber-600">TIn</th>
              <th className="px-4 py-2.5 text-right font-semibold border-r border-slate-200/80 text-emerald-600">Closed</th>
              <th className="px-4 py-2.5 text-right font-semibold border-r border-slate-200/80 text-rose-600">Cancel Y</th>
              <th className="px-4 py-2.5 text-right font-semibold border-r border-slate-200/80">ITR Qty</th>
              <th className="px-4 py-2.5 text-right font-semibold border-r border-slate-200/80">TOut Qty</th>
              <th className="px-4 py-2.5 text-right font-semibold">TIn Qty</th>
            </tr>
          </thead>
          <tbody className="divide-y divide-slate-200/75">
            {summaryRows.length === 0 ? (
              <tr>
                <td colSpan={SUMMARY_COLS} className="px-6 py-12 text-center text-slate-500">
                  {search.trim()
                    ? `Tidak ada gudang atau brand yang cocok dengan "${search.trim()}".`
                    : 'Belum ada data ITR untuk diringkas.'}
                </td>
              </tr>
            ) : (
              summaryRows.map((row, idx) => (
                <tr
                  key={`${row.storeName}-${row.brand}`}
                  className={`${idx % 2 === 0 ? 'saas-row-odd' : 'saas-row-even'} transition-colors`}
                >
                  <td data-cell={`${idx}:0`} onMouseDown={() => selectCell(idx, 0)} className={`px-4 py-2.5 border-r border-slate-200/75 font-medium text-slate-900 cursor-cell ${cellHighlight(idx, 0)}`}>
                    <button
                      type="button"
                      onClick={() => onDrillDownStore(row.storeName)}
                      className="inline-flex items-center gap-1 text-left text-indigo-600 hover:text-indigo-800 hover:underline font-medium"
                    >
                      <span>{row.storeName}</span>
                      <ArrowUpRight className="w-3 h-3 opacity-70 shrink-0" />
                    </button>
                  </td>
                  <td data-cell={`${idx}:1`} onMouseDown={() => selectCell(idx, 1)} className={`px-4 py-2.5 border-r border-slate-200/75 text-slate-700 cursor-cell ${cellHighlight(idx, 1)}`}>{row.brand}</td>
                  <td data-cell={`${idx}:2`} onMouseDown={() => selectCell(idx, 2)} className={`px-4 py-2.5 border-r border-slate-200/75 text-right font-mono tabular-nums font-semibold text-slate-900 cursor-cell ${cellHighlight(idx, 2)}`}>
                    {row.totalDocs}
                  </td>
                  <td data-cell={`${idx}:3`} onMouseDown={() => selectCell(idx, 3)} className={`px-4 py-2.5 border-r border-slate-200/75 text-right font-mono tabular-nums text-blue-600 cursor-cell ${cellHighlight(idx, 3)}`}>
                    {row.openCount}
                  </td>
                  <td data-cell={`${idx}:4`} onMouseDown={() => selectCell(idx, 4)} className={`px-4 py-2.5 border-r border-slate-200/75 text-right font-mono tabular-nums text-amber-600 cursor-cell ${cellHighlight(idx, 4)}`}>
                    {row.inTransitCount}
                  </td>
                  <td data-cell={`${idx}:5`} onMouseDown={() => selectCell(idx, 5)} className={`px-4 py-2.5 border-r border-slate-200/75 text-right font-mono tabular-nums text-emerald-600 cursor-cell ${cellHighlight(idx, 5)}`}>
                    {row.closedCount}
                  </td>
                  <td data-cell={`${idx}:6`} onMouseDown={() => selectCell(idx, 6)} className={`px-4 py-2.5 border-r border-slate-200/75 text-right font-mono tabular-nums text-rose-600 cursor-cell ${cellHighlight(idx, 6)}`}>
                    {row.cancelledCount}
                  </td>
                  <td data-cell={`${idx}:7`} onMouseDown={() => selectCell(idx, 7)} className={`px-4 py-2.5 border-r border-slate-200/75 text-right font-mono tabular-nums text-slate-700 cursor-cell ${cellHighlight(idx, 7)}`}>
                    {row.totalItrQty}
                  </td>
                  <td data-cell={`${idx}:8`} onMouseDown={() => selectCell(idx, 8)} className={`px-4 py-2.5 border-r border-slate-200/75 text-right font-mono tabular-nums text-slate-700 cursor-cell ${cellHighlight(idx, 8)}`}>
                    {row.totalTOutQty}
                  </td>
                  <td data-cell={`${idx}:9`} onMouseDown={() => selectCell(idx, 9)} className={`px-4 py-2.5 text-right font-mono tabular-nums text-slate-700 cursor-cell ${cellHighlight(idx, 9)}`}>
                    {row.totalTInQty}
                  </td>
                </tr>
              ))
            )}
          </tbody>
          {summaryRows.length > 0 && (
            <tfoot className="sticky bottom-0 z-10">
              <tr className="saas-thead-gradient border-t border-slate-200 font-semibold text-slate-900">
                <td colSpan={2} className="px-4 py-2.5 border-r border-slate-200/70">
                  Total Keseluruhan
                </td>
                <td className="px-4 py-2.5 border-r border-slate-200/70 text-right font-mono tabular-nums">{totals.docs}</td>
                <td className="px-4 py-2.5 border-r border-slate-200/70 text-right font-mono tabular-nums text-blue-600">{totals.open}</td>
                <td className="px-4 py-2.5 border-r border-slate-200/70 text-right font-mono tabular-nums text-amber-600">{totals.tin}</td>
                <td className="px-4 py-2.5 border-r border-slate-200/70 text-right font-mono tabular-nums text-emerald-600">{totals.closed}</td>
                <td className="px-4 py-2.5 border-r border-slate-200/70 text-right font-mono tabular-nums text-rose-600">{totals.cancel}</td>
                <td className="px-4 py-2.5 border-r border-slate-200/70 text-right font-mono tabular-nums">{totals.itrQty}</td>
                <td className="px-4 py-2.5 border-r border-slate-200/70 text-right font-mono tabular-nums">{totals.tOutQty}</td>
                <td className="px-4 py-2.5 text-right font-mono tabular-nums">{totals.tInQty}</td>
              </tr>
            </tfoot>
          )}
        </table>
      </div>
    </div>
  );
}

