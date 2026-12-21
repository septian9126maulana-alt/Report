import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  ArrowUpDown,
  ArrowUpRight,
  Check,
  ChevronLeft,
  ChevronRight,
  Columns3,
  Eraser,
  EyeOff,
  Keyboard,
  Pencil,
  Plus,
  Rows3,
  Trash2,
  Upload,
  X,
} from 'lucide-react';
import type {
  CellCoord,
  ColumnFilterValue,
  ColumnGroupName,
  GenericColumnDef,
  TransferStatus,
} from '../types/transfer';
import {
  computeNextCellPosition,
  formatDecimalQty,
  formatGridSelectionToTsv,
  paginateRecords,
  parseDelimitedText,
} from '../utils/transferLogic';
import { isDuplicateDocColumn } from '../utils/reportAllExcelExport';
import {
  formatGridNumberDisplay,
  persistGridNumberValue,
} from '../utils/templateNumberFormat';
import {
  correctScientificNotation,
  isScientificNotation,
  restoreLongNumberFromContext,
  tsvFromExcelHtml,
} from '../utils/excelNumberText';
import { useManualEdit } from '../contexts/ManualEditContext';
import { ColumnFilterButton } from './ColumnFilterButton';

export interface SpreadsheetGridProps<T extends { id: string } & Record<string, unknown>> {
  title: string;
  allRows: T[];
  filteredRows: T[];
  columns: GenericColumnDef<T>[];
  columnFilters: Partial<Record<keyof T & string, ColumnFilterValue>>;
  sortBy: (keyof T & string) | 'rowNo' | null;
  sortDir: 'asc' | 'desc';
  onColumnFilterChange: (colKey: keyof T & string, val: ColumnFilterValue | undefined) => void;
  onResetColumnFilters?: () => void;
  onSortChange: (colKey: (keyof T & string) | 'rowNo') => void;
  onUpdateCell: (rowId: string, colKey: keyof T & string, value: string) => Promise<void>;
  onBulkUpdateCells: (
    updates: Array<{ rowId: string; colKey: keyof T & string; value: string }>
  ) => Promise<void>;
  onAppendRowsFromPaste?: (cellMaps: Array<Record<string, string>>) => Promise<void>;
  onBulkDeleteRows: (ids: string[]) => Promise<void>;
  onOpenImport: () => void;
  onRestoreDemo: () => Promise<void>;
  onNotify?: (msg: string) => void;
  emptyTitle?: string;
  emptyDescription?: string;
  hideEmptyActions?: boolean;
  showQueryStructureToggle?: boolean;
  onClickDocLink?: (row: T) => void;
  docLinkColKey?: keyof T & string;
  extraColumnHeader?: string;
  renderExtraCell?: (row: T) => React.ReactNode;
  rowLabelKey?: keyof T & string;
}

type GridDensity = 'comfortable' | 'compact';

const DENSITY_STORAGE_KEY = 'itr_grid_density';

function readInitialDensity(): GridDensity {
  if (typeof window === 'undefined') return 'comfortable';
  try {
    const saved = window.localStorage.getItem(DENSITY_STORAGE_KEY);
    return saved === 'compact' ? 'compact' : 'comfortable';
  } catch {
    return 'comfortable';
  }
}

const GROUP_STYLES: Record<ColumnGroupName, string> = {
  'SUMBER TEMPLATE': 'text-neutral-700 bg-neutral-100/90',
  'PREPARATION & TRACKING': 'text-slate-600 bg-slate-50/90',
  'DELIVERY & LOGISTICS': 'text-teal-700 bg-teal-50/50',
  'INVENTORY & TRANSFER': 'text-indigo-700 bg-indigo-50/50',
  'SJ KELUAR (TOUT)': 'text-amber-700 bg-amber-50/50',
  'SJ MASUK (TIN)': 'text-emerald-700 bg-emerald-50/50',
  'STATUS & REMARKS': 'text-slate-600 bg-slate-50/90',
  'INVENTORY TRANSFER REQUEST (ITR)': 'text-indigo-700 bg-indigo-50/50',
  'TRANSFER OUT (TOUT)': 'text-amber-700 bg-amber-50/50',
  'TRANSFER IN (TIN)': 'text-emerald-700 bg-emerald-50/50',
  REMARKS: 'text-slate-600 bg-slate-50/90',
  'PO GPS': 'text-blue-700 bg-blue-50/50',
  'SO YUNA': 'text-indigo-700 bg-indigo-50/50',
  'DO YUNA': 'text-amber-700 bg-amber-50/50',
  'GRPO GPS': 'text-emerald-700 bg-emerald-50/50',
  'TO & TI': 'text-slate-600 bg-slate-50/90',
  'TO & TI RETUR': 'text-rose-700 bg-rose-50/50',
  'CUSTOMER & BRAND': 'text-slate-700 bg-slate-50/90',
  'SALES ORDER (SO)': 'text-indigo-700 bg-indigo-50/50',
  'DELIVERY ORDER (DO)': 'text-emerald-700 bg-emerald-50/50',
  'LIST OF SO / ITR': 'text-indigo-700 bg-indigo-50/50',
  'MASTER WAREHOUSE (STORE NAME)': 'text-slate-600 bg-slate-50/90',
  'TABEL KUSTOM': 'text-blue-700 bg-blue-50/60',
};

const GROUP_SHORT_LABELS: Record<ColumnGroupName, string> = {
  'SUMBER TEMPLATE': 'Sumber',
  'PREPARATION & TRACKING': 'Persiapan',
  'DELIVERY & LOGISTICS': 'Delivery',
  'INVENTORY & TRANSFER': 'Transfer',
  'SJ KELUAR (TOUT)': 'SJ Keluar',
  'SJ MASUK (TIN)': 'SJ Masuk',
  'STATUS & REMARKS': 'Status',
  'INVENTORY TRANSFER REQUEST (ITR)': 'ITR',
  'TRANSFER OUT (TOUT)': 'TOut',
  'TRANSFER IN (TIN)': 'TIn',
  REMARKS: 'Remarks',
  'PO GPS': 'PO',
  'SO YUNA': 'SO',
  'DO YUNA': 'DO',
  'GRPO GPS': 'GRPO',
  'TO & TI': 'TO/TI',
  'TO & TI RETUR': 'Retur',
  'CUSTOMER & BRAND': 'Customer',
  'SALES ORDER (SO)': 'Sales Order',
  'DELIVERY ORDER (DO)': 'Delivery',
  'LIST OF SO / ITR': 'List SO/ITR',
  'MASTER WAREHOUSE (STORE NAME)': 'Master Store',
  'TABEL KUSTOM': 'Tabel Kustom',
};

const STATUS_COLORS: Record<TransferStatus, string> = {
  Open: 'text-blue-600 font-semibold',
  TIn: 'text-amber-600 font-semibold',
  Closed: 'text-emerald-600 font-semibold',
  'Cancel Y': 'text-rose-600 font-semibold',
  '': 'text-slate-400',
};

interface ColumnRenderMeta<T> {
  col: GenericColumnDef<T>;
  isNumCol: boolean;
  isMonoCol: boolean;
  baseCellClass: string;
}

type EditorNavKey = 'ArrowDown' | 'ArrowUp' | 'ArrowRight' | 'ArrowLeft' | 'Tab' | 'ShiftTab' | null;

interface InlineCellEditorProps {
  colType?: string;
  initialValue: string;
  editMode: 'caret' | 'replace';
  onCommit: (nextValue: string, applyToBlock: boolean, navKey?: EditorNavKey) => void;
  onCancel: () => void;
}

// Isolated inline editor so keystrokes ONLY re-render this single input, never the table
const InlineCellEditor = React.memo(function InlineCellEditor({
  colType,
  initialValue,
  editMode,
  onCommit,
  onCancel,
}: InlineCellEditorProps) {
  const [val, setVal] = useState(initialValue);
  const committedRef = useRef(false);
  const inputRef = useRef<HTMLInputElement>(null);

  useEffect(() => {
    const el = inputRef.current;
    if (!el) return;
    el.focus();
    const len = el.value.length;
    el.setSelectionRange(len, len);
  }, []);

  const commitOnce = (applyToBlock: boolean, navKey?: EditorNavKey) => {
    if (committedRef.current) return;
    committedRef.current = true;
    onCommit(val, applyToBlock, navKey);
  };

  if (colType === 'status') {
    return (
      <select
        autoFocus
        value={val}
        onChange={(e) => setVal(e.target.value)}
        onBlur={() => commitOnce(false, undefined)}
        onKeyDown={(e) => {
          if (e.key === 'Enter') {
            e.preventDefault();
            e.stopPropagation();
            const isBlock = e.ctrlKey || e.metaKey;
            commitOnce(isBlock, isBlock ? null : e.shiftKey ? 'ArrowUp' : 'ArrowDown');
          } else if (e.key === 'Tab') {
            e.preventDefault();
            e.stopPropagation();
            commitOnce(false, e.shiftKey ? 'ShiftTab' : 'Tab');
          } else if (e.key === 'ArrowRight') {
            e.preventDefault();
            e.stopPropagation();
            commitOnce(false, 'ArrowRight');
          } else if (e.key === 'ArrowLeft') {
            e.preventDefault();
            e.stopPropagation();
            commitOnce(false, 'ArrowLeft');
          } else if (e.key === 'Escape') {
            e.preventDefault();
            e.stopPropagation();
            committedRef.current = true;
            onCancel();
          }
        }}
        className="w-full px-2 py-1 border border-indigo-500 rounded-md bg-white ring-2 ring-indigo-500/20 text-xs text-slate-900 focus:outline-none"
      >
        <option value="">(Kosong)</option>
        <option value="Open">Open</option>
        <option value="TIn">TIn</option>
        <option value="Closed">Closed</option>
        <option value="Cancel Y">Cancel Y</option>
      </select>
    );
  }

  return (
    <input
      ref={inputRef}
      type="text"
      value={val}
      onChange={(e) => setVal(e.target.value)}
      onBlur={() => commitOnce(false, undefined)}
      onKeyDown={(e) => {
        if (e.key === 'Enter') {
          e.preventDefault();
          e.stopPropagation();
          const isBlock = e.ctrlKey || e.metaKey;
          commitOnce(isBlock, isBlock ? null : e.shiftKey ? 'ArrowUp' : 'ArrowDown');
        } else if (e.key === 'Tab') {
          e.preventDefault();
          e.stopPropagation();
          commitOnce(false, e.shiftKey ? 'ShiftTab' : 'Tab');
        } else if (e.key === 'ArrowDown') {
          e.preventDefault();
          e.stopPropagation();
          commitOnce(false, 'ArrowDown');
        } else if (e.key === 'ArrowUp') {
          e.preventDefault();
          e.stopPropagation();
          commitOnce(false, 'ArrowUp');
        } else if (
          (e.key === 'ArrowRight' || e.key === 'ArrowLeft') &&
          (editMode === 'replace' || val.length === 0)
        ) {
          e.preventDefault();
          e.stopPropagation();
          commitOnce(false, e.key);
        } else if (e.key === 'Escape') {
          e.preventDefault();
          e.stopPropagation();
          committedRef.current = true;
          onCancel();
        }
      }}
      className="w-full px-2 py-1 border border-indigo-500 rounded-md bg-white ring-2 ring-indigo-500/20 text-xs text-slate-900 focus:outline-none"
    />
  );
});

const ROW_HEIGHT_COMFORTABLE = 40;
const ROW_HEIGHT_COMPACT = 34;
const VIRTUAL_OVERSCAN = 8;
const VIRTUAL_THRESHOLD = 40;
const COL_VIRTUAL_THRESHOLD = 24;
const COL_OVERSCAN = 3;
const DEFAULT_COL_WIDTH = 140;
const STICKY_COL_WIDTH = 96;

function buildColumnOffsets(columns: Array<{ width: number }>): number[] {
  const offsets = new Array<number>(columns.length + 1);
  offsets[0] = 0;
  for (let i = 0; i < columns.length; i += 1) {
    offsets[i + 1] = offsets[i] + (columns[i].width || DEFAULT_COL_WIDTH);
  }
  return offsets;
}

function findColumnWindow(
  offsets: number[],
  scrollLeft: number,
  viewWidth: number,
  stickyWidth: number
): { start: number; end: number } {
  const count = Math.max(0, offsets.length - 1);
  if (count === 0) return { start: 0, end: 0 };
  const viewStart = Math.max(0, scrollLeft);
  const viewEnd = scrollLeft + Math.max(DEFAULT_COL_WIDTH, viewWidth - stickyWidth);
  let start = 0;
  while (start < count && offsets[start + 1] <= viewStart) start += 1;
  let end = start;
  while (end < count && offsets[end] < viewEnd) end += 1;
  return {
    start: Math.max(0, start - COL_OVERSCAN),
    end: Math.min(count, Math.max(end, start + 1) + COL_OVERSCAN),
  };
}

interface GridRowProps<T extends { id: string } & Record<string, unknown>> {
  rec: T;
  title: string;
  rowIdx: number;
  displayRowNo: number;
  rowChecked: boolean;
  rowHeightClass: string;
  stickyCellPad: string;
  colMetas: ColumnRenderMeta<T>[];
  colStart: number;
  leftPad: number;
  rightPad: number;
  duplicateValuesByCol: Map<string, Set<string>>;
  selMinCol: number;
  selMaxCol: number;
  focusColIdx: number;
  editColKey: string | null;
  editInitialValue?: string;
  editMode: 'caret' | 'replace';
  docLinkColKey?: string;
  onClickDocLink?: (row: T) => void;
  extraColumnHeader?: string;
  renderExtraCell?: (row: T) => React.ReactNode;
  onToggleRow: (id: string) => void;
  onCommitEdit: (
    rowId: string,
    colKey: string,
    nextValue: string,
    applyToBlock: boolean,
    navKey?: EditorNavKey
  ) => void;
  onCancelEdit: () => void;
}

function GridRowInner<T extends { id: string } & Record<string, unknown>>({
  rec,
  title,
  rowIdx,
  displayRowNo,
  rowChecked,
  rowHeightClass,
  stickyCellPad,
  colMetas,
  colStart,
  leftPad,
  rightPad,
  duplicateValuesByCol,
  selMinCol,
  selMaxCol,
  focusColIdx,
  editColKey,
  editInitialValue,
  editMode,
  docLinkColKey,
  onClickDocLink,
  extraColumnHeader,
  renderExtraCell,
  onToggleRow,
  onCommitEdit,
  onCancelEdit,
}: GridRowProps<T>) {
  const isOddRow = rowIdx % 2 === 0;
  return (
    <tr
      data-row-id={rec.id}
      className={`group ${rowHeightClass} ${
        rowChecked ? 'saas-row-checked' : isOddRow ? 'saas-row-odd' : 'saas-row-even'
      }`}
    >
      <td
        className={`sticky left-0 z-10 ${
          rowChecked ? 'bg-indigo-100' : 'bg-white group-hover:bg-slate-50'
        } ${stickyCellPad} border-r border-slate-200/75 text-center`}
      >
        <input
          type="checkbox"
          checked={rowChecked}
          onChange={() => onToggleRow(rec.id)}
          aria-label={`Pilih baris ${displayRowNo}`}
          className="rounded border-slate-300 text-indigo-600 focus:ring-indigo-500 cursor-pointer"
        />
      </td>
      <td
        className={`sticky left-10 z-10 ${
          rowChecked ? 'bg-indigo-100' : 'bg-white group-hover:bg-slate-50'
        } ${stickyCellPad} border-r border-slate-200/90 text-right font-mono tabular-nums text-[12px] text-slate-500`}
      >
        {displayRowNo}
      </td>

      {leftPad > 0 && (
        <td aria-hidden="true" style={{ width: leftPad, minWidth: leftPad, padding: 0, border: 0 }} />
      )}
      {colMetas.map((meta, localIdx) => {
        const colIdx = colStart + localIdx;
        const col = meta.col;
        const isCellSelected = colIdx >= selMinCol && colIdx <= selMaxCol;
        const isFocused = colIdx === focusColIdx;
        const isEditing = editColKey === col.key;
        const rawValue = rec[col.key];

        let displayVal = '';
        if (col.type === 'decimal') {
          const num = Number(rawValue ?? 0);
          displayVal = num === 0 ? '' : formatDecimalQty(num);
        } else if (col.type === 'number') {
          displayVal = Number(rawValue) === 0 ? '' : String(rawValue ?? '');
        } else {
          displayVal = rawValue == null ? '' : String(rawValue);
          if (isScientificNotation(displayVal)) {
            displayVal = correctScientificNotation(
              displayVal,
              Object.values(rec).filter((value): value is string => typeof value === 'string')
            );
          }
          displayVal = formatGridNumberDisplay(displayVal, col.label, title);
        }

        const isDocLink = Boolean(onClickDocLink && docLinkColKey === col.key && displayVal);
        const dupSet = duplicateValuesByCol.get(col.key);
        const isDuplicateCell = Boolean(
          dupSet && displayVal && dupSet.has(displayVal.trim().toUpperCase())
        );

        return (
          <td
            key={col.key}
            data-cell={`${rowIdx}:${colIdx}`}
            data-col-key={col.key}
            data-active-cell={isFocused ? 'true' : undefined}
            data-duplicate={isDuplicateCell ? 'true' : undefined}
            className={`${meta.baseCellClass} ${
              isFocused
                ? isDuplicateCell
                  ? 'bg-[#FFC7CE] ring-2 ring-inset ring-indigo-500 relative z-[1]'
                  : 'bg-indigo-50/70 ring-2 ring-inset ring-indigo-500 relative z-[1]'
                : isCellSelected
                  ? isDuplicateCell
                    ? 'bg-[#FFC7CE]/90 ring-1 ring-inset ring-indigo-300'
                    : 'bg-indigo-50/35 ring-1 ring-inset ring-indigo-300'
                  : isDuplicateCell
                    ? 'bg-[#FFC7CE] group-hover:bg-[#FBB6BF]'
                    : ''
            }`}
          >
            {isEditing ? (
              <InlineCellEditor
                colType={col.type}
                initialValue={editInitialValue !== undefined ? editInitialValue : displayVal}
                editMode={editMode}
                onCommit={(nextVal, applyBlock, navKey) =>
                  onCommitEdit(rec.id, col.key, nextVal, applyBlock, navKey)
                }
                onCancel={onCancelEdit}
              />
            ) : isDocLink ? (
              <button
                type="button"
                onClick={(e) => {
                  e.stopPropagation();
                  onClickDocLink?.(rec);
                }}
                title={isDuplicateCell ? `${displayVal} (Duplicate Value)` : displayVal}
                className={`inline-flex items-center gap-1 font-mono font-semibold hover:underline text-left ${
                  isDuplicateCell
                    ? 'text-[#9C0006] hover:text-[#7A0005]'
                    : 'text-indigo-600 hover:text-indigo-800'
                }`}
              >
                <span>{displayVal}</span>
                <ArrowUpRight className="w-3 h-3 opacity-70 shrink-0" />
              </button>
            ) : col.type === 'status' ? (
              <span className={STATUS_COLORS[displayVal as TransferStatus] ?? 'text-slate-700'}>
                {displayVal}
              </span>
            ) : (
              <span
                className={`truncate block max-w-[320px] ${
                  isDuplicateCell ? 'text-[#9C0006] font-semibold' : 'text-slate-700'
                }`}
                title={isDuplicateCell ? `${displayVal} (Duplicate Value)` : displayVal || undefined}
              >
                {displayVal}
              </span>
            )}
          </td>
        );
      })}

      {rightPad > 0 && (
        <td aria-hidden="true" style={{ width: rightPad, minWidth: rightPad, padding: 0, border: 0 }} />
      )}
      {extraColumnHeader && (
        <td className={`${stickyCellPad} whitespace-nowrap text-left`}>{renderExtraCell?.(rec)}</td>
      )}
    </tr>
  );
}

const MemoGridRow = React.memo(GridRowInner) as typeof GridRowInner;

interface GridTableHeaderProps<T extends { id: string } & Record<string, unknown>> {
  theadRef: React.RefObject<HTMLTableSectionElement | null>;
  title: string;
  groupSpans: Array<{ group: ColumnGroupName; span: number; firstColKey: string }>;
  visibleColumns: GenericColumnDef<T>[];
  leftPad: number;
  rightPad: number;
  allRows: T[];
  columnFilters: Partial<Record<keyof T & string, ColumnFilterValue>>;
  sortBy: (keyof T & string) | 'rowNo' | null;
  sortDir: 'asc' | 'desc';
  allFilteredSelected: boolean;
  toggleSelectAllFiltered: () => void;
  onSortChange: (colKey: (keyof T & string) | 'rowNo') => void;
  onColumnFilterChange: (colKey: keyof T & string, val: ColumnFilterValue | undefined) => void;
  manualEditMode: boolean;
  editingHeaderColKey: string | null;
  headerDraft: string;
  setHeaderDraft: (v: string) => void;
  setEditingHeaderColKey: (v: string | null) => void;
  commitHeaderRename: (colKey: string) => void;
  getColumnLabel: (tableKey: string, colKey: string, fallback: string) => string;
  toggleHideColumn: (tableKey: string, colKey: string) => void;
  onNotify?: (msg: string) => void;
  extraColumnHeader?: string;
}

function GridTableHeaderInner<T extends { id: string } & Record<string, unknown>>({
  theadRef,
  title,
  groupSpans,
  visibleColumns,
  leftPad,
  rightPad,
  allRows,
  columnFilters,
  sortBy,
  sortDir,
  allFilteredSelected,
  toggleSelectAllFiltered,
  onSortChange,
  onColumnFilterChange,
  manualEditMode,
  editingHeaderColKey,
  headerDraft,
  setHeaderDraft,
  setEditingHeaderColKey,
  commitHeaderRename,
  getColumnLabel,
  toggleHideColumn,
  onNotify,
  extraColumnHeader,
}: GridTableHeaderProps<T>) {
  return (
    <thead ref={theadRef} className="sticky top-0 z-20 bg-slate-50">
      {/* Group Headers */}
      <tr className="border-b border-slate-200/80">
        <th
          colSpan={2}
          className="sticky left-0 z-30 bg-slate-50 px-3 py-1.5 text-center text-[11.5px] font-semibold tracking-wide text-slate-500 border-r border-slate-200/80"
        >
          NO
        </th>
        {leftPad > 0 && (
          <th aria-hidden="true" style={{ width: leftPad, minWidth: leftPad, padding: 0, border: 0 }} />
        )}
        {groupSpans.map((gs, idx) => (
          <th
            key={`${gs.group}-${idx}`}
            data-group-header={gs.group}
            colSpan={gs.span}
            className={`px-3 py-1.5 text-left text-[11.5px] font-semibold tracking-wide border-r border-slate-200/80 ${GROUP_STYLES[gs.group]}`}
          >
            {gs.group}
          </th>
        ))}
        {rightPad > 0 && (
          <th aria-hidden="true" style={{ width: rightPad, minWidth: rightPad, padding: 0, border: 0 }} />
        )}
        {extraColumnHeader && (
          <th className="px-3 py-1.5 text-left text-[11.5px] font-semibold tracking-wide bg-slate-50 text-slate-500">
            LINK
          </th>
        )}
      </tr>

      {/* Column Headers with Sort + Excel Multi-Select Filter */}
      <tr className="border-b border-slate-200/95 saas-thead-gradient">
        <th className="sticky left-0 z-30 saas-thead-gradient w-10 px-2.5 py-2.5 border-r border-slate-200/80 text-center">
          <input
            type="checkbox"
            checked={allFilteredSelected}
            onChange={toggleSelectAllFiltered}
            aria-label="Pilih semua baris"
            className="rounded border-slate-300 text-indigo-600 focus:ring-indigo-500 cursor-pointer"
          />
        </th>
        <th className="sticky left-10 z-30 saas-thead-gradient w-14 px-2.5 py-2.5 border-r border-slate-200/90 text-right">
          <button
            type="button"
            onClick={() => onSortChange('rowNo')}
            className="inline-flex items-center gap-1 text-slate-500 hover:text-slate-900 font-semibold ml-auto"
            aria-label="Urutkan berdasarkan nomor baris"
          >
            <span>#</span>
            <span className="text-[11.5px] text-slate-500">
              {sortBy === 'rowNo' && sortDir === 'desc' ? '↓' : '↑'}
            </span>
          </button>
        </th>

        {leftPad > 0 && (
          <th aria-hidden="true" style={{ width: leftPad, minWidth: leftPad, padding: 0, border: 0 }} />
        )}
        {visibleColumns.map((col) => {
          const isSorted = sortBy === col.key;
          const isNumeric = col.type === 'number' || col.type === 'decimal';
          const displayLabel = getColumnLabel(title, col.key, col.label);
          const isEditingThisHeader = manualEditMode && editingHeaderColKey === col.key;
          const headerBgClass = manualEditMode
            ? 'bg-amber-50/40 text-slate-700'
            : col.headerHighlight === 'yellow'
              ? 'bg-amber-100/85 text-amber-950'
              : col.headerHighlight === 'blue'
                ? 'bg-sky-100/85 text-sky-950'
                : 'saas-thead-gradient text-slate-700';
          return (
            <th
              key={col.key}
              data-col-header={col.key}
              data-header-highlight={col.headerHighlight ?? undefined}
              style={{ minWidth: col.width, width: col.width }}
              className={`relative px-3 py-2.5 text-left font-semibold border-r border-slate-200/80 whitespace-nowrap ${headerBgClass}`}
            >
              <div
                className={`flex items-center justify-between gap-1.5 ${
                  isNumeric ? 'justify-end' : ''
                }`}
              >
                {isEditingThisHeader ? (
                  <input
                    type="text"
                    data-edit-col-input={col.key}
                    value={headerDraft}
                    autoFocus
                    onChange={(e) => setHeaderDraft(e.target.value)}
                    onBlur={() => commitHeaderRename(col.key)}
                    onKeyDown={(e) => {
                      e.stopPropagation();
                      if (e.key === 'Enter') {
                        e.preventDefault();
                        commitHeaderRename(col.key);
                      } else if (e.key === 'Escape') {
                        e.preventDefault();
                        setEditingHeaderColKey(null);
                      }
                    }}
                    className="h-6 min-w-[90px] w-full rounded border border-amber-400 bg-white px-1.5 text-[12px] font-semibold text-slate-900 focus:outline-none focus:ring-2 focus:ring-amber-300/60"
                  />
                ) : manualEditMode ? (
                  <button
                    type="button"
                    data-edit-col-btn={col.key}
                    onClick={(e) => {
                      e.stopPropagation();
                      setHeaderDraft(displayLabel);
                      setEditingHeaderColKey(col.key);
                    }}
                    title="Klik untuk ubah nama kolom ini secara manual"
                    className="inline-flex items-center gap-1 rounded px-1 py-0.5 -mx-1 border border-dashed border-amber-400/90 bg-white/80 text-slate-900 hover:bg-amber-100/70 truncate"
                  >
                    <Pencil className="w-2.5 h-2.5 text-amber-600 shrink-0" />
                    <span className="truncate">{displayLabel || 'Kolom'}</span>
                  </button>
                ) : (
                  <button
                    type="button"
                    onClick={() => onSortChange(col.key)}
                    aria-label={
                      displayLabel ? `Urutkan ${displayLabel}` : 'Urutkan kolom tambahan'
                    }
                    className="hover:text-slate-950 truncate inline-flex items-center gap-1"
                  >
                    <span>{displayLabel || '\u00A0'}</span>
                    <ArrowUpDown
                      className={`w-3 h-3 shrink-0 ${
                        isSorted ? 'text-indigo-600' : 'text-slate-400'
                      }`}
                    />
                  </button>
                )}

                {manualEditMode ? (
                  visibleColumns.length > 1 && (
                    <button
                      type="button"
                      onClick={(e) => {
                        e.stopPropagation();
                        toggleHideColumn(title, col.key);
                        onNotify?.(`Kolom "${displayLabel}" disembunyikan. Bisa dikembalikan lewat tombol Kolom.`);
                      }}
                      title={`Sembunyikan kolom ${displayLabel}`}
                      className="p-0.5 rounded text-slate-400 hover:text-rose-600 hover:bg-rose-50 shrink-0"
                    >
                      <EyeOff className="w-3 h-3" />
                    </button>
                  )
                ) : (
                  <ColumnFilterButton
                    colKey={col.key}
                    colLabel={displayLabel || 'Kolom Tambahan'}
                    colType={col.type}
                    rows={allRows}
                    value={columnFilters[col.key]}
                    onChange={onColumnFilterChange}
                  />
                )}
              </div>
            </th>
          );
        })}

        {rightPad > 0 && (
          <th aria-hidden="true" style={{ width: rightPad, minWidth: rightPad, padding: 0, border: 0 }} />
        )}
        {extraColumnHeader && (
          <th className="px-3 py-2.5 text-left font-semibold text-slate-700 whitespace-nowrap saas-thead-gradient">
            {extraColumnHeader}
          </th>
        )}
      </tr>
    </thead>
  );
}

const MemoGridTableHeader = React.memo(GridTableHeaderInner) as typeof GridTableHeaderInner;

export function SpreadsheetGrid<T extends { id: string } & Record<string, unknown>>({
  title,
  allRows,
  filteredRows,
  columns,
  columnFilters,
  sortBy,
  sortDir,
  onColumnFilterChange,
  onResetColumnFilters,
  onSortChange,
  onUpdateCell,
  onBulkUpdateCells,
  onAppendRowsFromPaste,
  onBulkDeleteRows,
  onOpenImport,
  onRestoreDemo,
  onNotify,
  emptyTitle = 'Tabel saat ini kosong.',
  emptyDescription = 'Tambahkan baris baru, tempel langsung dari Excel menggunakan Import / Paste, atau muat ulang data contoh.',
  hideEmptyActions = false,
  showQueryStructureToggle = false,
  onClickDocLink,
  docLinkColKey,
  extraColumnHeader,
  renderExtraCell,
  rowLabelKey,
}: SpreadsheetGridProps<T>) {
  const [showColumnManager, setShowColumnManager] = useState(false);
  const [showShortcuts, setShowShortcuts] = useState(false);
  const [density, setDensity] = useState<GridDensity>(readInitialDensity);
  const [hiddenGroups, setHiddenGroups] = useState<Set<ColumnGroupName>>(new Set());
  const [selectedRowIds, setSelectedRowIds] = useState<Set<string>>(new Set());
  const [confirmDeleteOpen, setConfirmDeleteOpen] = useState(false);

  const [pageSize, setPageSize] = useState<number>(100);
  const [page, setPage] = useState<number>(1);

  const [anchorCell, setAnchorCell] = useState<CellCoord<keyof T & string> | null>(null);
  const [focusCell, setFocusCell] = useState<CellCoord<keyof T & string> | null>(null);
  const [emptyAnchorColKey, setEmptyAnchorColKey] = useState<(keyof T & string) | null>(null);
  const isDraggingRef = useRef(false);
  const [bulkValue, setBulkValue] = useState('');
  const [bulkBusy, setBulkBusy] = useState(false);

  const [editingCell, setEditingCell] = useState<{
    rowId: string;
    colKey: keyof T & string;
    initialValue?: string;
    editMode: 'caret' | 'replace';
  } | null>(null);

  const gridRootRef = useRef<HTMLDivElement>(null);
  const scrollContainerRef = useRef<HTMLDivElement>(null);
  const theadRef = useRef<HTMLTableSectionElement>(null);
  const shortcutsRef = useRef<HTMLDivElement>(null);
  const skipAutoSelectOnFocusRef = useRef(false);

  useEffect(() => {
    setPage(1);
  }, [filteredRows.length, pageSize]);

  useEffect(() => {
    if (!showShortcuts) return;
    const onOutside = (e: MouseEvent) => {
      if (shortcutsRef.current && !shortcutsRef.current.contains(e.target as Node)) {
        setShowShortcuts(false);
      }
    };
    document.addEventListener('mousedown', onOutside);
    return () => document.removeEventListener('mousedown', onOutside);
  }, [showShortcuts]);

  const handleDensityChange = useCallback((next: GridDensity) => {
    setDensity(next);
    try {
      window.localStorage.setItem(DENSITY_STORAGE_KEY, next);
    } catch {
      // Ignore storage errors
    }
  }, []);

  const pagination = useMemo(
    () => paginateRecords(filteredRows, page, pageSize),
    [filteredRows, page, pageSize]
  );

  const visibleRows = pagination.slice;

  const {
    editMode: manualEditMode,
    getColumnLabel,
    renameColumnHeader,
    getHiddenColumns,
    toggleHideColumn,
    restoreAllHiddenColumns,
    registerDraftFlusher,
    markDirty,
  } = useManualEdit();

  const [editingHeaderColKey, setEditingHeaderColKey] = useState<string | null>(null);
  const [headerDraft, setHeaderDraft] = useState('');
  const [addingRow, setAddingRow] = useState(false);

  const hiddenColKeys = getHiddenColumns(title);
  const hiddenColSet = useMemo(() => new Set(hiddenColKeys), [hiddenColKeys]);

  const visibleColumns = useMemo(() => {
    const groupVisible = columns.filter((c) => !hiddenGroups.has(c.group));
    const filtered = groupVisible.filter((c) => !hiddenColSet.has(c.key));
    return filtered.length > 0 ? filtered : groupVisible;
  }, [columns, hiddenGroups, hiddenColSet]);

  const colOffsets = useMemo(() => buildColumnOffsets(visibleColumns), [visibleColumns]);
  const colOffsetsRef = useRef(colOffsets);
  colOffsetsRef.current = colOffsets;
  const [colWindow, setColWindow] = useState<{ start: number; end: number }>({
    start: 0,
    end: COL_VIRTUAL_THRESHOLD,
  });
  const visibleColCountRef = useRef(visibleColumns.length);
  visibleColCountRef.current = visibleColumns.length;

  const updateColWindow = useCallback(() => {
    const total = visibleColCountRef.current;
    if (total <= COL_VIRTUAL_THRESHOLD) {
      setColWindow((prev) => (prev.start === 0 && prev.end === total ? prev : { start: 0, end: total }));
      return;
    }
    const el = scrollContainerRef.current;
    const next = findColumnWindow(
      colOffsetsRef.current,
      el?.scrollLeft || 0,
      el?.clientWidth || 1200,
      STICKY_COL_WIDTH
    );
    setColWindow((prev) => (prev.start === next.start && prev.end === next.end ? prev : next));
  }, []);

  const renderedColumns = useMemo(() => {
    if (visibleColumns.length <= COL_VIRTUAL_THRESHOLD) return visibleColumns;
    const start = Math.min(colWindow.start, visibleColumns.length);
    const end = Math.min(Math.max(colWindow.end, start), visibleColumns.length);
    return visibleColumns.slice(start, end);
  }, [visibleColumns, colWindow]);
  const renderedColStart =
    visibleColumns.length <= COL_VIRTUAL_THRESHOLD ? 0 : Math.min(colWindow.start, visibleColumns.length);
  const colLeftPad =
    visibleColumns.length <= COL_VIRTUAL_THRESHOLD ? 0 : colOffsets[renderedColStart] || 0;
  const renderedColEnd = renderedColStart + renderedColumns.length;
  const colRightPad =
    visibleColumns.length <= COL_VIRTUAL_THRESHOLD
      ? 0
      : Math.max(0, (colOffsets[visibleColumns.length] || 0) - (colOffsets[renderedColEnd] || 0));
  const showTrailingExtra = !extraColumnHeader
    ? false
    : visibleColumns.length <= COL_VIRTUAL_THRESHOLD || renderedColEnd >= visibleColumns.length;

  const duplicateValuesByCol = useMemo(() => {
    const map = new Map<string, Set<string>>();
    const targetCols = visibleColumns.filter((c) => isDuplicateDocColumn(c));
    if (targetCols.length === 0 || allRows.length <= 1) return map;
    for (let c = 0; c < targetCols.length; c += 1) {
      const colKey = targetCols[c].key;
      const seen = new Set<string>();
      const dups = new Set<string>();
      for (let i = 0; i < allRows.length; i += 1) {
        const raw = allRows[i][colKey];
        if (raw == null || raw === '') continue;
        const shown = formatGridNumberDisplay(String(raw), targetCols[c].label, title);
        const norm = shown.trim().toUpperCase();
        if (!norm) continue;
        if (seen.has(norm)) {
          dups.add(norm);
        } else {
          seen.add(norm);
        }
      }
      if (dups.size > 0) {
        map.set(colKey, dups);
      }
    }
    return map;
  }, [allRows, visibleColumns, title]);

  const handleAddBlankRow = useCallback(async () => {
    if (!onAppendRowsFromPaste || addingRow) return;
    setAddingRow(true);
    try {
      await onAppendRowsFromPaste([{}]);
      onNotify?.('1 baris kosong ditambahkan — klik sel untuk mulai mengetik.');
    } catch {
      onNotify?.('Gagal menambahkan baris baru.');
    } finally {
      setAddingRow(false);
    }
  }, [onAppendRowsFromPaste, addingRow, onNotify]);

  const commitHeaderRename = useCallback(
    (colKey: string) => {
      renameColumnHeader(title, colKey, headerDraft);
      setEditingHeaderColKey(null);
    },
    [renameColumnHeader, title, headerDraft]
  );

  // Flush an active header rename input when the user clicks "Simpan Perubahan" or presses Ctrl+S
  useEffect(() => {
    if (!manualEditMode || !editingHeaderColKey) return;
    return registerDraftFlusher(() => {
      renameColumnHeader(title, editingHeaderColKey, headerDraft);
      setEditingHeaderColKey(null);
    });
  }, [manualEditMode, editingHeaderColKey, headerDraft, title, renameColumnHeader, registerDraftFlusher]);

  const handleHeaderDraftChange = useCallback(
    (val: string) => {
      setHeaderDraft(val);
      markDirty();
    },
    [markDirty]
  );

  const rowHeight = density === 'comfortable' ? ROW_HEIGHT_COMFORTABLE : ROW_HEIGHT_COMPACT;
  const rowHeightClass = density === 'comfortable' ? 'h-[40px]' : 'h-[34px]';
  const stickyCellPad = density === 'comfortable' ? 'px-3 py-1.5' : 'px-2.5 py-1';

  // Vertical row virtualization window inside scrollContainerRef (keeps DOM small on 100-500 row pages)
  const [virtWindow, setVirtWindow] = useState<{ start: number; end: number }>({
    start: 0,
    end: 36,
  });
  const scrollRafRef = useRef<number | null>(null);
  const rowHeightRef = useRef(rowHeight);
  rowHeightRef.current = rowHeight;
  const visibleRowsLenRef = useRef(visibleRows.length);
  visibleRowsLenRef.current = visibleRows.length;

  const updateVirtWindow = useCallback(() => {
    const el = scrollContainerRef.current;
    const total = visibleRowsLenRef.current;
    if (total <= VIRTUAL_THRESHOLD) {
      setVirtWindow((prev) => (prev.start === 0 && prev.end === total ? prev : { start: 0, end: total }));
      return;
    }
    const rh = rowHeightRef.current;
    const viewH = el?.clientHeight || 620;
    const scrollTop = el?.scrollTop || 0;
    const headerH = theadRef.current?.offsetHeight || 66;
    const effectiveScroll = Math.max(0, scrollTop - headerH);
    const start = Math.max(0, Math.floor(effectiveScroll / rh) - VIRTUAL_OVERSCAN);
    const visibleCount = Math.ceil(viewH / rh) + VIRTUAL_OVERSCAN * 2;
    const end = Math.min(total, start + visibleCount);
    setVirtWindow((prev) => (prev.start === start && prev.end === end ? prev : { start, end }));
  }, []);

  const handleScrollContainerScroll = useCallback(() => {
    const needsRowVirt = visibleRowsLenRef.current > VIRTUAL_THRESHOLD;
    const needsColVirt = visibleColCountRef.current > COL_VIRTUAL_THRESHOLD;
    if (!needsRowVirt && !needsColVirt) return;
    if (scrollRafRef.current !== null) return;
    scrollRafRef.current = requestAnimationFrame(() => {
      scrollRafRef.current = null;
      updateVirtWindow();
      updateColWindow();
    });
  }, [updateVirtWindow, updateColWindow]);

  useEffect(() => {
    updateVirtWindow();
    updateColWindow();
  }, [visibleRows.length, visibleColumns.length, rowHeight, page, pageSize, updateVirtWindow, updateColWindow]);

  useEffect(() => {
    const el = scrollContainerRef.current;
    if (!el || typeof ResizeObserver === 'undefined') return;
    const ro = new ResizeObserver(() => {
      updateVirtWindow();
      updateColWindow();
    });
    ro.observe(el);
    return () => {
      ro.disconnect();
      if (scrollRafRef.current !== null) {
        cancelAnimationFrame(scrollRafRef.current);
        scrollRafRef.current = null;
      }
    };
  }, [updateVirtWindow, updateColWindow]);

  // Precompute column styling metadata once per visibleColumns/density change
  const colMetas = useMemo<ColumnRenderMeta<T>[]>(() => {
    const padCls = density === 'comfortable' ? 'px-3 py-1.5' : 'px-2.5 py-1';
    return visibleColumns.map((col) => {
      const isNumCol = col.type === 'number' || col.type === 'decimal';
      const lowerKey = col.key.toLowerCase();
      const isMonoCol =
        isNumCol ||
        col.type === 'date' ||
        lowerKey.includes('number') ||
        lowerKey.includes('code') ||
        lowerKey.includes('doc') ||
        lowerKey.includes('time');
      const baseCellClass = `${padCls} border-r border-slate-200/75 whitespace-nowrap cursor-cell ${
        isNumCol ? 'text-right font-mono tabular-nums' : 'text-left'
      }${isMonoCol && !isNumCol ? ' font-mono' : ''}`;
      return { col, isNumCol, isMonoCol, baseCellClass };
    });
  }, [visibleColumns, density]);

  const allGroups = useMemo(() => {
    const seen: ColumnGroupName[] = [];
    for (const c of columns) {
      if (!seen.includes(c.group)) seen.push(c.group);
    }
    return seen;
  }, [columns]);

  const fullGroupSpans = useMemo(() => {
    const groups: Array<{ group: ColumnGroupName; span: number; firstColKey: string }> = [];
    for (const col of visibleColumns) {
      const last = groups[groups.length - 1];
      if (last && last.group === col.group) {
        last.span += 1;
      } else {
        groups.push({ group: col.group, span: 1, firstColKey: col.key });
      }
    }
    return groups;
  }, [visibleColumns]);

  const groupSpans = useMemo(() => {
    const groups: Array<{ group: ColumnGroupName; span: number; firstColKey: string }> = [];
    for (const col of renderedColumns) {
      const last = groups[groups.length - 1];
      if (last && last.group === col.group) {
        last.span += 1;
      } else {
        groups.push({ group: col.group, span: 1, firstColKey: col.key });
      }
    }
    return groups;
  }, [renderedColumns]);

  const renderedColMetas = useMemo(() => {
    if (visibleColumns.length <= COL_VIRTUAL_THRESHOLD) return colMetas;
    return colMetas.slice(renderedColStart, renderedColEnd);
  }, [colMetas, renderedColStart, renderedColEnd, visibleColumns.length]);

  // Unique visible groups for one-click horizontal section jump
  const jumpableGroups = useMemo(() => {
    const seen = new Set<ColumnGroupName>();
    const list: Array<{ group: ColumnGroupName; firstColKey: string }> = [];
    for (const gs of fullGroupSpans) {
      if (!seen.has(gs.group)) {
        seen.add(gs.group);
        list.push({ group: gs.group, firstColKey: gs.firstColKey });
      }
    }
    return list;
  }, [fullGroupSpans]);

  const jumpToGroup = useCallback((group: ColumnGroupName) => {
    const container = scrollContainerRef.current;
    if (!container) return;
    const th = container.querySelector<HTMLElement>(`th[data-group-header="${CSS.escape(group)}"]`);
    if (!th) {
      const colIdx = visibleColumns.findIndex((col) => col.group === group);
      if (colIdx < 0) return;
      container.scrollTo({
        left: Math.max(0, colOffsetsRef.current[colIdx] || 0),
        behavior: 'smooth',
      });
      return;
    }
    let stickyLeftWidth = 96;
    const headerRow = theadRef.current?.rows?.[1];
    if (headerRow && headerRow.cells.length >= 2) {
      stickyLeftWidth =
        headerRow.cells[0].getBoundingClientRect().width +
        headerRow.cells[1].getBoundingClientRect().width;
    }
    const containerRect = container.getBoundingClientRect();
    const thRect = th.getBoundingClientRect();
    const delta = thRect.left - (containerRect.left + stickyLeftWidth);
    container.scrollTo({
      left: Math.max(0, container.scrollLeft + delta),
      behavior: 'smooth',
    });
  }, [visibleColumns]);

  // O(1) index maps for current page rows and visible columns
  const rowIndexById = useMemo(() => {
    const m = new Map<string, number>();
    for (let i = 0; i < visibleRows.length; i += 1) {
      m.set(visibleRows[i].id, i);
    }
    return m;
  }, [visibleRows]);

  const colIndexByKey = useMemo(() => {
    const m = new Map<string, number>();
    for (let i = 0; i < visibleColumns.length; i += 1) {
      m.set(visibleColumns[i].key, i);
    }
    return m;
  }, [visibleColumns]);

  // Compute rectangular selection bounds without building a Set of thousands of strings per drag tick
  const selectionBounds = useMemo(() => {
    if (!anchorCell || !focusCell) return null;
    const rA = rowIndexById.get(anchorCell.rowId);
    const rB = rowIndexById.get(focusCell.rowId);
    const cA = colIndexByKey.get(anchorCell.colKey);
    const cB = colIndexByKey.get(focusCell.colKey);
    if (rA === undefined || rB === undefined || cA === undefined || cB === undefined) {
      return null;
    }
    const minRow = Math.min(rA, rB);
    const maxRow = Math.max(rA, rB);
    const minCol = Math.min(cA, cB);
    const maxCol = Math.max(cA, cB);
    const rowCount = maxRow - minRow + 1;
    const colCount = maxCol - minCol + 1;
    return {
      minRow,
      maxRow,
      minCol,
      maxCol,
      rowCount,
      colCount,
      cellCount: rowCount * colCount,
      isSingleStatusCol: colCount === 1 && visibleColumns[minCol]?.type === 'status',
    };
  }, [anchorCell, focusCell, rowIndexById, colIndexByKey, visibleColumns]);

  const allFilteredSelected = useMemo(() => {
    if (filteredRows.length === 0 || selectedRowIds.size < filteredRows.length) return false;
    return filteredRows.every((r) => selectedRowIds.has(r.id));
  }, [filteredRows, selectedRowIds]);

  const toggleSelectAllFiltered = useCallback(() => {
    if (allFilteredSelected) {
      setSelectedRowIds(new Set());
      setConfirmDeleteOpen(false);
    } else {
      setSelectedRowIds(new Set(filteredRows.map((r) => r.id)));
    }
  }, [allFilteredSelected, filteredRows]);

  const toggleRowSelection = useCallback((id: string) => {
    setSelectedRowIds((prev) => {
      const next = new Set(prev);
      if (next.has(id)) next.delete(id);
      else next.add(id);
      return next;
    });
  }, []);

  const toggleGroupVisibility = useCallback(
    (group: ColumnGroupName) => {
      setHiddenGroups((prev) => {
        const next = new Set(prev);
        if (next.has(group)) next.delete(group);
        else if (next.size < allGroups.length - 1) next.add(group);
        return next;
      });
    },
    [allGroups.length]
  );

  // Refs for stable event callbacks so MemoGridRow skips re-renders on unrelated state changes
  const editingCellRef = useRef(editingCell);
  editingCellRef.current = editingCell;
  const anchorCellRef = useRef(anchorCell);
  anchorCellRef.current = anchorCell;
  const focusCellRef = useRef(focusCell);
  focusCellRef.current = focusCell;
  const selectionBoundsRef = useRef(selectionBounds);
  selectionBoundsRef.current = selectionBounds;
  const visibleRowsRef = useRef(visibleRows);
  visibleRowsRef.current = visibleRows;
  const visibleColumnsRef = useRef(visibleColumns);
  visibleColumnsRef.current = visibleColumns;
  const rowIndexByIdRef = useRef(rowIndexById);
  rowIndexByIdRef.current = rowIndexById;
  const colIndexByKeyRef = useRef(colIndexByKey);
  colIndexByKeyRef.current = colIndexByKey;
  const allRowsRef = useRef(allRows);
  allRowsRef.current = allRows;

  // Keep focused cell visible inside scroll container (supports virtualized rows + sticky headers/columns)
  const scrollCellIntoView = useCallback((rowIdx: number, colIdx: number) => {
    const container = scrollContainerRef.current;
    if (!container) return;

    const containerRect = container.getBoundingClientRect();
    let stickyLeftWidth = 96;
    const headerRow = theadRef.current?.rows?.[1];
    if (headerRow && headerRow.cells.length >= 2) {
      stickyLeftWidth =
        headerRow.cells[0].getBoundingClientRect().width +
        headerRow.cells[1].getBoundingClientRect().width;
    }
    const stickyTopHeight = theadRef.current?.getBoundingClientRect().height ?? 72;

    const visibleLeft = containerRect.left + stickyLeftWidth + 4;
    const visibleRight = containerRect.right - 8;
    const visibleTop = containerRect.top + stickyTopHeight + 4;
    const visibleBottom = containerRect.bottom - 8;

    const cell = container.querySelector<HTMLElement>(`td[data-cell="${rowIdx}:${colIdx}"]`);
    if (cell) {
      const cellRect = cell.getBoundingClientRect();
      if (cellRect.left < visibleLeft) {
        container.scrollLeft = Math.max(0, container.scrollLeft - (visibleLeft - cellRect.left));
      } else if (cellRect.right > visibleRight) {
        container.scrollLeft += cellRect.right - visibleRight;
      }
      if (cellRect.top < visibleTop) {
        container.scrollTop = Math.max(0, container.scrollTop - (visibleTop - cellRect.top));
      } else if (cellRect.bottom > visibleBottom) {
        container.scrollTop += cellRect.bottom - visibleBottom;
      }
      return;
    }

    // Fallback when target row is outside current virtual window: compute exact vertical & horizontal offsets
    const rh = rowHeightRef.current;
    const rowTop = rowIdx * rh;
    const rowBottom = rowTop + rh;
    const viewportBodyHeight = Math.max(rh, container.clientHeight - stickyTopHeight);
    if (rowTop < container.scrollTop) {
      container.scrollTop = Math.max(0, rowTop - 4);
    } else if (rowBottom > container.scrollTop + viewportBodyHeight) {
      container.scrollTop = Math.max(0, rowBottom - viewportBodyHeight + 8);
    }

    const col = visibleColumnsRef.current[colIdx];
    if (col) {
      const th = container.querySelector<HTMLElement>(`th[data-col-header="${CSS.escape(col.key)}"]`);
      if (th) {
        const thRect = th.getBoundingClientRect();
        if (thRect.left < visibleLeft) {
          container.scrollLeft = Math.max(0, container.scrollLeft - (visibleLeft - thRect.left));
        } else if (thRect.right > visibleRight) {
          container.scrollLeft += thRect.right - visibleRight;
        }
      } else {
        const offsets = colOffsetsRef.current;
        const colLeft = offsets[colIdx] || 0;
        const colRight = offsets[colIdx + 1] || colLeft;
        if (colLeft < container.scrollLeft) {
          container.scrollLeft = Math.max(0, colLeft - 4);
        } else if (colRight > container.scrollLeft + Math.max(0, container.clientWidth - stickyLeftWidth)) {
          container.scrollLeft = Math.max(0, colRight - container.clientWidth + stickyLeftWidth + 8);
        }
      }
    }
  }, []);

  const scrollEmptyColIntoView = useCallback((colKey: string) => {
    const container = scrollContainerRef.current;
    if (!container) return;
    const cell = container.querySelector<HTMLElement>(`td[data-empty-col-key="${colKey}"]`);
    if (!cell) return;
    const containerRect = container.getBoundingClientRect();
    const cellRect = cell.getBoundingClientRect();
    let stickyLeftWidth = 96;
    const headerRow = theadRef.current?.rows?.[1];
    if (headerRow && headerRow.cells.length >= 2) {
      stickyLeftWidth =
        headerRow.cells[0].getBoundingClientRect().width +
        headerRow.cells[1].getBoundingClientRect().width;
    }
    const visibleLeft = containerRect.left + stickyLeftWidth + 4;
    const visibleRight = containerRect.right - 8;
    if (cellRect.left < visibleLeft) {
      container.scrollLeft = Math.max(0, container.scrollLeft - (visibleLeft - cellRect.left));
    } else if (cellRect.right > visibleRight) {
      container.scrollLeft += cellRect.right - visibleRight;
    }
  }, []);

  const refocusGrid = useCallback(() => {
    requestAnimationFrame(() => {
      gridRootRef.current?.focus({ preventScroll: true });
    });
  }, []);

  const moveSelectionByNavKey = useCallback(
    (
      key: string,
      opts: { shiftKey?: boolean; ctrlOrMetaKey?: boolean; baseRowIdx?: number; baseColIdx?: number } = {}
    ): boolean => {
      const rows = visibleRowsRef.current;
      const cols = visibleColumnsRef.current;
      if (cols.length === 0) return false;

      if (rows.length === 0) {
        const curKey = emptyAnchorColKey ?? cols[0].key;
        const curColIdx = Math.max(0, cols.findIndex((c) => c.key === curKey));
        const res = computeNextCellPosition({
          rowCount: 1,
          colCount: cols.length,
          currentRow: 0,
          currentCol: curColIdx,
          key,
          shiftKey: opts.shiftKey,
          ctrlOrMetaKey: opts.ctrlOrMetaKey,
        });
        if (!res.handled) return false;
        const nextColKey = cols[res.nextCol].key;
        setEmptyAnchorColKey(nextColKey);
        requestAnimationFrame(() => scrollEmptyColIntoView(nextColKey));
        return true;
      }

      const activeCoord = focusCellRef.current ?? anchorCellRef.current;
      let curRow = opts.baseRowIdx;
      let curCol = opts.baseColIdx;

      if (curRow === undefined || curCol === undefined) {
        if (!activeCoord) {
          const initialCoord = { rowId: rows[0].id, colKey: cols[0].key };
          setAnchorCell(initialCoord);
          setFocusCell(initialCoord);
          requestAnimationFrame(() => scrollCellIntoView(0, 0));
          return true;
        }
        curRow = rowIndexByIdRef.current.get(activeCoord.rowId) ?? 0;
        curCol = colIndexByKeyRef.current.get(activeCoord.colKey) ?? 0;
      }

      const res = computeNextCellPosition({
        rowCount: rows.length,
        colCount: cols.length,
        currentRow: curRow,
        currentCol: curCol,
        key,
        shiftKey: opts.shiftKey,
        ctrlOrMetaKey: opts.ctrlOrMetaKey,
      });
      if (!res.handled) return false;

      const nextCoord = { rowId: rows[res.nextRow].id, colKey: cols[res.nextCol].key };
      if (res.expandSelection && anchorCellRef.current) {
        setFocusCell(nextCoord);
      } else {
        setAnchorCell(nextCoord);
        setFocusCell(nextCoord);
      }
      requestAnimationFrame(() => scrollCellIntoView(res.nextRow, res.nextCol));
      return true;
    },
    [emptyAnchorColKey, scrollCellIntoView, scrollEmptyColIntoView]
  );

  const startEditing = useCallback(
    (rowId: string, colKey: string, initialValue?: string, editMode: 'caret' | 'replace' = 'caret') => {
      const col = visibleColumnsRef.current.find((c) => c.key === colKey);
      if (col && col.editable === false) return;
      setEditingCell({
        rowId,
        colKey: colKey as keyof T & string,
        initialValue,
        editMode,
      });
    },
    []
  );

  const cancelEditing = useCallback(() => {
    setEditingCell(null);
    refocusGrid();
  }, [refocusGrid]);

  const commitInlineEdit = useCallback(
    async (
      rowId: string,
      colKey: string,
      nextVal: string,
      applyToSelectedBlock: boolean,
      navKey?: EditorNavKey
    ) => {
      setEditingCell(null);
      const bounds = selectionBoundsRef.current;

      if (navKey !== undefined) {
        if (navKey !== null) {
          const baseRowIdx = rowIndexByIdRef.current.get(rowId);
          const baseColIdx = colIndexByKeyRef.current.get(colKey);
          const key = navKey === 'ShiftTab' ? 'Tab' : navKey;
          const shiftKey = navKey === 'ShiftTab';
          moveSelectionByNavKey(key, { shiftKey, baseRowIdx, baseColIdx });
        }
        refocusGrid();
      }

      if (applyToSelectedBlock && bounds && bounds.cellCount > 1) {
        setBulkBusy(true);
        try {
          const rows = visibleRowsRef.current;
          const cols = visibleColumnsRef.current;
          const updates: Array<{ rowId: string; colKey: keyof T & string; value: string }> = [];
          for (let r = bounds.minRow; r <= bounds.maxRow; r += 1) {
            const targetRowId = rows[r].id;
            for (let c = bounds.minCol; c <= bounds.maxCol; c += 1) {
              updates.push({
                rowId: targetRowId,
                colKey: cols[c].key,
                value: persistGridNumberValue(nextVal, cols[c].label, title),
              });
            }
          }
          await onBulkUpdateCells(updates);
        } finally {
          setBulkBusy(false);
        }
        return;
      }

      const targetRow =
        visibleRowsRef.current.find((r) => r.id === rowId) ??
        allRowsRef.current.find((r) => r.id === rowId);
      if (!targetRow) return;
      const col = visibleColumnsRef.current.find((c) => c.key === colKey);
      const storedVal = col ? persistGridNumberValue(nextVal, col.label, title) : nextVal;
      if (String(targetRow[colKey] ?? '') === storedVal) return;
      await onUpdateCell(rowId, colKey as keyof T & string, storedVal);
    },
    [moveSelectionByNavKey, onBulkUpdateCells, onUpdateCell, refocusGrid, title]
  );

  const handleTbodyMouseDown = useCallback((e: React.MouseEvent<HTMLTableSectionElement>) => {
    if (editingCellRef.current) return;
    const target = e.target as HTMLElement | null;
    if (!target || target.closest('input, select, textarea, button')) return;
    const td = target.closest<HTMLElement>('td[data-col-key]');
    if (!td) return;
    const tr = td.closest<HTMLElement>('tr[data-row-id]');
    const rowId = tr?.dataset.rowId;
    const colKey = td.dataset.colKey;
    if (!rowId || !colKey) return;

    const typedCol = colKey as keyof T & string;
    skipAutoSelectOnFocusRef.current = true;
    gridRootRef.current?.focus({ preventScroll: true });
    if (e.shiftKey && anchorCellRef.current) {
      e.preventDefault();
      setFocusCell({ rowId, colKey: typedCol });
    } else {
      setAnchorCell({ rowId, colKey: typedCol });
      setFocusCell({ rowId, colKey: typedCol });
      isDraggingRef.current = true;
    }
  }, []);

  const handleTbodyMouseOver = useCallback((e: React.MouseEvent<HTMLTableSectionElement>) => {
    if (!isDraggingRef.current) return;
    const target = e.target as HTMLElement | null;
    const td = target?.closest<HTMLElement>('td[data-col-key]');
    if (!td) return;
    const tr = td.closest<HTMLElement>('tr[data-row-id]');
    const rowId = tr?.dataset.rowId;
    const colKey = td.dataset.colKey;
    if (!rowId || !colKey) return;
    const prev = focusCellRef.current;
    if (prev && prev.rowId === rowId && prev.colKey === colKey) return;
    setFocusCell({ rowId, colKey: colKey as keyof T & string });
  }, []);

  const handleTbodyDoubleClick = useCallback(
    (e: React.MouseEvent<HTMLTableSectionElement>) => {
      const target = e.target as HTMLElement | null;
      if (!target || target.closest('input, select, textarea, button')) return;
      const td = target.closest<HTMLElement>('td[data-col-key]');
      if (!td) return;
      const tr = td.closest<HTMLElement>('tr[data-row-id]');
      const rowId = tr?.dataset.rowId;
      const colKey = td.dataset.colKey;
      if (!rowId || !colKey) return;
      startEditing(rowId, colKey, undefined, 'caret');
    },
    [startEditing]
  );

  const handleMouseUp = useCallback(() => {
    isDraggingRef.current = false;
  }, []);

  const handleApplyBulk = async (valueToApply: string) => {
    if (!selectionBounds || selectionBounds.cellCount === 0) return;
    setBulkBusy(true);
    try {
      const updates: Array<{ rowId: string; colKey: keyof T & string; value: string }> = [];
      for (let r = selectionBounds.minRow; r <= selectionBounds.maxRow; r += 1) {
        const rowId = visibleRows[r].id;
        for (let c = selectionBounds.minCol; c <= selectionBounds.maxCol; c += 1) {
          updates.push({
            rowId,
            colKey: visibleColumns[c].key,
            value: persistGridNumberValue(valueToApply, visibleColumns[c].label, title),
          });
        }
      }
      await onBulkUpdateCells(updates);
      setBulkValue('');
      setAnchorCell(null);
      setFocusCell(null);
    } finally {
      setBulkBusy(false);
    }
  };

  // Support Ctrl+C copy of marked cell/block preserving empty cells & empty rows
  const handleGridCopy = (e: React.ClipboardEvent) => {
    if (editingCell) return;
    const activeTag = document.activeElement?.tagName.toLowerCase();
    if (activeTag === 'input' || activeTag === 'textarea' || activeTag === 'select') return;
    if (!anchorCell || !focusCell || !selectionBounds) return;

    const tsv = formatGridSelectionToTsv(
      visibleRows,
      visibleColumns,
      anchorCell,
      focusCell,
      (col, raw) => formatGridNumberDisplay(raw == null ? '' : String(raw), col.label, title)
    );
    if (tsv === '') return;

    e.preventDefault();
    e.clipboardData.setData('text/plain', tsv);
    onNotify?.(
      `Disalin ${selectionBounds.rowCount} baris × ${selectionBounds.colCount} kolom ke clipboard.`
    );
  };

  // Support Ctrl+V paste directly from Excel into marked cell/block or empty grid
  const handleGridPaste = async (e: React.ClipboardEvent) => {
    if (editingCell) return;
    const activeTag = document.activeElement?.tagName.toLowerCase();
    if (activeTag === 'input' || activeTag === 'textarea' || activeTag === 'select') return;

    const htmlTsv = tsvFromExcelHtml(e.clipboardData.getData('text/html'));
    const text = htmlTsv || e.clipboardData.getData('text/plain');
    if (!text) return;

    const matrix = parseDelimitedText(text);
    if (matrix.length === 0) return;

    if (visibleRows.length === 0) {
      if (!onAppendRowsFromPaste) return;
      const resolvedKey = emptyAnchorColKey ?? visibleColumns[0]?.key;
      const startColIdx = Math.max(
        0,
        visibleColumns.findIndex((c) => c.key === resolvedKey)
      );
      e.preventDefault();

      const newRowsCells = matrix.map((rowCells) => {
        const cellMap: Record<string, string> = {};
        for (let cOffset = 0; cOffset < rowCells.length; cOffset += 1) {
          const targetCol = visibleColumns[startColIdx + cOffset];
          if (!targetCol || targetCol.editable === false) continue;
          cellMap[targetCol.key] = persistGridNumberValue(
            restoreLongNumberFromContext(rowCells[cOffset], rowCells),
            targetCol.label,
            title
          );
        }
        return cellMap;
      });

      setBulkBusy(true);
      try {
        await onAppendRowsFromPaste(newRowsCells);
        onNotify?.(`Berhasil menempel ${newRowsCells.length} baris ke ${title}.`);
      } finally {
        setBulkBusy(false);
      }
      return;
    }

    if (!anchorCell) return;

    const startRowIdx = rowIndexById.get(anchorCell.rowId);
    const startColIdx = colIndexByKey.get(anchorCell.colKey);
    if (startRowIdx === undefined || startColIdx === undefined) return;

    e.preventDefault();

    const updates: Array<{ rowId: string; colKey: keyof T & string; value: string }> = [];
    const overflowRowsCells: Array<Record<string, string>> = [];

    if (matrix.length === 1 && matrix[0].length === 1 && selectionBounds && selectionBounds.cellCount > 1) {
      const singleVal = matrix[0][0];
      for (let r = selectionBounds.minRow; r <= selectionBounds.maxRow; r += 1) {
        const rId = visibleRows[r].id;
        for (let c = selectionBounds.minCol; c <= selectionBounds.maxCol; c += 1) {
          updates.push({
            rowId: rId,
            colKey: visibleColumns[c].key,
            value: persistGridNumberValue(
              restoreLongNumberFromContext(singleVal, [
                ...Object.values(visibleRows[r]).filter((item): item is string => typeof item === 'string'),
                singleVal,
              ]),
              visibleColumns[c].label,
              title
            ),
          });
        }
      }
    } else {
      for (let rOffset = 0; rOffset < matrix.length; rOffset += 1) {
        const rowCells = matrix[rOffset];
        const targetRow = visibleRows[startRowIdx + rOffset];
        if (targetRow) {
          for (let cOffset = 0; cOffset < rowCells.length; cOffset += 1) {
            const targetCol = visibleColumns[startColIdx + cOffset];
            if (!targetCol || targetCol.editable === false) continue;
            updates.push({
              rowId: targetRow.id,
              colKey: targetCol.key,
              value: persistGridNumberValue(
              restoreLongNumberFromContext(rowCells[cOffset], [
                ...Object.values(targetRow).filter((item): item is string => typeof item === 'string'),
                ...rowCells,
              ]),
              targetCol.label,
              title
            ),
            });
          }
        } else if (onAppendRowsFromPaste) {
          const cellMap: Record<string, string> = {};
          for (let cOffset = 0; cOffset < rowCells.length; cOffset += 1) {
            const targetCol = visibleColumns[startColIdx + cOffset];
            if (!targetCol || targetCol.editable === false) continue;
            cellMap[targetCol.key] = persistGridNumberValue(
              restoreLongNumberFromContext(rowCells[cOffset], rowCells),
              targetCol.label,
              title
            );
          }
          overflowRowsCells.push(cellMap);
        }
      }
    }

    if (updates.length > 0 || overflowRowsCells.length > 0) {
      setBulkBusy(true);
      try {
        if (updates.length > 0) {
          await onBulkUpdateCells(updates);
        }
        if (overflowRowsCells.length > 0 && onAppendRowsFromPaste) {
          await onAppendRowsFromPaste(overflowRowsCells);
        }
        onNotify?.(
          overflowRowsCells.length > 0
            ? `Tempel selesai: ${matrix.length} baris diproses (${overflowRowsCells.length} baris baru ditambahkan).`
            : `Tempel selesai: ${matrix.length} baris sel diperbarui.`
        );
      } finally {
        setBulkBusy(false);
      }
    }
  };

  // Full Excel-style keyboard navigation & cell controls on the grid
  const handleGridKeyDown = useCallback(
    (e: React.KeyboardEvent | KeyboardEvent) => {
      if (editingCellRef.current) return;
      const activeEl = document.activeElement;
      const activeTag = activeEl?.tagName.toLowerCase();
      if (activeTag === 'input' || activeTag === 'textarea' || activeTag === 'select') return;
      if (
        activeTag === 'button' &&
        activeEl &&
        gridRootRef.current &&
        activeEl !== gridRootRef.current &&
        !activeEl.closest('td[data-cell]')
      ) {
        return;
      }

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
        const moved = moveSelectionByNavKey(e.key, {
          shiftKey: e.shiftKey,
          ctrlOrMetaKey: e.ctrlKey || e.metaKey,
        });
        if (moved) {
          e.preventDefault();
        }
        return;
      }

      const activeCoord = focusCellRef.current ?? anchorCellRef.current;

      if (e.key === 'Escape') {
        if (activeCoord) {
          e.preventDefault();
          setAnchorCell(null);
          setFocusCell(null);
        }
        return;
      }

      if ((e.key === 'Enter' || e.key === 'F2') && activeCoord) {
        e.preventDefault();
        if (rowIndexByIdRef.current.has(activeCoord.rowId)) {
          startEditing(activeCoord.rowId, activeCoord.colKey, undefined, 'caret');
        }
        return;
      }

      if ((e.key === 'Delete' || e.key === 'Backspace') && activeCoord) {
        e.preventDefault();
        const bounds = selectionBoundsRef.current;
        if (bounds && bounds.cellCount > 1) {
          const rows = visibleRowsRef.current;
          const cols = visibleColumnsRef.current;
          const updates: Array<{ rowId: string; colKey: keyof T & string; value: string }> = [];
          for (let r = bounds.minRow; r <= bounds.maxRow; r += 1) {
            const targetRowId = rows[r].id;
            for (let c = bounds.minCol; c <= bounds.maxCol; c += 1) {
              if (cols[c].editable === false) continue;
              updates.push({ rowId: targetRowId, colKey: cols[c].key, value: '' });
            }
          }
          if (updates.length > 0) {
            void onBulkUpdateCells(updates);
          }
        } else if (rowIndexByIdRef.current.has(activeCoord.rowId)) {
          const col = visibleColumnsRef.current.find((c) => c.key === activeCoord.colKey);
          if (!col || col.editable !== false) {
            void onUpdateCell(activeCoord.rowId, activeCoord.colKey, '');
          }
        }
        return;
      }

      if (
        activeCoord &&
        !e.ctrlKey &&
        !e.metaKey &&
        !e.altKey &&
        e.key.length === 1 &&
        rowIndexByIdRef.current.has(activeCoord.rowId)
      ) {
        const col = visibleColumnsRef.current.find((c) => c.key === activeCoord.colKey);
        if (col && col.editable !== false && col.type !== 'status') {
          e.preventDefault();
          startEditing(activeCoord.rowId, activeCoord.colKey, e.key, 'replace');
        }
      }
    },
    [moveSelectionByNavKey, onBulkUpdateCells, onUpdateCell, startEditing]
  );

  // Allow arrow keys to immediately navigate the active template grid even before clicking a cell
  useEffect(() => {
    const onWindowKeyDown = (e: KeyboardEvent) => {
      if (
        e.key !== 'ArrowRight' &&
        e.key !== 'ArrowLeft' &&
        e.key !== 'ArrowDown' &&
        e.key !== 'ArrowUp'
      ) {
        return;
      }
      if (e.altKey) return;
      if (editingCellRef.current) return;
      const activeEl = document.activeElement;
      if (activeEl && activeEl !== document.body && activeEl !== document.documentElement) {
        return;
      }
      if (document.querySelector('[role="dialog"]')) return;

      const moved = moveSelectionByNavKey(e.key, {
        shiftKey: e.shiftKey,
        ctrlOrMetaKey: e.ctrlKey || e.metaKey,
      });
      if (moved) {
        e.preventDefault();
        gridRootRef.current?.focus({ preventScroll: true });
      }
    };
    window.addEventListener('keydown', onWindowKeyDown);
    return () => window.removeEventListener('keydown', onWindowKeyDown);
  }, [moveSelectionByNavKey]);

  const activeCellBadge = useMemo(() => {
    if (visibleRows.length === 0) {
      const key = emptyAnchorColKey ?? visibleColumns[0]?.key;
      const col = visibleColumns.find((c) => c.key === key);
      return col ? `Target: ${col.label || '(Kolom Tambahan)'}` : null;
    }
    const coord = focusCell ?? anchorCell;
    if (!coord) return null;
    const rIdx = rowIndexById.get(coord.rowId);
    const cIdx = colIndexByKey.get(coord.colKey);
    if (rIdx === undefined || cIdx === undefined) return null;
    return `Baris ${pagination.startIndex + rIdx} · ${visibleColumns[cIdx].label || '(Kolom Tambahan)'}`;
  }, [
    anchorCell,
    colIndexByKey,
    emptyAnchorColKey,
    focusCell,
    pagination.startIndex,
    rowIndexById,
    visibleColumns,
    visibleRows.length,
  ]);

  const handleConfirmDeleteSelected = async () => {
    if (selectedRowIds.size === 0) return;
    await onBulkDeleteRows(Array.from(selectedRowIds));
    setSelectedRowIds(new Set());
    setConfirmDeleteOpen(false);
  };

  const activeColFilterCount = Object.values(columnFilters).filter(Boolean).length;

  const checkedPreviewLabels = useMemo(() => {
    if (selectedRowIds.size === 0 || !rowLabelKey) return '';
    const labels: string[] = [];
    for (let i = 0; i < filteredRows.length && labels.length < 4; i += 1) {
      const r = filteredRows[i];
      if (!selectedRowIds.has(r.id)) continue;
      const lbl = String(r[rowLabelKey] ?? '');
      if (lbl) labels.push(lbl);
    }
    if (labels.length === 0) return '';
    return selectedRowIds.size > 4
      ? `(${labels.join(', ')}, +${selectedRowIds.size - 4} lainnya)`
      : `(${labels.join(', ')})`;
  }, [filteredRows, selectedRowIds, rowLabelKey]);

  return (
    <div className="flex-1 min-h-0 flex flex-col">
      <div
        ref={gridRootRef}
        tabIndex={0}
        data-spreadsheet-grid="true"
        onFocus={(e) => {
          if (skipAutoSelectOnFocusRef.current) {
            skipAutoSelectOnFocusRef.current = false;
            return;
          }
          if (
            e.target === gridRootRef.current &&
            !anchorCellRef.current &&
            visibleRowsRef.current.length > 0 &&
            visibleColumnsRef.current.length > 0
          ) {
            const initial = {
              rowId: visibleRowsRef.current[0].id,
              colKey: visibleColumnsRef.current[0].key,
            };
            setAnchorCell(initial);
            setFocusCell(initial);
          }
        }}
        onCopy={handleGridCopy}
        onPaste={handleGridPaste}
        onKeyDown={handleGridKeyDown}
        onMouseUp={handleMouseUp}
        onMouseLeave={handleMouseUp}
        className="flex-1 min-h-0 flex flex-col bg-[var(--surface-panel)] overflow-hidden select-none focus:outline-none"
      >
        {/* Minimalist Spreadsheet Utility Bar */}
        <div className="shrink-0 px-4 sm:px-6 py-2 border-b border-[var(--border-hairline)] bg-[var(--surface-subtle)] flex flex-wrap items-center justify-between gap-2 text-xs">
          <div className="flex items-center gap-2 min-w-0 flex-1 overflow-x-auto subtle-scroll">
            <span className="font-semibold text-neutral-900 whitespace-nowrap shrink-0">
              {title}
            </span>
            <span className="text-neutral-300 shrink-0" aria-hidden="true">
              ·
            </span>
            <span className="font-mono text-[11.5px] text-neutral-500 tabular-nums whitespace-nowrap shrink-0">
              {filteredRows.length.toLocaleString('id-ID')} baris
            </span>

            {jumpableGroups.length > 1 && (
              <>
                <span className="hidden md:block h-3.5 w-px bg-neutral-200 mx-1 shrink-0" aria-hidden="true" />
                <span className="hidden md:inline text-[11px] font-medium text-neutral-400 whitespace-nowrap shrink-0">
                  Lompat:
                </span>
                <div className="hidden md:flex items-center gap-0.5 shrink-0">
                  {jumpableGroups.map(({ group }) => (
                    <button
                      key={group}
                      type="button"
                      onClick={() => jumpToGroup(group)}
                      title={`Gulir langsung ke bagian ${group}`}
                      className="px-2 py-0.5 rounded text-[11.5px] font-medium text-neutral-500 hover:text-neutral-950 hover:bg-neutral-200/60 transition-colors whitespace-nowrap shrink-0"
                    >
                      {GROUP_SHORT_LABELS[group] ?? group}
                    </button>
                  ))}
                </div>
              </>
            )}
          </div>

          <div className="flex items-center gap-1.5 shrink-0">
            {activeCellBadge && (
              <span
                data-testid="active-cell-indicator"
                className="font-mono text-[11px] font-medium text-neutral-600 tabular-nums whitespace-nowrap hidden sm:inline mr-1"
              >
                {activeCellBadge}
              </span>
            )}

            {activeColFilterCount > 0 && onResetColumnFilters && (
              <button
                type="button"
                onClick={onResetColumnFilters}
                className="text-[11.5px] font-medium text-indigo-600 hover:text-indigo-800 hover:underline whitespace-nowrap shrink-0 mr-1"
              >
                Reset Filter ({activeColFilterCount})
              </button>
            )}

            {onAppendRowsFromPaste && (
              <button
                type="button"
                data-testid="add-row-btn"
                disabled={addingRow}
                onClick={() => void handleAddBlankRow()}
                title="Tambah 1 baris baru secara manual ke tabel ini"
                className="inline-flex items-center gap-1 h-8 px-2.5 rounded-md text-[12.5px] font-medium whitespace-nowrap shrink-0 border border-indigo-200 bg-indigo-50/70 text-indigo-700 hover:bg-indigo-100/80 disabled:opacity-50 transition-colors"
              >
                <Plus className="w-3.5 h-3.5 shrink-0" />
                <span>{addingRow ? 'Menambah...' : 'Tambah Baris'}</span>
              </button>
            )}

            {(showQueryStructureToggle ||
              allGroups.length > 1 ||
              manualEditMode ||
              hiddenColKeys.length > 0) && (
              <button
                type="button"
                onClick={() => setShowColumnManager((v) => !v)}
                aria-expanded={showColumnManager}
                className={`inline-flex items-center gap-1.5 h-8 px-2.5 rounded-md text-[12.5px] font-medium whitespace-nowrap shrink-0 transition-colors ${
                  showColumnManager || hiddenGroups.size > 0 || hiddenColKeys.length > 0
                    ? 'saas-btn-subtle'
                    : 'saas-btn-secondary'
                }`}
              >
                <Columns3 className="w-3.5 h-3.5 text-neutral-500 shrink-0" />
                <span>
                  Kolom
                  {hiddenGroups.size > 0 || hiddenColKeys.length > 0
                    ? ` (${visibleColumns.length}/${columns.length})`
                    : ''}
                </span>
              </button>
            )}

            {/* Comfortable vs Compact Row Density Toggle */}
            <div
              role="group"
              aria-label="Kerapatan baris tabel"
              className="hidden sm:inline-flex items-center p-0.5 rounded-md bg-neutral-100 border border-neutral-200/80 shrink-0"
            >
              <button
                type="button"
                onClick={() => handleDensityChange('comfortable')}
                title="Tampilan baris lebih lega dan nyaman dibaca"
                className={`inline-flex items-center gap-1 px-2 py-0.5 rounded text-[11px] font-medium whitespace-nowrap transition-colors ${
                  density === 'comfortable'
                    ? 'bg-white text-neutral-900 shadow-2xs'
                    : 'text-neutral-500 hover:text-neutral-800'
                }`}
              >
                <Rows3 className="w-3 h-3 shrink-0" />
                <span>Nyaman</span>
              </button>
              <button
                type="button"
                onClick={() => handleDensityChange('compact')}
                title="Tampilan ringkas agar lebih banyak baris terlihat"
                className={`px-2 py-0.5 rounded text-[11px] font-medium whitespace-nowrap transition-colors ${
                  density === 'compact'
                    ? 'bg-white text-neutral-900 shadow-2xs'
                    : 'text-neutral-500 hover:text-neutral-800'
                }`}
              >
                Ringkas
              </button>
            </div>

            {/* Clean Keyboard Shortcuts Popover */}
            <div ref={shortcutsRef} className="relative shrink-0">
              <button
                type="button"
                onClick={() => setShowShortcuts((v) => !v)}
                aria-expanded={showShortcuts}
                title="Lihat panduan pintasan keyboard"
                className={`inline-flex items-center gap-1.5 h-8 px-2.5 rounded-md text-[12.5px] font-medium whitespace-nowrap transition-colors ${
                  showShortcuts ? 'saas-btn-subtle' : 'saas-btn-ghost'
                }`}
              >
                <Keyboard className="w-3.5 h-3.5 shrink-0" />
                <span className="hidden lg:inline">Pintasan</span>
              </button>

              {showShortcuts && (
                <div className="absolute right-0 top-full mt-1.5 z-50 w-72 bg-white border border-neutral-200/90 rounded-lg shadow-xl p-3.5 text-xs text-neutral-700">
                  <div className="flex items-center justify-between mb-2.5">
                    <span className="font-semibold text-neutral-900">Panduan Pintasan Tabel</span>
                    <button
                      type="button"
                      onClick={() => setShowShortcuts(false)}
                      aria-label="Tutup panduan pintasan"
                      className="p-1 rounded text-neutral-400 hover:text-neutral-800 hover:bg-neutral-100"
                    >
                      <X className="w-3.5 h-3.5" />
                    </button>
                  </div>
                  <dl className="space-y-2 text-[11.5px]">
                    <div className="flex items-center justify-between gap-2">
                      <dt className="text-neutral-500">Pindah sel</dt>
                      <dd className="font-mono text-neutral-800">Panah / Tab</dd>
                    </div>
                    <div className="flex items-center justify-between gap-2">
                      <dt className="text-neutral-500">Blok banyak sel</dt>
                      <dd className="font-mono text-neutral-800">Shift + Panah / Drag</dd>
                    </div>
                    <div className="flex items-center justify-between gap-2">
                      <dt className="text-neutral-500">Edit isi sel</dt>
                      <dd className="font-mono text-neutral-800">Enter / Double-klik</dd>
                    </div>
                    <div className="flex items-center justify-between gap-2">
                      <dt className="text-neutral-500">Salin &amp; Tempel Excel</dt>
                      <dd className="font-mono text-neutral-800">Ctrl+C / Ctrl+V</dd>
                    </div>
                    <div className="flex items-center justify-between gap-2">
                      <dt className="text-neutral-500">Kosongkan sel</dt>
                      <dd className="font-mono text-neutral-800">Delete / Backspace</dd>
                    </div>
                  </dl>
                </div>
              )}
            </div>
          </div>
        </div>

        {/* Collapsible Column Group Visibility Manager */}
        {showColumnManager && (
          <div className="shrink-0 px-4 sm:px-6 py-2 bg-[var(--surface-sidebar)] border-b border-[var(--border-hairline)] text-xs flex flex-wrap items-center justify-between gap-2.5">
            <div className="flex flex-wrap items-center gap-1.5">
              <span className="font-medium text-neutral-500 mr-1">Kelompok Kolom:</span>
              {allGroups.map((grp) => {
                const active = !hiddenGroups.has(grp);
                return (
                  <button
                    key={grp}
                    type="button"
                    onClick={() => toggleGroupVisibility(grp)}
                    className={`inline-flex items-center gap-1 px-2 py-0.5 rounded-md border text-[11.5px] font-medium whitespace-nowrap transition-colors ${
                      active
                        ? 'bg-white border-neutral-300 text-neutral-900 shadow-2xs'
                        : 'bg-neutral-100 border-neutral-200 text-neutral-400 hover:text-neutral-700'
                    }`}
                  >
                    {active && <Check className="w-3 h-3 text-neutral-800 shrink-0" />}
                    <span>{GROUP_SHORT_LABELS[grp] ?? grp}</span>
                  </button>
                );
              })}
              {(hiddenGroups.size > 0 || hiddenColKeys.length > 0) && (
                <button
                  type="button"
                  onClick={() => {
                    setHiddenGroups(new Set());
                    restoreAllHiddenColumns(title);
                  }}
                  className="ml-1 text-[11.5px] font-medium text-indigo-600 hover:text-indigo-800 hover:underline whitespace-nowrap"
                >
                  Tampilkan Semua
                </button>
              )}
              {hiddenColKeys.length > 0 && (
                <div className="w-full flex flex-wrap items-center gap-1.5 pt-1 border-t border-neutral-200/70 mt-1">
                  <span className="font-medium text-neutral-500 mr-1">Kolom disembunyikan:</span>
                  {hiddenColKeys.map((hk) => {
                    const colObj = columns.find((c) => c.key === hk);
                    const lbl = colObj ? getColumnLabel(title, colObj.key, colObj.label) : hk;
                    return (
                      <button
                        key={hk}
                        type="button"
                        onClick={() => toggleHideColumn(title, hk)}
                        className="inline-flex items-center gap-1 px-2 py-0.5 rounded-md border border-amber-200 bg-amber-50 text-amber-800 text-[11px] font-medium hover:bg-amber-100"
                      >
                        <Plus className="w-3 h-3" />
                        <span>{lbl}</span>
                      </button>
                    );
                  })}
                </div>
              )}
            </div>
            <div className="text-neutral-500 font-mono text-[11px] tabular-nums whitespace-nowrap">
              {visibleColumns.length} / {columns.length} kolom aktif
            </div>
          </div>
        )}

        {/* Block Area Edit & Checked Rows Delete Action Bar */}
        {((selectionBounds && selectionBounds.cellCount > 1) || selectedRowIds.size > 0) && (
          <div className="saas-selection-bar shrink-0 px-3.5 py-2.5 text-[13px] flex flex-wrap items-center justify-between gap-3">
            {selectionBounds && selectionBounds.cellCount > 1 ? (
              <form
                onSubmit={(e) => {
                  e.preventDefault();
                  handleApplyBulk(bulkValue);
                }}
                className="flex flex-wrap items-center gap-2"
              >
                <span className="font-mono text-[12.5px] tabular-nums opacity-90">
                  Area di-block: {selectionBounds.rowCount} baris × {selectionBounds.colCount} kolom (
                  {selectionBounds.cellCount} sel)
                </span>

                {selectionBounds.isSingleStatusCol ? (
                  <select
                    value={bulkValue}
                    onChange={(e) => setBulkValue(e.target.value)}
                    aria-label="Pilih status untuk area di-block"
                    className="px-2.5 py-1.5 rounded-md border text-[13px] focus:outline-none"
                  >
                    <option value="">-- Pilih Status --</option>
                    <option value="Open">Open</option>
                    <option value="TIn">TIn</option>
                    <option value="Closed">Closed</option>
                    <option value="Cancel Y">Cancel Y</option>
                  </select>
                ) : (
                  <input
                    type="text"
                    value={bulkValue}
                    onChange={(e) => setBulkValue(e.target.value)}
                    placeholder="Ketik nilai baru untuk seluruh area..."
                    className="px-2.5 py-1.5 rounded-md border text-[13px] focus:outline-none w-56"
                  />
                )}

                <button
                  type="submit"
                  disabled={bulkBusy}
                  className="inline-flex items-center gap-1 px-3 py-1.5 rounded-lg bg-indigo-600 hover:bg-indigo-500 text-white font-medium whitespace-nowrap transition-colors"
                >
                  <Check className="w-3.5 h-3.5" />
                  Terapkan ke Area
                </button>

                <button
                  type="button"
                  disabled={bulkBusy}
                  onClick={() => handleApplyBulk('')}
                  className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-md bg-[#2b4338] hover:bg-[#24382f] text-[#f7f5f1] font-medium whitespace-nowrap transition-colors"
                >
                  <Eraser className="w-3.5 h-3.5" />
                  Kosongkan
                </button>

                <button
                  type="button"
                  onClick={() => {
                    setAnchorCell(null);
                    setFocusCell(null);
                  }}
                  aria-label="Batal blok sel"
                  className="p-1 text-[#c3d4cb] hover:text-white"
                >
                  <X className="w-3.5 h-3.5" />
                </button>
              </form>
            ) : (
              <div />
            )}

            {selectedRowIds.size > 0 && (
              <div className="flex flex-wrap items-center gap-2">
                <span>
                  <strong>{selectedRowIds.size} baris dicentang</strong>{' '}
                  <span className="font-mono text-[12px] opacity-80">
                    {checkedPreviewLabels}
                  </span>
                </span>
                {confirmDeleteOpen ? (
                  <>
                    <button
                      type="button"
                      onClick={handleConfirmDeleteSelected}
                      className="inline-flex items-center gap-1 px-3 py-1.5 rounded-md bg-rose-600 hover:bg-rose-500 text-white font-semibold whitespace-nowrap"
                    >
                      Ya, Hapus {selectedRowIds.size} Baris
                    </button>
                    <button
                      type="button"
                      onClick={() => setConfirmDeleteOpen(false)}
                      className="px-2.5 py-1.5 text-[#d7e4dc] hover:text-white"
                    >
                      Batal
                    </button>
                  </>
                ) : (
                  <button
                    type="button"
                    onClick={() => setConfirmDeleteOpen(true)}
                    className="inline-flex items-center gap-1 px-3 py-1.5 rounded-md bg-rose-600 hover:bg-rose-500 text-white font-medium whitespace-nowrap transition-colors"
                  >
                    <Trash2 className="w-3.5 h-3.5" />
                    Hapus Terpilih
                  </button>
                )}
              </div>
            )}
          </div>
        )}

        {/* Table Body */}
        <div
          ref={scrollContainerRef}
          onScroll={handleScrollContainerScroll}
          className={`grid-scroll saas-grid-viewport overflow-auto relative ${
            visibleRows.length > 0 ? 'flex-1 min-h-[280px]' : 'max-h-[260px]'
          }`}
        >
          <table className="w-max min-w-full border-collapse text-[14px]">
            <MemoGridTableHeader
              theadRef={theadRef}
              title={title}
              groupSpans={groupSpans}
              visibleColumns={renderedColumns}
              leftPad={colLeftPad}
              rightPad={colRightPad}
              allRows={allRows}
              columnFilters={columnFilters}
              sortBy={sortBy}
              sortDir={sortDir}
              allFilteredSelected={allFilteredSelected}
              toggleSelectAllFiltered={toggleSelectAllFiltered}
              onSortChange={onSortChange}
              onColumnFilterChange={onColumnFilterChange}
              manualEditMode={manualEditMode}
              editingHeaderColKey={editingHeaderColKey}
              headerDraft={headerDraft}
              setHeaderDraft={handleHeaderDraftChange}
              setEditingHeaderColKey={setEditingHeaderColKey}
              commitHeaderRename={commitHeaderRename}
              getColumnLabel={getColumnLabel}
              toggleHideColumn={toggleHideColumn}
              onNotify={onNotify}
              extraColumnHeader={showTrailingExtra ? extraColumnHeader : undefined}
            />

            <tbody
              onMouseDown={handleTbodyMouseDown}
              onMouseOver={handleTbodyMouseOver}
              onDoubleClick={handleTbodyDoubleClick}
              className="divide-y divide-slate-200/75 bg-white"
            >
              {visibleRows.length === 0 && !hideEmptyActions && (
                <tr aria-label="Baris target paste kosong" className="saas-row-odd">
                  <td className="sticky left-0 z-10 bg-white px-3 py-3 border-r border-slate-200/75 text-center text-slate-300">
                    —
                  </td>
                  <td className="sticky left-10 z-10 bg-white px-2.5 py-3 border-r border-slate-200/90 text-right font-mono text-slate-500">
                    1
                  </td>
                  {colLeftPad > 0 && (
                    <td aria-hidden="true" style={{ width: colLeftPad, minWidth: colLeftPad, padding: 0, border: 0 }} />
                  )}
                  {renderedColumns.map((col, idx) => {
                    const activeKey = emptyAnchorColKey ?? visibleColumns[0]?.key;
                    const isTarget = activeKey === col.key;
                    return (
                      <td
                        key={col.key}
                        data-empty-col-key={col.key}
                        onClick={() => {
                          setEmptyAnchorColKey(col.key);
                          gridRootRef.current?.focus();
                        }}
                        className={`px-3 py-3 border-r border-slate-100 whitespace-nowrap cursor-cell ${
                          isTarget
                            ? 'bg-blue-50 ring-1 ring-inset ring-blue-400 text-blue-700'
                            : 'hover:bg-slate-50 text-slate-400'
                        }`}
                      >
                        {isTarget ? (
                          <span className="text-[11px] font-medium">Klik &amp; Ctrl+V di sini</span>
                        ) : idx === 0 ? (
                          <span className="text-[11px]">Target paste</span>
                        ) : (
                          <span className="text-[11px]">&nbsp;</span>
                        )}
                      </td>
                    );
                  })}
                  {colRightPad > 0 && (
                    <td aria-hidden="true" style={{ width: colRightPad, minWidth: colRightPad, padding: 0, border: 0 }} />
                  )}
                  {showTrailingExtra && extraColumnHeader && (
                    <td className="px-3 py-3 whitespace-nowrap text-slate-300">—</td>
                  )}
                </tr>
              )}
              {(() => {
                if (visibleRows.length === 0) return null;
                const useVirtual = visibleRows.length > VIRTUAL_THRESHOLD;
                const startIdx = useVirtual ? Math.min(virtWindow.start, visibleRows.length) : 0;
                const endIdx = useVirtual
                  ? Math.min(Math.max(virtWindow.end, startIdx), visibleRows.length)
                  : visibleRows.length;
                const topPad = useVirtual ? startIdx * rowHeight : 0;
                const bottomPad = useVirtual ? (visibleRows.length - endIdx) * rowHeight : 0;
                const totalColSpan =
                  2 +
                  renderedColumns.length +
                  (colLeftPad > 0 ? 1 : 0) +
                  (colRightPad > 0 ? 1 : 0) +
                  (showTrailingExtra && extraColumnHeader ? 1 : 0);
                const activeCoord = focusCell ?? anchorCell;

                const renderedRows: React.ReactNode[] = [];
                if (topPad > 0) {
                  renderedRows.push(
                    <tr key="__virt-top" aria-hidden="true">
                      <td colSpan={totalColSpan} style={{ height: topPad, padding: 0, border: 0 }} />
                    </tr>
                  );
                }

                for (let idx = startIdx; idx < endIdx; idx += 1) {
                  const rec = visibleRows[idx];
                  const inSelectedBand =
                    selectionBounds !== null &&
                    idx >= selectionBounds.minRow &&
                    idx <= selectionBounds.maxRow;
                  const focusColIdx =
                    activeCoord?.rowId === rec.id
                      ? colIndexByKey.get(activeCoord.colKey) ?? -1
                      : -1;
                  const isRowEditing = editingCell?.rowId === rec.id;
                  renderedRows.push(
                    <MemoGridRow
                      key={rec.id}
                      rec={rec}
                      title={title}
                      rowIdx={idx}
                      displayRowNo={pagination.startIndex + idx}
                      rowChecked={selectedRowIds.has(rec.id)}
                      rowHeightClass={rowHeightClass}
                      stickyCellPad={stickyCellPad}
                      colMetas={renderedColMetas}
                      colStart={renderedColStart}
                      leftPad={colLeftPad}
                      rightPad={colRightPad}
                      duplicateValuesByCol={duplicateValuesByCol}
                      selMinCol={inSelectedBand ? selectionBounds.minCol : -1}
                      selMaxCol={inSelectedBand ? selectionBounds.maxCol : -1}
                      focusColIdx={focusColIdx}
                      editColKey={isRowEditing ? editingCell.colKey : null}
                      editInitialValue={isRowEditing ? editingCell.initialValue : undefined}
                      editMode={isRowEditing ? editingCell.editMode : 'caret'}
                      docLinkColKey={docLinkColKey}
                      onClickDocLink={onClickDocLink}
                      extraColumnHeader={showTrailingExtra ? extraColumnHeader : undefined}
                      renderExtraCell={renderExtraCell}
                      onToggleRow={toggleRowSelection}
                      onCommitEdit={commitInlineEdit}
                      onCancelEdit={cancelEditing}
                    />
                  );
                }

                if (bottomPad > 0) {
                  renderedRows.push(
                    <tr key="__virt-bottom" aria-hidden="true">
                      <td colSpan={totalColSpan} style={{ height: bottomPad, padding: 0, border: 0 }} />
                    </tr>
                  );
                }

                return renderedRows;
              })()}
            </tbody>
          </table>
        </div>
        {visibleRows.length === 0 && (
          <div className="flex-1 flex flex-col items-center justify-center py-12 px-6 text-center border-t border-neutral-200/80 bg-[var(--surface-panel)]">
            <p className="text-sm font-semibold text-neutral-900">{emptyTitle}</p>
            <p className="text-xs text-neutral-500 mt-1.5 max-w-md mx-auto leading-relaxed">
              {emptyDescription}
            </p>
            {!hideEmptyActions && (
              <div className="mt-4 flex flex-wrap items-center justify-center gap-2">
                <button
                  type="button"
                  onClick={onOpenImport}
                  className="saas-btn-secondary inline-flex items-center gap-1.5 h-8 px-3 rounded-md text-xs font-medium whitespace-nowrap"
                >
                  <Upload className="w-3.5 h-3.5 text-neutral-500" />
                  Import / Paste Data
                </button>
                <button
                  type="button"
                  onClick={onRestoreDemo}
                  className="saas-btn-primary inline-flex items-center gap-1.5 h-8 px-3.5 rounded-md text-xs font-medium whitespace-nowrap"
                >
                  Muat Data Contoh
                </button>
              </div>
            )}
          </div>
        )}

        {/* Integrated Minimalist Pagination Footer */}
        <div className="shrink-0 flex flex-wrap items-center justify-between gap-2.5 px-4 sm:px-6 py-3 border-t border-[var(--border-hairline)] bg-[var(--surface-panel)] text-[13px] text-neutral-600">
          <div className="flex items-center gap-2.5">
            <span className="text-[13px] text-neutral-500">Baris per halaman</span>
            <select
              value={pageSize}
              onChange={(e) => setPageSize(Number(e.target.value))}
              aria-label="Baris per halaman"
              className="saas-input px-2 py-1 rounded-md font-mono text-[13px]"
            >
              <option value={25}>25</option>
              <option value={50}>50</option>
              <option value={100}>100</option>
              <option value={250}>250</option>
              <option value={500}>500</option>
            </select>
            <span className="text-[13px] text-neutral-500 font-mono tabular-nums">
              Menampilkan {pagination.startIndex}–{pagination.endIndex} dari{' '}
              {filteredRows.length.toLocaleString('id-ID')}
            </span>
          </div>

          <div className="flex items-center gap-1.5">
            <button
              type="button"
              disabled={pagination.currentPage <= 1}
              onClick={() => setPage((p) => Math.max(1, p - 1))}
              aria-label="Halaman sebelumnya"
              className="saas-btn-secondary h-9 w-9 inline-flex items-center justify-center rounded-md disabled:opacity-40"
            >
              <ChevronLeft className="w-4 h-4" />
            </button>
            <span className="font-mono tabular-nums text-[13px] font-medium text-neutral-700 px-2">
              {pagination.currentPage} / {pagination.totalPages}
            </span>
            <button
              type="button"
              disabled={pagination.currentPage >= pagination.totalPages}
              onClick={() => setPage((p) => Math.min(pagination.totalPages, p + 1))}
              aria-label="Halaman berikutnya"
              className="saas-btn-secondary h-9 w-9 inline-flex items-center justify-center rounded-md disabled:opacity-40"
            >
              <ChevronRight className="w-4 h-4" />
            </button>
          </div>
        </div>
      </div>
    </div>
  );
}
