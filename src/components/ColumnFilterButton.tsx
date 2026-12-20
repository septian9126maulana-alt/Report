import React, {
  startTransition,
  useCallback,
  useDeferredValue,
  useEffect,
  useLayoutEffect,
  useMemo,
  useRef,
  useState,
} from 'react';
import { createPortal } from 'react-dom';
import { Check, Filter, Search, X } from 'lucide-react';
import type { ColumnFilterValue, DateFilterMode } from '../types/transfer';
import {
  EMPTY_CELL_TOKEN,
  getColumnBucketIndex,
  isDateColumnKey,
  parseFilterSearchTerms,
  searchColumnBuckets,
  type ColumnBucketIndex,
  type IndexedFilterBucket,
} from '../utils/dateFilter';

interface ColumnFilterButtonProps<T> {
  colKey: keyof T & string;
  colLabel: string;
  colType?: string;
  rows: T[];
  value?: ColumnFilterValue;
  onChange: (colKey: keyof T & string, next: ColumnFilterValue | undefined) => void;
}

const EMPTY_INDEX: ColumnBucketIndex = {
  buckets: [],
  totalRows: 0,
  exactByLower: new Map(),
};

const INITIAL_VISIBLE_LIMIT = 120;
const POPOVER_WIDTH = 288;
const POPOVER_ESTIMATED_HEIGHT = 360;

function renderHighlightedLabel(label: string, terms: string[]): React.ReactNode {
  if (terms.length === 0) return label;
  const lower = label.toLowerCase();
  for (let i = 0; i < terms.length; i += 1) {
    const term = terms[i];
    if (!term) continue;
    const idx = lower.indexOf(term);
    if (idx >= 0) {
      return (
        <>
          {label.slice(0, idx)}
          <mark className="bg-indigo-100 text-indigo-900 rounded-xs px-0.5 font-semibold">
            {label.slice(idx, idx + term.length)}
          </mark>
          {label.slice(idx + term.length)}
        </>
      );
    }
  }
  return label;
}

function ColumnFilterButtonInner<T extends Record<string, unknown>>({
  colKey,
  colLabel,
  colType,
  rows,
  value,
  onChange,
}: ColumnFilterButtonProps<T>) {
  const [open, setOpen] = useState(false);
  const [query, setQuery] = useState(value?.searchQuery ?? '');
  const [showAllBuckets, setShowAllBuckets] = useState(false);
  const [activeIdx, setActiveIdx] = useState(-1);
  const [popoverPos, setPopoverPos] = useState<{ top: number; left: number } | null>(null);

  const deferredQuery = useDeferredValue(query);
  const triggerRef = useRef<HTMLButtonElement>(null);
  const popoverRef = useRef<HTMLDivElement>(null);
  const inputRef = useRef<HTMLInputElement>(null);
  const liveTimerRef = useRef<number | null>(null);

  const isDateCol = colType === 'date' || isDateColumnKey(colKey, colLabel);
  const [mode, setMode] = useState<DateFilterMode>(value?.mode ?? 'date');
  const activeMode: DateFilterMode = isDateCol ? mode : 'date';

  useEffect(() => {
    if (value?.mode) setMode(value.mode);
  }, [value?.mode]);

  // Keep search input synced when filter is reset externally or reopened
  useEffect(() => {
    if (!open) {
      setQuery(value?.searchQuery ?? '');
      setShowAllBuckets(false);
      setActiveIdx(-1);
    }
  }, [open, value?.searchQuery]);

  // Clean up pending debounce timer on unmount
  useEffect(() => {
    return () => {
      if (liveTimerRef.current !== null) {
        window.clearTimeout(liveTimerRef.current);
      }
    };
  }, []);

  // Compute viewport-safe fixed portal coordinates so the popover is NEVER clipped by overflow-auto tables
  const updatePopoverPosition = useCallback(() => {
    const btn = triggerRef.current;
    if (!btn) return;
    const rect = btn.getBoundingClientRect();
    const vw = window.innerWidth;
    const vh = window.innerHeight;
    const margin = 8;

    let left = rect.right - POPOVER_WIDTH;
    if (left < margin) left = Math.max(margin, rect.left);
    if (left + POPOVER_WIDTH > vw - margin) {
      left = Math.max(margin, vw - POPOVER_WIDTH - margin);
    }

    const spaceBelow = vh - rect.bottom - margin;
    const spaceAbove = rect.top - margin;
    let top = rect.bottom + 6;
    if (spaceBelow < 260 && spaceAbove > spaceBelow) {
      const actualH = popoverRef.current?.offsetHeight || POPOVER_ESTIMATED_HEIGHT;
      top = Math.max(margin, rect.top - actualH - 6);
    }

    setPopoverPos({ top, left });
  }, []);

  useLayoutEffect(() => {
    if (!open) {
      setPopoverPos(null);
      return;
    }
    updatePopoverPosition();
    // Auto-focus & select existing search text so user can immediately overwrite with a new query
    requestAnimationFrame(() => {
      const el = inputRef.current;
      if (el) {
        el.focus();
        if (el.value) el.select();
      }
    });
  }, [open, updatePopoverPosition]);

  useEffect(() => {
    if (!open) return;
    const handleOutside = (e: MouseEvent) => {
      const target = e.target as Node;
      if (
        triggerRef.current?.contains(target) ||
        popoverRef.current?.contains(target)
      ) {
        return;
      }
      setOpen(false);
    };
    const handleReposition = () => updatePopoverPosition();
    document.addEventListener('mousedown', handleOutside);
    window.addEventListener('resize', handleReposition);
    window.addEventListener('scroll', handleReposition, true);
    return () => {
      document.removeEventListener('mousedown', handleOutside);
      window.removeEventListener('resize', handleReposition);
      window.removeEventListener('scroll', handleReposition, true);
    };
  }, [open, updatePopoverPosition]);

  // Cached per (rows reference, colKey, activeMode): ~10-25ms first open on 77k rows, 0ms thereafter
  const bucketIndex = useMemo(() => {
    if (!open) return EMPTY_INDEX;
    return getColumnBucketIndex(rows, colKey, activeMode);
  }, [open, rows, colKey, activeMode]);

  const searchResult = useMemo(() => {
    if (!open) return { matches: [] as IndexedFilterBucket[], matchedRowCount: 0, exactMatch: null };
    return searchColumnBuckets(bucketIndex, deferredQuery);
  }, [open, bucketIndex, deferredQuery]);

  const highlightTerms = useMemo(
    () => parseFilterSearchTerms(deferredQuery),
    [deferredQuery]
  );

  const visibleBuckets = useMemo(() => {
    if (!open) return [] as IndexedFilterBucket[];
    if (showAllBuckets || searchResult.matches.length <= INITIAL_VISIBLE_LIMIT) {
      return searchResult.matches;
    }
    return searchResult.matches.slice(0, INITIAL_VISIBLE_LIMIT);
  }, [open, showAllBuckets, searchResult.matches]);

  // O(1) membership check without ever building a 50,000-entry Set on unfiltered columns!
  const selectedSet = useMemo(
    () => (value && !value.searchQuery && !value.excluded ? new Set(value.selected) : null),
    [value]
  );
  const excludedSet = useMemo(
    () => (value?.excluded && value.excluded.length > 0 ? new Set(value.excluded) : null),
    [value]
  );
  const isSearchFilterActive = Boolean(value?.searchQuery && value.searchQuery.trim().length > 0);
  const isFiltered = Boolean(value);

  const isBucketChecked = useCallback(
    (key: string): boolean => {
      if (!value) return true;
      if (isSearchFilterActive) return true; // All matching items in live search are actively displayed
      if (excludedSet) return !excludedSet.has(key);
      return selectedSet ? selectedSet.has(key) : false;
    },
    [value, isSearchFilterActive, excludedSet, selectedSet]
  );

  // Immediately applies live search filter to the table as the user types or pastes
  const commitLiveSearch = useCallback(
    (rawText: string, immediate = false) => {
      if (liveTimerRef.current !== null) {
        window.clearTimeout(liveTimerRef.current);
        liveTimerRef.current = null;
      }
      const trimmed = rawText.trim();
      const apply = () => {
        startTransition(() => {
          if (!trimmed) {
            onChange(colKey, undefined);
          } else {
            onChange(colKey, {
              mode: activeMode,
              selected: [],
              searchQuery: trimmed,
            });
          }
        });
      };

      if (immediate || !trimmed) {
        apply();
      } else {
        liveTimerRef.current = window.setTimeout(() => {
          liveTimerRef.current = null;
          apply();
        }, 45);
      }
    },
    [colKey, activeMode, onChange]
  );

  const handleQueryChange = (nextVal: string) => {
    setQuery(nextVal);
    setActiveIdx(-1);
    setShowAllBuckets(false);
    commitLiveSearch(nextVal, false);
  };

  const handleQueryPaste = (e: React.ClipboardEvent<HTMLInputElement>) => {
    const pasted = e.clipboardData.getData('text');
    if (!pasted) return;
    const input = e.currentTarget;
    const start = input.selectionStart ?? query.length;
    const end = input.selectionEnd ?? query.length;
    const nextVal = `${query.slice(0, start)}${pasted}${query.slice(end)}`;
    e.preventDefault();
    setQuery(nextVal);
    setActiveIdx(-1);
    setShowAllBuckets(false);
    // 0ms immediate filter on paste!
    commitLiveSearch(nextVal, true);
  };

  // 1-Click Solo Select: clicking any value immediately filters the table to ONLY that value and closes!
  const handleOneClickSelect = useCallback(
    (bucket: IndexedFilterBucket) => {
      if (liveTimerRef.current !== null) {
        window.clearTimeout(liveTimerRef.current);
        liveTimerRef.current = null;
      }
      setQuery('');
      onChange(colKey, {
        mode: activeMode,
        selected: [bucket.key],
      });
      setOpen(false);
    },
    [colKey, activeMode, onChange]
  );

  // Multi-select checkbox toggle (O(1) excluded mode when unchecking from unfiltered 77k-row table!)
  const handleToggleCheckbox = useCallback(
    (key: string) => {
      if (liveTimerRef.current !== null) {
        window.clearTimeout(liveTimerRef.current);
        liveTimerRef.current = null;
      }

      if (!value) {
        // Unchecking 1 item from all -> store only 1 excluded item (O(1) instead of 50,000 selected keys!)
        if (bucketIndex.buckets.length <= 1) {
          onChange(colKey, { mode: activeMode, selected: [] });
        } else {
          onChange(colKey, { mode: activeMode, selected: [], excluded: [key] });
        }
        return;
      }

      if (isSearchFilterActive) {
        // Convert live search matches into explicit multi-select without the toggled item
        const nextSelected: string[] = [];
        for (let i = 0; i < searchResult.matches.length; i += 1) {
          const mk = searchResult.matches[i].key;
          if (mk !== key) nextSelected.push(mk);
        }
        setQuery('');
        onChange(colKey, { mode: activeMode, selected: nextSelected });
        return;
      }

      if (excludedSet) {
        const nextExcluded = new Set(excludedSet);
        if (nextExcluded.has(key)) nextExcluded.delete(key);
        else nextExcluded.add(key);

        if (nextExcluded.size === 0) {
          onChange(colKey, undefined);
        } else if (nextExcluded.size >= bucketIndex.buckets.length) {
          onChange(colKey, { mode: activeMode, selected: [] });
        } else {
          onChange(colKey, {
            mode: activeMode,
            selected: [],
            excluded: Array.from(nextExcluded),
          });
        }
        return;
      }

      const nextSelected = new Set(value.selected);
      if (nextSelected.has(key)) nextSelected.delete(key);
      else nextSelected.add(key);

      if (nextSelected.size >= bucketIndex.buckets.length) {
        onChange(colKey, undefined);
      } else {
        onChange(colKey, { mode: activeMode, selected: Array.from(nextSelected) });
      }
    },
    [
      value,
      isSearchFilterActive,
      excludedSet,
      bucketIndex.buckets.length,
      searchResult.matches,
      colKey,
      activeMode,
      onChange,
    ]
  );

  const handleSelectAll = () => {
    if (liveTimerRef.current !== null) {
      window.clearTimeout(liveTimerRef.current);
      liveTimerRef.current = null;
    }
    const trimmed = query.trim();
    if (!trimmed) {
      onChange(colKey, undefined);
      return;
    }
    if (searchResult.matches.length >= bucketIndex.buckets.length) {
      setQuery('');
      onChange(colKey, undefined);
      return;
    }
    // Keep live searchQuery filter active for large match sets, or pin exact selected keys for compact sets
    if (searchResult.matches.length <= 200) {
      onChange(colKey, {
        mode: activeMode,
        selected: searchResult.matches.map((b) => b.key),
      });
    } else {
      onChange(colKey, {
        mode: activeMode,
        selected: [],
        searchQuery: trimmed,
      });
    }
  };

  const handleClearAll = () => {
    if (liveTimerRef.current !== null) {
      window.clearTimeout(liveTimerRef.current);
      liveTimerRef.current = null;
    }
    setQuery('');
    onChange(colKey, { mode: activeMode, selected: [] });
  };

  const handleResetColumn = () => {
    if (liveTimerRef.current !== null) {
      window.clearTimeout(liveTimerRef.current);
      liveTimerRef.current = null;
    }
    setQuery('');
    onChange(colKey, undefined);
    setOpen(false);
  };

  const handleModeSwitch = (nextMode: DateFilterMode) => {
    setMode(nextMode);
    setQuery('');
    if (value) {
      onChange(colKey, undefined);
    }
  };

  const handleInputKeyDown = (e: React.KeyboardEvent<HTMLInputElement>) => {
    if (e.key === 'Escape') {
      e.preventDefault();
      setOpen(false);
      return;
    }
    if (e.key === 'ArrowDown') {
      e.preventDefault();
      if (visibleBuckets.length > 0) {
        setActiveIdx((prev) => (prev + 1 < visibleBuckets.length ? prev + 1 : 0));
      }
      return;
    }
    if (e.key === 'ArrowUp') {
      e.preventDefault();
      if (visibleBuckets.length > 0) {
        setActiveIdx((prev) => (prev > 0 ? prev - 1 : visibleBuckets.length - 1));
      }
      return;
    }
    if (e.key === 'Enter') {
      e.preventDefault();
      if (activeIdx >= 0 && activeIdx < visibleBuckets.length) {
        handleOneClickSelect(visibleBuckets[activeIdx]);
        return;
      }
      const trimmed = query.trim();
      if (!trimmed) {
        setOpen(false);
        return;
      }
      // Compute fresh exact search immediately in case deferredQuery hasn't flushed yet
      const instantRes = searchColumnBuckets(bucketIndex, trimmed);
      if (instantRes.exactMatch && instantRes.matches.length === 1) {
        handleOneClickSelect(instantRes.exactMatch);
      } else if (instantRes.matches.length === 1) {
        handleOneClickSelect(instantRes.matches[0]);
      } else {
        commitLiveSearch(trimmed, true);
        setOpen(false);
      }
    }
  };

  const activeFilterTooltip = value?.searchQuery
    ? `Filter aktif: "${value.searchQuery}"`
    : value?.excluded?.length
      ? `Filter aktif (${value.excluded.length} disembunyikan)`
      : value
        ? `Filter aktif (${value.selected.length} dipilih)`
        : `Filter kolom ${colLabel}`;

  const popoverNode =
    open && popoverPos
      ? createPortal(
          <div
            ref={popoverRef}
            data-column-filter-popover={colKey}
            onMouseDown={(e) => e.stopPropagation()}
            onClick={(e) => e.stopPropagation()}
            style={{
              position: 'fixed',
              top: popoverPos.top,
              left: popoverPos.left,
              width: POPOVER_WIDTH,
            }}
            className="z-[9999] bg-white border border-slate-200/95 rounded-xl shadow-2xl p-3 font-normal text-left text-[12px] text-slate-800"
          >
            <div className="flex items-center justify-between gap-2 mb-2 pb-2 border-b border-slate-100">
              <div className="min-w-0">
                <span className="font-semibold text-slate-900 truncate block">
                  Filter: {colLabel}
                </span>
                <span className="text-[10.5px] text-slate-400 block">
                  Ketik untuk langsung tampil · Klik nilai untuk pilih cepat
                </span>
              </div>
              <button
                type="button"
                onClick={() => setOpen(false)}
                aria-label="Tutup filter kolom"
                className="w-6 h-6 inline-flex items-center justify-center rounded-md text-slate-400 hover:text-slate-700 hover:bg-slate-100 transition-colors shrink-0"
              >
                <X className="w-3.5 h-3.5" />
              </button>
            </div>

            {isDateCol && (
              <div className="grid grid-cols-3 gap-0.5 p-0.5 mb-2 rounded-lg bg-slate-100">
                {(
                  [
                    { id: 'date', label: 'Tanggal' },
                    { id: 'month', label: 'Per Bulan' },
                    { id: 'year', label: 'Per Tahun' },
                  ] as const
                ).map((tab) => (
                  <button
                    key={tab.id}
                    type="button"
                    onClick={() => handleModeSwitch(tab.id)}
                    className={`py-1 px-1.5 rounded-md text-[11px] font-medium transition-all ${
                      mode === tab.id
                        ? 'bg-white text-slate-900 shadow-2xs'
                        : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    {tab.label}
                  </button>
                ))}
              </div>
            )}

            <div className="relative mb-1.5">
              <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2 pointer-events-none" />
              <input
                ref={inputRef}
                type="text"
                value={query}
                onChange={(e) => handleQueryChange(e.target.value)}
                onPaste={handleQueryPaste}
                onKeyDown={handleInputKeyDown}
                placeholder="Ketik atau paste nilai..."
                aria-label={`Cari nilai pada kolom ${colLabel}`}
                className="saas-input w-full h-8 pl-8 pr-7 text-[12px] rounded-lg"
              />
              {query && (
                <button
                  type="button"
                  onClick={() => {
                    setQuery('');
                    setActiveIdx(-1);
                    commitLiveSearch('', true);
                    inputRef.current?.focus();
                  }}
                  aria-label="Hapus pencarian filter"
                  className="absolute right-1.5 top-1/2 -translate-y-1/2 w-5 h-5 inline-flex items-center justify-center rounded text-slate-400 hover:text-slate-700 hover:bg-slate-100"
                >
                  <X className="w-3 h-3" />
                </button>
              )}
            </div>

            {query.trim().length > 0 && (
              <div className="flex items-center justify-between gap-2 px-1 mb-1.5 text-[11px] text-indigo-700 bg-indigo-50/70 rounded-md py-1">
                <span className="truncate font-medium">
                  {searchResult.matches.length > 0
                    ? `${searchResult.matchedRowCount.toLocaleString('id-ID')} baris · ${searchResult.matches.length.toLocaleString('id-ID')} nilai cocok`
                    : 'Tidak ada nilai cocok'}
                </span>
                {searchResult.matches.length > 0 && (
                  <button
                    type="button"
                    onClick={() => setOpen(false)}
                    className="inline-flex items-center gap-0.5 text-[10.5px] font-semibold text-indigo-700 hover:text-indigo-900 shrink-0"
                  >
                    <Check className="w-3 h-3" />
                    Selesai
                  </button>
                )}
              </div>
            )}

            <div className="flex items-center justify-between text-[11.5px] mb-1.5 px-0.5">
              <button
                type="button"
                onClick={handleSelectAll}
                className="text-indigo-600 hover:text-indigo-700 hover:underline font-medium"
              >
                Pilih Semua
              </button>
              <button
                type="button"
                onClick={handleClearAll}
                className="text-slate-500 hover:text-rose-600 hover:underline font-medium"
              >
                Hapus Semua
              </button>
            </div>

            <div className="max-h-52 overflow-y-auto bg-white border border-slate-200/80 rounded-lg divide-y divide-slate-100">
              {visibleBuckets.length === 0 ? (
                <div className="py-5 text-center text-[11.5px] text-slate-400">
                  Tidak ada nilai cocok
                </div>
              ) : (
                <>
                  {visibleBuckets.map((b, idx) => {
                    const checked = isBucketChecked(b.key);
                    const isKbActive = idx === activeIdx;
                    return (
                      <div
                        key={b.key}
                        data-filter-item={b.key}
                        className={`group flex items-center justify-between gap-1.5 px-2 py-1.5 transition-colors ${
                          isKbActive
                            ? 'bg-indigo-50'
                            : 'hover:bg-indigo-50/60'
                        }`}
                      >
                        <input
                          type="checkbox"
                          checked={checked}
                          onChange={() => handleToggleCheckbox(b.key)}
                          aria-label={`Centang ${b.label}`}
                          className="rounded border-slate-300 accent-indigo-600 cursor-pointer shrink-0"
                        />
                        <button
                          type="button"
                          onClick={() => handleOneClickSelect(b)}
                          title={`Klik untuk tampilkan hanya "${b.label}" (${b.count} baris)`}
                          className="flex-1 min-w-0 flex items-center justify-between gap-2 text-left cursor-pointer"
                        >
                          <span
                            className={`truncate ${
                              b.key === EMPTY_CELL_TOKEN
                                ? 'italic text-slate-400'
                                : 'text-slate-700 group-hover:text-indigo-900'
                            }`}
                          >
                            {renderHighlightedLabel(b.label, highlightTerms)}
                          </span>
                          <span className="flex items-center gap-1.5 shrink-0">
                            <span className="hidden group-hover:inline text-[10px] font-semibold text-indigo-600">
                              Pilih
                            </span>
                            <span className="text-[11px] font-mono tabular-nums text-slate-400">
                              {b.count.toLocaleString('id-ID')}
                            </span>
                          </span>
                        </button>
                      </div>
                    );
                  })}
                  {!showAllBuckets && searchResult.matches.length > INITIAL_VISIBLE_LIMIT && (
                    <button
                      type="button"
                      onClick={() => setShowAllBuckets(true)}
                      className="w-full py-2 text-center text-[11.5px] text-indigo-600 hover:bg-indigo-50/50 font-medium"
                    >
                      Tampilkan semua ({searchResult.matches.length.toLocaleString('id-ID')} nilai)
                    </button>
                  )}
                </>
              )}
            </div>

            {isFiltered && (
              <button
                type="button"
                onClick={handleResetColumn}
                className="saas-btn-secondary mt-2.5 w-full h-8 rounded-lg hover:!border-rose-200 hover:!text-rose-700 text-[12px] font-medium"
              >
                Reset Filter Kolom Ini
              </button>
            )}
          </div>,
          document.body
        )
      : null;

  return (
    <div className="relative inline-flex items-center">
      <button
        ref={triggerRef}
        type="button"
        onClick={(e) => {
          e.stopPropagation();
          setOpen((v) => !v);
        }}
        title={activeFilterTooltip}
        aria-label={`Filter kolom ${colLabel}`}
        className={`p-1.5 rounded-md transition-colors shrink-0 ${
          isFiltered
            ? 'text-indigo-600 bg-indigo-50 hover:bg-indigo-100/80'
            : 'text-slate-400 hover:text-slate-700 hover:bg-slate-200/70'
        }`}
      >
        <Filter className="w-3.5 h-3.5" />
      </button>
      {popoverNode}
    </div>
  );
}

export const ColumnFilterButton = React.memo(
  ColumnFilterButtonInner
) as typeof ColumnFilterButtonInner;
