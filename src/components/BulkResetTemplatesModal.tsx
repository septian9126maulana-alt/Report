import React, { useEffect, useMemo, useState } from 'react';
import {
  AlertCircle,
  AlertTriangle,
  CheckCircle2,
  Loader2,
  Trash2,
  X,
} from 'lucide-react';
import type { CustomNavItemOverride, CustomTableDef } from '../types/customization';
import {
  buildImportTargetCatalog,
  type CurrentTemplateRowCounts,
  type ImportTargetId,
  type ImportTargetOption,
} from '../utils/multiSheetImport';

export interface BulkResetHandlers {
  resetItrTable: (action: 'empty' | 'restore') => Promise<void>;
  resetItrGpsTable: (action: 'empty' | 'restore') => Promise<void>;
  resetItrReportTable: (action: 'empty' | 'restore') => Promise<void>;
  resetItrReportGpsTable: (action: 'empty' | 'restore') => Promise<void>;
  resetSoReportTable: (action: 'empty' | 'restore') => Promise<void>;
  resetSoGpsReportTable: (action: 'empty' | 'restore') => Promise<void>;
  resetSoWholesaleYunaTable: (action: 'empty' | 'restore') => Promise<void>;
  resetSoWholesaleGpsTable: (action: 'empty' | 'restore') => Promise<void>;
  resetIntercompanyTable: (action: 'empty' | 'restore') => Promise<void>;
  resetItrListTable: (action: 'empty' | 'restore') => Promise<void>;
  resetStoresTable: (action: 'empty' | 'restore') => Promise<void>;
  resetCustomTableRows: (tableId: string) => Promise<void>;
}

export interface BulkResetTemplatesModalProps {
  open: boolean;
  onClose: () => void;
  handlers: BulkResetHandlers;
  currentCounts: CurrentTemplateRowCounts;
  customTables: CustomTableDef[];
  navOverrides: Record<string, CustomNavItemOverride>;
  onNotify: (msg: string) => void;
}

type ItemResetStatus = 'idle' | 'running' | 'done' | 'error';

export const BulkResetTemplatesModal: React.FC<BulkResetTemplatesModalProps> = ({
  open,
  onClose,
  handlers,
  currentCounts,
  customTables,
  navOverrides,
  onNotify,
}) => {
  const catalog = useMemo(
    () => buildImportTargetCatalog(customTables, navOverrides),
    [customTables, navOverrides]
  );

  const groupedCatalog = useMemo(() => {
    const map = new Map<string, ImportTargetOption[]>();
    for (const item of catalog) {
      const list = map.get(item.group) ?? [];
      list.push(item);
      map.set(item.group, list);
    }
    return Array.from(map.entries());
  }, [catalog]);

  const [selectedIds, setSelectedIds] = useState<Set<ImportTargetId>>(() => new Set());
  const [confirming, setConfirming] = useState(false);
  const [running, setRunning] = useState(false);
  const [progress, setProgress] = useState<{ done: number; total: number } | null>(null);
  const [itemStatus, setItemStatus] = useState<Partial<Record<ImportTargetId, ItemResetStatus>>>(
    {}
  );
  const [errorMessage, setErrorMessage] = useState<string | null>(null);

  // Initialize selection to all templates each time modal opens
  useEffect(() => {
    if (!open) return;
    setSelectedIds(new Set(catalog.map((c) => c.id)));
    setConfirming(false);
    setRunning(false);
    setProgress(null);
    setItemStatus({});
    setErrorMessage(null);
  }, [open, catalog]);

  // Close on Escape when not actively running
  useEffect(() => {
    if (!open) return;
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape' && !running) {
        onClose();
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [open, running, onClose]);

  if (!open) return null;

  const getRowCount = (id: ImportTargetId): number => {
    if (id.startsWith('custom:')) {
      return customTables.find((t) => t.id === id)?.rows.length ?? 0;
    }
    return currentCounts[id as keyof CurrentTemplateRowCounts] ?? 0;
  };

  const toggleId = (id: ImportTargetId) => {
    if (running) return;
    setConfirming(false);
    setSelectedIds((prev) => {
      const next = new Set(prev);
      if (next.has(id)) next.delete(id);
      else next.add(id);
      return next;
    });
  };

  const selectAll = () => {
    if (running) return;
    setConfirming(false);
    setSelectedIds(new Set(catalog.map((c) => c.id)));
  };

  const selectAllExceptStore = () => {
    if (running) return;
    setConfirming(false);
    setSelectedIds(new Set(catalog.filter((c) => c.id !== 'store-name').map((c) => c.id)));
  };

  const selectOnlyNonEmpty = () => {
    if (running) return;
    setConfirming(false);
    setSelectedIds(new Set(catalog.filter((c) => getRowCount(c.id) > 0).map((c) => c.id)));
  };

  const clearSelection = () => {
    if (running) return;
    setConfirming(false);
    setSelectedIds(new Set());
  };

  const selectedList = catalog.filter((c) => selectedIds.has(c.id));
  const totalSelectedRows = selectedList.reduce((sum, item) => sum + getRowCount(item.id), 0);

  const resetSingleTarget = async (id: ImportTargetId): Promise<void> => {
    if (id.startsWith('custom:')) {
      await handlers.resetCustomTableRows(id);
      return;
    }
    switch (id) {
      case 'itr':
        await handlers.resetItrTable('empty');
        break;
      case 'itr-gps':
        await handlers.resetItrGpsTable('empty');
        break;
      case 'report':
        await handlers.resetItrReportTable('empty');
        break;
      case 'report-gps':
        await handlers.resetItrReportGpsTable('empty');
        break;
      case 'so':
        await handlers.resetSoReportTable('empty');
        break;
      case 'so-gps':
        await handlers.resetSoGpsReportTable('empty');
        break;
      case 'so-wholesale-yuna':
        await handlers.resetSoWholesaleYunaTable('empty');
        break;
      case 'so-wholesale-gps':
        await handlers.resetSoWholesaleGpsTable('empty');
        break;
      case 'intercompany':
        await handlers.resetIntercompanyTable('empty');
        break;
      case 'so-itr-list':
        await handlers.resetItrListTable('empty');
        break;
      case 'store-name':
        await handlers.resetStoresTable('empty');
        break;
    }
  };

  const executeBulkReset = async () => {
    if (selectedList.length === 0 || running) return;
    setRunning(true);
    setConfirming(false);
    setErrorMessage(null);
    setProgress({ done: 0, total: selectedList.length });

    let succeeded = 0;
    let failed = 0;
    const clearedRowsSnapshot = totalSelectedRows;

    for (let i = 0; i < selectedList.length; i += 1) {
      const target = selectedList[i];
      setItemStatus((prev) => ({ ...prev, [target.id]: 'running' }));
      try {
        await resetSingleTarget(target.id);
        succeeded += 1;
        setItemStatus((prev) => ({ ...prev, [target.id]: 'done' }));
      } catch (err) {
        failed += 1;
        setItemStatus((prev) => ({ ...prev, [target.id]: 'error' }));
        setErrorMessage(
          err instanceof Error ? err.message : `Gagal mengosongkan ${target.displayLabel}.`
        );
      }
      setProgress({ done: i + 1, total: selectedList.length });
    }

    setRunning(false);

    if (failed === 0) {
      onNotify(
        `Berhasil mereset kosong ${succeeded} template (${clearedRowsSnapshot.toLocaleString('id-ID')} baris dibersihkan).`
      );
      onClose();
    } else {
      onNotify(
        `${succeeded} template berhasil dikosongkan, ${failed} template gagal diproses.`
      );
    }
  };

  return (
    <div
      role="dialog"
      aria-modal="true"
      aria-labelledby="bulk-reset-title"
      data-testid="bulk-reset-modal"
      className="fixed inset-0 z-50 flex items-center justify-center bg-neutral-950/40 backdrop-blur-[1.5px] p-4"
      onClick={() => {
        if (!running) onClose();
      }}
    >
      <div
        className="w-full max-w-xl bg-white border border-neutral-200 rounded-xl shadow-2xl overflow-hidden flex flex-col max-h-[88vh]"
        onClick={(e) => e.stopPropagation()}
      >
        {/* Header */}
        <div className="px-5 py-3.5 border-b border-neutral-200/80 bg-[var(--surface-panel)] flex items-center justify-between gap-3 shrink-0">
          <div className="flex items-center gap-2.5 min-w-0">
            <div className="w-8 h-8 rounded-lg bg-rose-50 border border-rose-200/80 text-rose-600 flex items-center justify-center shrink-0">
              <Trash2 className="w-4 h-4" />
            </div>
            <div className="min-w-0">
              <h2
                id="bulk-reset-title"
                className="text-[14.5px] font-semibold text-neutral-900 leading-tight"
              >
                Reset Kosong Masal Template
              </h2>
              <p className="text-[12px] text-neutral-500 mt-0.5">
                Pilih template yang ingin dikosongkan datanya sekaligus.
              </p>
            </div>
          </div>

          <button
            type="button"
            disabled={running}
            onClick={onClose}
            aria-label="Tutup dialog"
            className="p-1.5 rounded-md text-neutral-400 hover:text-neutral-800 hover:bg-neutral-100 transition-colors disabled:opacity-40"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        {/* Quick Preset Strip */}
        <div className="px-5 py-2.5 border-b border-neutral-200/80 bg-white flex flex-wrap items-center gap-x-3 gap-y-1.5 text-[12px] shrink-0">
          <span className="text-neutral-500 font-medium">Pilihan cepat:</span>
          <button
            type="button"
            data-testid="bulk-reset-select-all"
            disabled={running}
            onClick={selectAll}
            className="text-blue-600 hover:text-blue-800 font-medium disabled:opacity-40"
          >
            Pilih Semua ({catalog.length})
          </button>
          <span className="text-neutral-300">·</span>
          <button
            type="button"
            data-testid="bulk-reset-except-store"
            disabled={running}
            onClick={selectAllExceptStore}
            className="text-neutral-700 hover:text-neutral-950 font-medium disabled:opacity-40"
          >
            Semua Kecuali Store Name
          </button>
          <span className="text-neutral-300">·</span>
          <button
            type="button"
            data-testid="bulk-reset-non-empty"
            disabled={running}
            onClick={selectOnlyNonEmpty}
            className="text-neutral-700 hover:text-neutral-950 font-medium disabled:opacity-40"
          >
            Yang Berisi Data
          </button>
          <span className="text-neutral-300">·</span>
          <button
            type="button"
            data-testid="bulk-reset-clear-selection"
            disabled={running}
            onClick={clearSelection}
            className="text-neutral-500 hover:text-neutral-800 font-medium disabled:opacity-40"
          >
            Kosongkan Pilihan
          </button>
        </div>

        {/* Template Checklist */}
        <div className="flex-1 overflow-y-auto divide-y divide-neutral-200/70">
          {groupedCatalog.map(([groupName, items]) => (
            <div key={groupName}>
              <div className="px-5 py-1.5 bg-[#F8FAFC] border-b border-neutral-200/70 text-[11px] font-semibold uppercase tracking-wider text-neutral-500">
                {groupName}
              </div>
              <div className="divide-y divide-neutral-100">
                {items.map((item) => {
                  const checked = selectedIds.has(item.id);
                  const count = getRowCount(item.id);
                  const st = itemStatus[item.id] ?? 'idle';

                  return (
                    <label
                      key={item.id}
                      data-testid={`bulk-reset-item-${item.id}`}
                      className={`px-5 py-2.5 flex items-center justify-between gap-3 transition-colors select-none ${
                        running ? 'cursor-default' : 'cursor-pointer hover:bg-neutral-50/80'
                      }`}
                    >
                      <div className="flex items-center gap-3 min-w-0">
                        <input
                          type="checkbox"
                          checked={checked}
                          disabled={running}
                          onChange={() => toggleId(item.id)}
                          className="w-3.5 h-3.5 rounded border-neutral-300 text-rose-600 focus:ring-rose-600 disabled:opacity-50"
                        />
                        <span
                          className={`text-[13px] truncate ${
                            checked ? 'font-medium text-neutral-900' : 'text-neutral-500'
                          }`}
                        >
                          {item.displayLabel}
                        </span>
                      </div>

                      <div className="flex items-center gap-2.5 shrink-0">
                        {st === 'running' ? (
                          <span className="inline-flex items-center gap-1 text-[11.5px] text-rose-600 font-medium">
                            <Loader2 className="w-3.5 h-3.5 animate-spin" />
                            Mengosongkan...
                          </span>
                        ) : st === 'done' ? (
                          <span className="inline-flex items-center gap-1 text-[11.5px] text-emerald-700 font-medium">
                            <CheckCircle2 className="w-3.5 h-3.5" />
                            Kosong
                          </span>
                        ) : st === 'error' ? (
                          <span className="inline-flex items-center gap-1 text-[11.5px] text-rose-700 font-medium">
                            <AlertCircle className="w-3.5 h-3.5" />
                            Gagal
                          </span>
                        ) : (
                          <span
                            className={`text-[12px] font-mono tabular-nums ${
                              count > 0 ? 'text-neutral-700 font-medium' : 'text-neutral-400'
                            }`}
                          >
                            {count > 0 ? `${count.toLocaleString('id-ID')} baris` : '0 baris'}
                          </span>
                        )}
                      </div>
                    </label>
                  );
                })}
              </div>
            </div>
          ))}
        </div>

        {/* Info Note & Error */}
        <div className="px-5 py-2.5 bg-[var(--surface-panel)] border-t border-neutral-200/80 text-[11.5px] text-neutral-500 shrink-0">
          Template gabungan (<strong className="text-neutral-700">Report All</strong>,{' '}
          <strong className="text-neutral-700">Report All Open</strong> &amp;{' '}
          <strong className="text-neutral-700">Ringkasan Gudang</strong>) otomatis ikut kosong
          mengikuti template sumber yang direset.
        </div>

        {errorMessage && (
          <div
            role="alert"
            className="px-5 py-2 bg-rose-50 border-t border-rose-200/80 text-[12px] text-rose-800 flex items-center gap-2 shrink-0"
          >
            <AlertCircle className="w-3.5 h-3.5 text-rose-600 shrink-0" />
            <span>{errorMessage}</span>
          </div>
        )}

        {/* Footer Actions */}
        <div className="px-5 py-3 border-t border-neutral-200/80 bg-white flex flex-wrap items-center justify-between gap-3 shrink-0">
          <div className="text-[12px] text-neutral-600 font-mono tabular-nums">
            {running && progress ? (
              <span className="inline-flex items-center gap-1.5 text-rose-700 font-medium">
                <Loader2 className="w-3.5 h-3.5 animate-spin" />
                Mengosongkan {progress.done}/{progress.total} template...
              </span>
            ) : (
              <span>
                <strong className="text-neutral-900">{selectedList.length}</strong> template dipilih
                · <strong className="text-neutral-900">{totalSelectedRows.toLocaleString('id-ID')}</strong>{' '}
                baris
              </span>
            )}
          </div>

          <div className="flex items-center gap-2 shrink-0">
            {confirming ? (
              <>
                <span className="inline-flex items-center gap-1 text-[12px] font-medium text-rose-700 mr-1">
                  <AlertTriangle className="w-3.5 h-3.5 shrink-0" />
                  Yakin kosongkan?
                </span>
                <button
                  type="button"
                  disabled={running}
                  onClick={() => setConfirming(false)}
                  className="h-8 px-3 rounded-md border border-neutral-200 bg-white text-[12px] font-medium text-neutral-700 hover:bg-neutral-50 transition-colors"
                >
                  Batal
                </button>
                <button
                  type="button"
                  data-testid="bulk-reset-confirm-btn"
                  disabled={running || selectedList.length === 0}
                  onClick={() => void executeBulkReset()}
                  className="h-8 px-3.5 rounded-md bg-rose-600 text-white text-[12px] font-medium hover:bg-rose-700 transition-colors inline-flex items-center gap-1.5 whitespace-nowrap disabled:opacity-50"
                >
                  <Trash2 className="w-3.5 h-3.5" />
                  <span>Ya, Kosongkan ({selectedList.length})</span>
                </button>
              </>
            ) : (
              <>
                <button
                  type="button"
                  disabled={running}
                  onClick={onClose}
                  className="h-8 px-3 rounded-md border border-neutral-200 bg-white text-[12px] font-medium text-neutral-700 hover:bg-neutral-50 transition-colors disabled:opacity-40"
                >
                  Tutup
                </button>
                <button
                  type="button"
                  data-testid="bulk-reset-trigger-btn"
                  disabled={running || selectedList.length === 0}
                  onClick={() => setConfirming(true)}
                  className="h-8 px-3.5 rounded-md bg-rose-600 text-white text-[12px] font-medium hover:bg-rose-700 transition-colors inline-flex items-center gap-1.5 whitespace-nowrap disabled:opacity-40"
                >
                  <Trash2 className="w-3.5 h-3.5" />
                  <span>Reset Kosong ({selectedList.length} Template)</span>
                </button>
              </>
            )}
          </div>
        </div>
      </div>
    </div>
  );
};
