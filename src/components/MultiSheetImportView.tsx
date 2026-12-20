import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertCircle,
  ArrowUpRight,
  Check,
  CheckCircle2,
  ChevronDown,
  ChevronRight,
  Download,
  Eye,
  FileSpreadsheet,
  FolderUp,
  Loader2,
  Play,
  RotateCcw,
  Sparkles,
  Trash2,
  Upload,
} from 'lucide-react';
import type { ActiveTab } from '../types/transfer';
import type { CustomNavItemOverride, CustomTableDef } from '../types/customization';
import type { FastXlsxProgress } from '../utils/fastXlsxReader';
import {
  buildImportTargetCatalog,
  buildSampleMultiSheetWorkbookBytes,
  dispatchMappedRowsToTarget,
  mapSheetRowsForTarget,
  parseExcelWorkbookSheetsAsync,
  type CurrentTemplateRowCounts,
  type ImportTargetId,
  type ImportTargetOption,
  type MultiSheetImportHandlers,
  type ParsedExcelSheetSummary,
  type SheetMatchConfidence,
} from '../utils/multiSheetImport';
import type {
  MultiSheetWorkerRequest,
  MultiSheetWorkerResponse,
} from '../workers/multiSheetImport.worker';

export interface MultiSheetImportViewProps {
  handlers: MultiSheetImportHandlers;
  currentCounts: CurrentTemplateRowCounts;
  customTables: CustomTableDef[];
  navOverrides: Record<string, CustomNavItemOverride>;
  onNavigateToTab: (tab: ActiveTab) => void;
  onOpenBulkReset?: () => void;
  onNotify: (msg: string) => void;
}

type SheetImportState =
  | { status: 'idle' }
  | { status: 'importing' }
  | { status: 'success'; importedCount: number; targetId: ImportTargetId; mode: 'append' | 'replace' }
  | { status: 'skipped'; reason: string }
  | { status: 'error'; message: string };

interface SheetRowPlan {
  sheet: ParsedExcelSheetSummary;
  selected: boolean;
  targetId: ImportTargetId | '';
  isManualTarget: boolean;
  state: SheetImportState;
}

function formatFileSize(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}

function formatDurationMs(ms: number): string {
  if (ms < 1000) return `${Math.max(1, Math.round(ms))} ms`;
  return `${(ms / 1000).toFixed(1).replace('.', ',')} dtk`;
}

function yieldPaintFrame(): Promise<void> {
  return new Promise((resolve) => {
    if (typeof requestAnimationFrame === 'function') {
      requestAnimationFrame(() => resolve());
    } else {
      setTimeout(resolve, 0);
    }
  });
}

function confidenceLabel(
  confidence: SheetMatchConfidence | null,
  isManual: boolean
): { text: string; toneClass: string } {
  if (isManual) return { text: 'Dipilih Manual', toneClass: 'text-indigo-700' };
  if (confidence === 'exact') return { text: 'Cocok Persis', toneClass: 'text-emerald-700' };
  if (confidence === 'alias') return { text: 'Cocok Alias', toneClass: 'text-emerald-700' };
  if (confidence === 'fuzzy') return { text: 'Mirip', toneClass: 'text-amber-700' };
  return { text: 'Belum Cocok', toneClass: 'text-neutral-400' };
}

interface PendingWorkerRequest {
  resolve: (resp: MultiSheetWorkerResponse) => void;
  reject: (err: Error) => void;
  onProgress?: (progress: FastXlsxProgress) => void;
}

export const MultiSheetImportView: React.FC<MultiSheetImportViewProps> = ({
  handlers,
  currentCounts,
  customTables,
  navOverrides,
  onNavigateToTab,
  onOpenBulkReset,
  onNotify,
}) => {
  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const workerRef = useRef<Worker | null>(null);
  const workerReqIdRef = useRef<number>(0);
  const pendingReqRef = useRef<Map<number, PendingWorkerRequest>>(new Map());
  /** Fallback off-state raw sheet store only used when Web Worker is unavailable. */
  const fallbackSheetRowsRef = useRef<string[][][]>([]);

  const getWorker = useCallback((): Worker | null => {
    if (typeof Worker === 'undefined') return null;
    if (workerRef.current) return workerRef.current;
    try {
      const worker = new Worker(
        new URL('../workers/multiSheetImport.worker.ts', import.meta.url),
        { type: 'module' }
      );
      worker.onmessage = (event: MessageEvent<MultiSheetWorkerResponse>) => {
        const msg = event.data;
        const pending = pendingReqRef.current.get(msg.requestId);
        if (!pending) return;
        if (msg.type === 'progress') {
          pending.onProgress?.(msg.progress);
          return;
        }
        pendingReqRef.current.delete(msg.requestId);
        if (msg.type === 'error') {
          pending.reject(new Error(msg.message));
        } else {
          pending.resolve(msg);
        }
      };
      worker.onerror = (err) => {
        const error = new Error(err.message || 'Worker pembaca Excel mengalami gangguan.');
        for (const pending of pendingReqRef.current.values()) {
          pending.reject(error);
        }
        pendingReqRef.current.clear();
        workerRef.current?.terminate();
        workerRef.current = null;
      };
      workerRef.current = worker;
      return worker;
    } catch {
      return null;
    }
  }, []);

  useEffect(() => {
    return () => {
      workerRef.current?.terminate();
      workerRef.current = null;
      pendingReqRef.current.clear();
      fallbackSheetRowsRef.current = [];
    };
  }, []);

  const catalog = useMemo(
    () => buildImportTargetCatalog(customTables, navOverrides),
    [customTables, navOverrides]
  );

  const catalogById = useMemo(
    () => new Map<ImportTargetId, ImportTargetOption>(catalog.map((c) => [c.id, c])),
    [catalog]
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

  const [mode, setMode] = useState<'append' | 'replace'>('append');
  const [autoPasteOnUpload, setAutoPasteOnUpload] = useState<boolean>(true);
  const [dragActive, setDragActive] = useState(false);
  const [parsing, setParsing] = useState(false);
  const [parseProgress, setParseProgress] = useState<FastXlsxProgress | null>(null);
  const [parseError, setParseError] = useState<string | null>(null);

  const [fileMeta, setFileMeta] = useState<{
    name: string;
    size: number;
    parseElapsedMs: number;
  } | null>(null);
  const [plans, setPlans] = useState<SheetRowPlan[]>([]);
  const [expandedSheetIndex, setExpandedSheetIndex] = useState<number | null>(null);
  const [isImporting, setIsImporting] = useState(false);
  const [importProgress, setImportProgress] = useState<{ done: number; total: number } | null>(
    null
  );
  const [lastBatchSummary, setLastBatchSummary] = useState<{
    succeededSheets: number;
    totalRows: number;
    failedSheets: number;
    skippedSheets: number;
    elapsedMs: number;
  } | null>(null);
  const [showDirectory, setShowDirectory] = useState(false);

  const mapSheetAsync = useCallback(
    async (
      sheetIndex: number,
      targetId: ImportTargetId,
      startRowNo: number
    ): Promise<unknown[]> => {
      const worker = workerRef.current;
      if (worker) {
        const requestId = ++workerReqIdRef.current;
        const resp = await new Promise<MultiSheetWorkerResponse>((resolve, reject) => {
          pendingReqRef.current.set(requestId, { resolve, reject });
          const req: MultiSheetWorkerRequest = {
            type: 'map',
            requestId,
            sheetIndex,
            targetId,
            startRowNo,
            customTables,
          };
          worker.postMessage(req);
        });
        if (resp.type === 'mapped') return resp.records;
        return [];
      }
      const rows = fallbackSheetRowsRef.current[sheetIndex] ?? [];
      return mapSheetRowsForTarget(targetId, rows, startRowNo, customTables);
    },
    [customTables]
  );

  const runBatchImport = useCallback(
    async (sourcePlans: SheetRowPlan[], activeMode: 'append' | 'replace') => {
      const executable = sourcePlans
        .map((plan, idx) => ({ plan, idx }))
        .filter(({ plan }) => plan.selected && plan.targetId !== '' && plan.sheet.dataRowCount > 0);

      if (executable.length === 0) {
        onNotify('Tidak ada sheet terpilih dengan target template & baris data yang bisa diimpor.');
        return;
      }

      // Sort by executionOrder so Master Data (Store Name, List of SO/ITR) & Report sheets
      // populate BEFORE operational ITR/SO sheets for immediate cross-template sync!
      executable.sort((a, b) => {
        const ordA = catalogById.get(a.plan.targetId as ImportTargetId)?.executionOrder ?? 99;
        const ordB = catalogById.get(b.plan.targetId as ImportTargetId)?.executionOrder ?? 99;
        if (ordA !== ordB) return ordA - ordB;
        return a.idx - b.idx;
      });

      const tStart = performance.now();
      setIsImporting(true);
      setImportProgress({ done: 0, total: executable.length });
      setLastBatchSummary(null);

      // Pre-compute effective mode & startRowNo for every step so Worker can pipeline next sheet
      const runningCounts: CurrentTemplateRowCounts = { ...currentCounts };
      const replacedTargets = new Set<ImportTargetId>();

      const stepConfigs = executable.map(({ plan, idx }) => {
        const targetId = plan.targetId as ImportTargetId;
        const effectiveMode: 'append' | 'replace' =
          activeMode === 'replace' && !replacedTargets.has(targetId) ? 'replace' : 'append';
        const startRowNo =
          effectiveMode === 'replace' || targetId.startsWith('custom:')
            ? 1
            : (runningCounts[targetId as keyof CurrentTemplateRowCounts] ?? 0) + 1;

        if (effectiveMode === 'replace') {
          replacedTargets.add(targetId);
          if (!targetId.startsWith('custom:')) {
            runningCounts[targetId as keyof CurrentTemplateRowCounts] = plan.sheet.dataRowCount;
          }
        } else if (!targetId.startsWith('custom:')) {
          runningCounts[targetId as keyof CurrentTemplateRowCounts] += plan.sheet.dataRowCount;
        }

        return { plan, idx, targetId, effectiveMode, startRowNo };
      });

      let succeededSheets = 0;
      let totalRows = 0;
      let failedSheets = 0;
      const skippedSheets = sourcePlans.length - executable.length;

      // Kick off Worker mapping of sheet 0 immediately
      let currentMappedPromise: Promise<unknown[]> | null = mapSheetAsync(
        stepConfigs[0].plan.sheet.sheetIndex,
        stepConfigs[0].targetId,
        stepConfigs[0].startRowNo
      );

      for (let step = 0; step < stepConfigs.length; step += 1) {
        const { idx, targetId, effectiveMode } = stepConfigs[step];

        setPlans((prev) =>
          prev.map((p, i) => (i === idx ? { ...p, state: { status: 'importing' } } : p))
        );

        // Allow the browser to paint the active sheet status smoothly before heavy commit
        await yieldPaintFrame();

        // Pipeline: start mapping the NEXT sheet in the Worker while we commit/save the current sheet!
        const nextConfig = stepConfigs[step + 1];
        const nextMappedPromise: Promise<unknown[]> | null = nextConfig
          ? mapSheetAsync(
              nextConfig.plan.sheet.sheetIndex,
              nextConfig.targetId,
              nextConfig.startRowNo
            )
          : null;

        try {
          const mappedRecords = currentMappedPromise ? await currentMappedPromise : [];
          const importedCount = await dispatchMappedRowsToTarget(
            targetId,
            mappedRecords,
            effectiveMode,
            handlers
          );

          succeededSheets += 1;
          totalRows += importedCount;

          setPlans((prev) =>
            prev.map((p, i) =>
              i === idx
                ? {
                    ...p,
                    state: {
                      status: 'success',
                      importedCount,
                      targetId,
                      mode: effectiveMode,
                    },
                  }
                : p
            )
          );
        } catch (err) {
          failedSheets += 1;
          const message = err instanceof Error ? err.message : 'Gagal mengimpor sheet.';
          setPlans((prev) =>
            prev.map((p, i) => (i === idx ? { ...p, state: { status: 'error', message } } : p))
          );
        }

        currentMappedPromise = nextMappedPromise;
        setImportProgress({ done: step + 1, total: stepConfigs.length });
      }

      const elapsedMs = Math.round(performance.now() - tStart);
      setIsImporting(false);
      setLastBatchSummary({
        succeededSheets,
        totalRows,
        failedSheets,
        skippedSheets,
        elapsedMs,
      });

      if (succeededSheets > 0 && failedSheets === 0) {
        onNotify(
          `Berhasil import ${totalRows.toLocaleString('id-ID')} baris dari ${succeededSheets} sheet (${formatDurationMs(elapsedMs)}).`
        );
      } else if (succeededSheets > 0) {
        onNotify(
          `${succeededSheets} sheet berhasil (${totalRows.toLocaleString('id-ID')} baris), ${failedSheets} sheet gagal.`
        );
      } else {
        onNotify('Import gagal pada sheet yang dipilih. Periksa pesan error di tabel.');
      }
    },
    [catalogById, currentCounts, handlers, mapSheetAsync, onNotify]
  );

  const handleFile = useCallback(
    async (file: File) => {
      setParsing(true);
      setParseProgress({ phase: 'unzip', sheetIndex: 0, totalSheets: 0, sheetName: '' });
      setParseError(null);
      setLastBatchSummary(null);
      setExpandedSheetIndex(null);

      try {
        const buffer = await file.arrayBuffer();
        const fileSize = buffer.byteLength;
        let summaries: ParsedExcelSheetSummary[] = [];
        let parseElapsedMs = 0;

        const worker = getWorker();
        if (worker) {
          fallbackSheetRowsRef.current = [];
          const requestId = ++workerReqIdRef.current;
          const resp = await new Promise<MultiSheetWorkerResponse>((resolve, reject) => {
            pendingReqRef.current.set(requestId, {
              resolve,
              reject,
              onProgress: (prog) => setParseProgress(prog),
            });
            const req: MultiSheetWorkerRequest = {
              type: 'parse',
              requestId,
              buffer,
              fileName: file.name,
              catalog,
            };
            // Transfer ArrayBuffer zero-copy to the background Worker thread!
            worker.postMessage(req, [buffer]);
          });
          if (resp.type === 'parsed') {
            summaries = resp.sheets;
            parseElapsedMs = resp.elapsedMs;
          }
        } else {
          const parsed = await parseExcelWorkbookSheetsAsync(buffer, file.name, catalog, (prog) =>
            setParseProgress(prog)
          );
          fallbackSheetRowsRef.current = parsed.sheets.map((s) => s.rows);
          summaries = parsed.sheets.map(({ rows: _omit, ...summary }) => summary);
          parseElapsedMs = parsed.elapsedMs ?? 0;
        }

        if (summaries.length === 0) {
          setParseError('File Excel tidak memiliki sheet yang dapat dibaca.');
          setFileMeta(null);
          setPlans([]);
          setParsing(false);
          setParseProgress(null);
          return;
        }

        const nextPlans: SheetRowPlan[] = summaries.map((sheet) => {
          const matchedId = sheet.autoMatch?.targetId ?? '';
          const canSelect = matchedId !== '' && sheet.dataRowCount > 0;
          return {
            sheet,
            selected: canSelect,
            targetId: matchedId,
            isManualTarget: false,
            state:
              sheet.dataRowCount === 0
                ? { status: 'skipped', reason: 'Sheet kosong' }
                : { status: 'idle' },
          };
        });

        setFileMeta({ name: file.name, size: fileSize, parseElapsedMs });
        setPlans(nextPlans);
        setParsing(false);
        setParseProgress(null);

        const matchedReadyCount = nextPlans.filter(
          (p) => p.selected && p.targetId !== '' && p.sheet.dataRowCount > 0
        ).length;

        if (autoPasteOnUpload && matchedReadyCount > 0) {
          await runBatchImport(nextPlans, mode);
        } else if (matchedReadyCount === 0) {
          onNotify(
            `File "${file.name}" terbaca (${summaries.length} sheet dalam ${formatDurationMs(parseElapsedMs)}), namun belum ada nama sheet yang cocok otomatis.`
          );
        } else {
          onNotify(
            `File "${file.name}" terbaca dalam ${formatDurationMs(parseElapsedMs)}: ${matchedReadyCount} dari ${summaries.length} sheet cocok otomatis.`
          );
        }
      } catch (err) {
        const message =
          err instanceof Error
            ? err.message
            : 'Gagal membaca file Excel. Pastikan format .xlsx atau .xls valid.';
        setParseError(message);
        setParsing(false);
        setParseProgress(null);
      }
    },
    [autoPasteOnUpload, catalog, getWorker, mode, onNotify, runBatchImport]
  );

  const handleFileInputChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (file) {
      void handleFile(file);
    }
    e.target.value = '';
  };

  const handleDrop = (e: React.DragEvent<HTMLDivElement>) => {
    e.preventDefault();
    e.stopPropagation();
    setDragActive(false);
    const file = e.dataTransfer.files?.[0];
    if (file) {
      void handleFile(file);
    }
  };

  const handleDownloadSampleTemplate = useCallback(() => {
    try {
      const bytes = buildSampleMultiSheetWorkbookBytes(catalog);
      const blob = new Blob([bytes.buffer as ArrayBuffer], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = `template-import-multi-sheet-${new Date().toISOString().slice(0, 10)}.xlsx`;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
      onNotify(`Template Excel Multi-Sheet (${catalog.length} sheet) berhasil didownload.`);
    } catch {
      onNotify('Gagal membuat file template Excel.');
    }
  }, [catalog, onNotify]);

  const handleReset = () => {
    workerRef.current?.postMessage({ type: 'clear' } satisfies MultiSheetWorkerRequest);
    fallbackSheetRowsRef.current = [];
    setFileMeta(null);
    setPlans([]);
    setParseError(null);
    setParseProgress(null);
    setExpandedSheetIndex(null);
    setLastBatchSummary(null);
    setImportProgress(null);
  };

  const updatePlanTarget = (index: number, nextTarget: ImportTargetId | '') => {
    setPlans((prev) =>
      prev.map((p, i) => {
        if (i !== index) return p;
        const hasRows = p.sheet.dataRowCount > 0;
        return {
          ...p,
          targetId: nextTarget,
          isManualTarget: nextTarget !== (p.sheet.autoMatch?.targetId ?? ''),
          selected: nextTarget !== '' && hasRows,
          state: hasRows ? { status: 'idle' } : { status: 'skipped', reason: 'Sheet kosong' },
        };
      })
    );
  };

  const togglePlanSelected = (index: number) => {
    setPlans((prev) =>
      prev.map((p, i) => {
        if (i !== index) return p;
        if (!p.targetId || p.sheet.dataRowCount === 0) return p;
        return { ...p, selected: !p.selected };
      })
    );
  };

  const selectAllMatched = (selectAll: boolean) => {
    setPlans((prev) =>
      prev.map((p) => ({
        ...p,
        selected: selectAll && p.targetId !== '' && p.sheet.dataRowCount > 0,
      }))
    );
  };

  const stats = useMemo(() => {
    const totalSheets = plans.length;
    const matchedSheets = plans.filter((p) => p.targetId !== '').length;
    const unmatchedSheets = totalSheets - matchedSheets;
    const selectedPlans = plans.filter(
      (p) => p.selected && p.targetId !== '' && p.sheet.dataRowCount > 0
    );
    const selectedRows = selectedPlans.reduce((sum, p) => sum + p.sheet.dataRowCount, 0);
    return {
      totalSheets,
      matchedSheets,
      unmatchedSheets,
      selectedCount: selectedPlans.length,
      selectedRows,
    };
  }, [plans]);

  const getCurrentCountForTarget = (id: ImportTargetId): number => {
    if (id.startsWith('custom:')) {
      const table = customTables.find((t) => t.id === id);
      return table?.rows.length ?? 0;
    }
    return currentCounts[id as keyof CurrentTemplateRowCounts] ?? 0;
  };

  return (
    <div className="flex-1 min-h-0 flex flex-col bg-white overflow-y-auto">
      {/* Top Action Strip */}
      <div className="shrink-0 bg-[var(--surface-panel)] border-b border-neutral-200/80 px-4 sm:px-6 py-3 flex flex-wrap items-center justify-between gap-3">
        <div className="min-w-0">
          <div className="flex items-center gap-2">
            <FolderUp className="w-4 h-4 text-neutral-700 shrink-0" />
            <h2 className="text-[14px] font-semibold text-neutral-900 tracking-tight truncate">
              Import Excel Multi-Sheet Otomatis
            </h2>
          </div>
          <p className="text-[12px] text-neutral-500 mt-0.5">
            Unggah 1 file Excel berisi banyak sheet — setiap sheet akan otomatis dicocokkan dan
            dipaste ke Template sesuai nama sheet.
          </p>
        </div>

        <div className="flex items-center gap-2 shrink-0">
          {fileMeta && (
            <button
              type="button"
              onClick={handleReset}
              disabled={isImporting}
              className="inline-flex items-center gap-1.5 h-8 px-3 rounded-md border border-neutral-200 bg-white text-[12px] font-medium text-neutral-700 hover:bg-neutral-50 transition-colors whitespace-nowrap shrink-0 disabled:opacity-50"
            >
              <RotateCcw className="w-3.5 h-3.5" />
              <span>Ganti File</span>
            </button>
          )}
          {onOpenBulkReset && (
            <button
              type="button"
              data-testid="multisheet-bulk-reset-btn"
              disabled={isImporting}
              onClick={onOpenBulkReset}
              className="inline-flex items-center gap-1.5 h-8 px-3 rounded-md border border-neutral-200 bg-white text-[12px] font-medium text-neutral-700 hover:border-rose-300 hover:bg-rose-50/70 hover:text-rose-700 transition-colors whitespace-nowrap shrink-0 disabled:opacity-50"
            >
              <Trash2 className="w-3.5 h-3.5" />
              <span>Reset Kosong Masal</span>
            </button>
          )}
          <button
            type="button"
            data-testid="download-multisheet-template-btn"
            onClick={handleDownloadSampleTemplate}
            className="inline-flex items-center gap-1.5 h-8 px-3 rounded-md border border-neutral-200 bg-white text-[12px] font-medium text-neutral-800 hover:bg-neutral-50 transition-colors whitespace-nowrap shrink-0"
          >
            <Download className="w-3.5 h-3.5 text-neutral-600" />
            <span>Download Template Excel (.xlsx)</span>
          </button>
        </div>
      </div>

      {/* Main Content Container */}
      <div className="flex-1 px-4 sm:px-6 py-5 max-w-[1360px] w-full mx-auto space-y-5">
        {/* Upload & Mode Controls Row */}
        <section className="border border-neutral-200/90 rounded-lg bg-white overflow-hidden">
          {/* Mode & Auto-Paste Bar */}
          <div className="px-4 py-2.5 bg-[var(--surface-panel)] border-b border-neutral-200/80 flex flex-wrap items-center justify-between gap-3">
            <div className="flex flex-wrap items-center gap-3">
              <span className="text-[11.5px] font-semibold uppercase tracking-wider text-neutral-500">
                Mode Import
              </span>
              <div
                role="radiogroup"
                aria-label="Mode Import"
                className="inline-flex rounded-md border border-neutral-200 bg-white p-0.5"
              >
                <button
                  type="button"
                  role="radio"
                  aria-checked={mode === 'append'}
                  data-testid="mode-append-btn"
                  disabled={isImporting}
                  onClick={() => setMode('append')}
                  className={`px-2.5 py-1 text-[12px] font-medium rounded-[5px] transition-colors whitespace-nowrap ${
                    mode === 'append'
                      ? 'bg-neutral-900 text-white'
                      : 'text-neutral-600 hover:text-neutral-900'
                  }`}
                >
                  Tambahkan (Append)
                </button>
                <button
                  type="button"
                  role="radio"
                  aria-checked={mode === 'replace'}
                  data-testid="mode-replace-btn"
                  disabled={isImporting}
                  onClick={() => setMode('replace')}
                  className={`px-2.5 py-1 text-[12px] font-medium rounded-[5px] transition-colors whitespace-nowrap ${
                    mode === 'replace'
                      ? 'bg-amber-600 text-white'
                      : 'text-neutral-600 hover:text-neutral-900'
                  }`}
                >
                  Ganti Data (Replace)
                </button>
              </div>
              {mode === 'replace' && (
                <span className="text-[11.5px] text-amber-700 font-medium">
                  Data lama pada template yang cocok akan diganti dengan isi sheet Excel.
                </span>
              )}
            </div>

            <label className="inline-flex items-center gap-2 text-[12px] text-neutral-700 cursor-pointer select-none">
              <input
                type="checkbox"
                data-testid="auto-paste-checkbox"
                checked={autoPasteOnUpload}
                disabled={isImporting}
                onChange={(e) => setAutoPasteOnUpload(e.target.checked)}
                className="w-3.5 h-3.5 rounded border-neutral-300 text-neutral-900 focus:ring-neutral-900"
              />
              <span className="font-medium">
                Langsung otomatis paste ke template saat file diunggah
              </span>
            </label>
          </div>

          {/* Dropzone Surface */}
          <div
            onDragOver={(e) => {
              e.preventDefault();
              e.stopPropagation();
              if (!isImporting) setDragActive(true);
            }}
            onDragLeave={(e) => {
              e.preventDefault();
              e.stopPropagation();
              setDragActive(false);
            }}
            onDrop={handleDrop}
            onClick={() => {
              if (!isImporting && !parsing) fileInputRef.current?.click();
            }}
            className={`px-6 py-7 transition-colors cursor-pointer flex flex-col sm:flex-row items-center justify-between gap-4 ${
              dragActive
                ? 'bg-blue-50/70'
                : fileMeta
                  ? 'bg-white hover:bg-neutral-50/60'
                  : 'bg-white hover:bg-[var(--surface-panel)]'
            }`}
          >
            <input
              ref={fileInputRef}
              type="file"
              data-testid="multisheet-file-input"
              accept=".xlsx,.xls,.xlsm,.xlsb,.ods"
              onChange={handleFileInputChange}
              className="hidden"
            />

            <div className="flex items-center gap-3.5 min-w-0 flex-1">
              <div
                className={`w-10 h-10 rounded-lg border flex items-center justify-center shrink-0 ${
                  dragActive
                    ? 'border-blue-300 bg-blue-100/70 text-blue-700'
                    : fileMeta
                      ? 'border-emerald-200 bg-emerald-50 text-emerald-700'
                      : 'border-neutral-200 bg-neutral-50 text-neutral-600'
                }`}
              >
                {parsing ? (
                  <Loader2 className="w-5 h-5 animate-spin text-blue-600" />
                ) : fileMeta ? (
                  <FileSpreadsheet className="w-5 h-5" />
                ) : (
                  <Upload className="w-5 h-5" />
                )}
              </div>

              <div className="min-w-0 flex-1">
                {parsing ? (
                  <>
                    <p className="text-[13.5px] font-semibold text-neutral-900">
                      {parseProgress && parseProgress.totalSheets > 0
                        ? `Membaca sheet ${parseProgress.sheetIndex + 1}/${parseProgress.totalSheets}: ${parseProgress.sheetName}`
                        : 'Membuka & mengekstrak file Excel dengan pembaca cepat...'}
                    </p>
                    <div className="mt-1.5 flex items-center gap-3">
                      <div className="w-full max-w-xs h-1.5 bg-neutral-200/80 rounded-full overflow-hidden">
                        <div
                          className="h-full bg-blue-600 transition-all duration-150"
                          style={{
                            width:
                              parseProgress && parseProgress.totalSheets > 0
                                ? `${Math.max(
                                    8,
                                    Math.round(
                                      ((parseProgress.sheetIndex + 1) / parseProgress.totalSheets) *
                                        100
                                    )
                                  )}%`
                                : '18%',
                          }}
                        />
                      </div>
                      <span className="text-[11.5px] text-neutral-500 font-mono tabular-nums shrink-0">
                        Diproses di background
                      </span>
                    </div>
                  </>
                ) : fileMeta ? (
                  <>
                    <p className="text-[13.5px] font-semibold text-neutral-900 truncate">
                      {fileMeta.name}
                    </p>
                    <p className="text-[12px] text-neutral-500 mt-0.5 font-mono tabular-nums">
                      {formatFileSize(fileMeta.size)} · {plans.length} sheet terdeteksi · Dibaca{' '}
                      {formatDurationMs(fileMeta.parseElapsedMs)} · Klik atau seret file baru untuk
                      mengganti
                    </p>
                  </>
                ) : (
                  <>
                    <p className="text-[13.5px] font-semibold text-neutral-900">
                      Tarik &amp; letakkan file Excel (.xlsx / .xls) di sini, atau klik untuk memilih
                    </p>
                    <p className="text-[12px] text-neutral-500 mt-0.5">
                      Mendukung banyak sheet sekaligus (ITR, ITR GPS, Report, SO, SO Wholesale,
                      Intercompany, List of SO/ITR, Store Name, dan Tabel Kustom).
                    </p>
                  </>
                )}
              </div>
            </div>

            <button
              type="button"
              disabled={isImporting || parsing}
              onClick={(e) => {
                e.stopPropagation();
                fileInputRef.current?.click();
              }}
              className="saas-btn-primary h-8.5 px-4 rounded-md text-[12.5px] font-medium whitespace-nowrap shrink-0 inline-flex items-center gap-1.5 disabled:opacity-50"
            >
              <Upload className="w-3.5 h-3.5" />
              <span>{fileMeta ? 'Pilih File Lain' : 'Pilih File Excel'}</span>
            </button>
          </div>

          {parseError && (
            <div
              role="alert"
              className="px-4 py-2.5 bg-rose-50 border-t border-rose-200/80 flex items-center gap-2 text-[12.5px] text-rose-800"
            >
              <AlertCircle className="w-4 h-4 shrink-0 text-rose-600" />
              <span>{parseError}</span>
            </div>
          )}
        </section>

        {/* Result Banner (after batch run) */}
        {lastBatchSummary && (
          <section
            data-testid="multisheet-result-banner"
            className={`border rounded-lg px-4 py-3 flex flex-wrap items-center justify-between gap-3 ${
              lastBatchSummary.failedSheets === 0
                ? 'border-emerald-200/90 bg-emerald-50/60 text-emerald-950'
                : 'border-amber-200/90 bg-amber-50/70 text-amber-950'
            }`}
          >
            <div className="flex items-center gap-2.5 min-w-0">
              <CheckCircle2
                className={`w-4 h-4 shrink-0 ${
                  lastBatchSummary.failedSheets === 0 ? 'text-emerald-600' : 'text-amber-600'
                }`}
              />
              <div className="text-[12.5px]">
                <span className="font-semibold">
                  Import Selesai:{' '}
                  <span className="font-mono tabular-nums">
                    {lastBatchSummary.succeededSheets}
                  </span>{' '}
                  sheet berhasil dipaste (
                  <span className="font-mono tabular-nums">
                    {lastBatchSummary.totalRows.toLocaleString('id-ID')}
                  </span>{' '}
                  baris total dalam{' '}
                  <span className="font-mono tabular-nums">
                    {formatDurationMs(lastBatchSummary.elapsedMs)}
                  </span>
                  ).
                </span>
                {lastBatchSummary.skippedSheets > 0 && (
                  <span className="text-neutral-600 ml-1.5">
                    {lastBatchSummary.skippedSheets} sheet dilewati.
                  </span>
                )}
                {lastBatchSummary.failedSheets > 0 && (
                  <span className="text-rose-700 font-medium ml-1.5">
                    {lastBatchSummary.failedSheets} sheet gagal.
                  </span>
                )}
              </div>
            </div>

            <button
              type="button"
              onClick={() => onNavigateToTab('report-all')}
              className="inline-flex items-center gap-1 h-7.5 px-3 rounded-md border border-emerald-300/80 bg-white text-[12px] font-medium text-emerald-900 hover:bg-emerald-50 transition-colors whitespace-nowrap shrink-0"
            >
              <span>Buka Report All</span>
              <ArrowUpRight className="w-3.5 h-3.5" />
            </button>
          </section>
        )}

        {/* Parsed Workbook Mapping Table */}
        {plans.length > 0 && (
          <section className="border border-neutral-200/90 rounded-lg bg-white overflow-hidden">
            {/* Flat Summary Strip */}
            <div className="grid grid-cols-2 sm:grid-cols-4 border-b border-neutral-200/80 bg-[var(--surface-panel)]">
              <div className="px-4 py-2.5 border-b sm:border-b-0 border-r border-neutral-200/75 flex items-baseline justify-between gap-2">
                <span className="text-[12px] font-medium text-neutral-500">Total Sheet</span>
                <span className="text-[15px] font-semibold font-mono tabular-nums text-neutral-900">
                  {stats.totalSheets}
                </span>
              </div>
              <div className="px-4 py-2.5 border-b sm:border-b-0 sm:border-r border-neutral-200/75 flex items-baseline justify-between gap-2">
                <span className="text-[12px] font-medium text-neutral-500">Cocok Template</span>
                <span className="text-[15px] font-semibold font-mono tabular-nums text-emerald-600">
                  {stats.matchedSheets}
                </span>
              </div>
              <div className="px-4 py-2.5 border-r border-neutral-200/75 flex items-baseline justify-between gap-2">
                <span className="text-[12px] font-medium text-neutral-500">Belum Cocok</span>
                <span className="text-[15px] font-semibold font-mono tabular-nums text-amber-600">
                  {stats.unmatchedSheets}
                </span>
              </div>
              <div className="px-4 py-2.5 flex items-baseline justify-between gap-2">
                <span className="text-[12px] font-medium text-neutral-500">Baris Terpilih</span>
                <span className="text-[15px] font-semibold font-mono tabular-nums text-blue-600">
                  {stats.selectedRows.toLocaleString('id-ID')}
                </span>
              </div>
            </div>

            {/* Table Action Bar */}
            <div className="px-4 py-2.5 border-b border-neutral-200/80 flex flex-wrap items-center justify-between gap-3 bg-white">
              <div className="flex items-center gap-3 text-[12px]">
                <span className="font-semibold text-neutral-800">
                  Pemetaan Sheet Excel ke Template
                </span>
                <span className="text-neutral-300">|</span>
                <button
                  type="button"
                  disabled={isImporting}
                  onClick={() => selectAllMatched(true)}
                  className="text-blue-600 hover:text-blue-800 font-medium disabled:opacity-50"
                >
                  Pilih Semua Cocok
                </button>
                <button
                  type="button"
                  disabled={isImporting}
                  onClick={() => selectAllMatched(false)}
                  className="text-neutral-500 hover:text-neutral-800 font-medium disabled:opacity-50"
                >
                  Kosongkan Pilihan
                </button>
              </div>

              <div className="flex items-center gap-3">
                {isImporting && importProgress && (
                  <span className="text-[12px] text-neutral-600 font-mono tabular-nums flex items-center gap-1.5">
                    <Loader2 className="w-3.5 h-3.5 animate-spin text-blue-600" />
                    Memproses {importProgress.done}/{importProgress.total} sheet...
                  </span>
                )}
                <button
                  type="button"
                  data-testid="execute-multisheet-import-btn"
                  disabled={isImporting || stats.selectedCount === 0}
                  onClick={() => void runBatchImport(plans, mode)}
                  className="saas-btn-primary h-8 px-3.5 rounded-md text-[12px] font-medium inline-flex items-center gap-1.5 whitespace-nowrap shrink-0 disabled:opacity-45"
                >
                  {isImporting ? (
                    <Loader2 className="w-3.5 h-3.5 animate-spin" />
                  ) : (
                    <Play className="w-3.5 h-3.5" />
                  )}
                  <span>
                    {lastBatchSummary
                      ? `Import Ulang (${stats.selectedCount} Sheet)`
                      : `Import & Paste Sekarang (${stats.selectedCount} Sheet)`}
                  </span>
                </button>
              </div>
            </div>

            {/* Mapping Grid */}
            <div className="overflow-x-auto">
              <table className="w-full border-collapse text-left">
                <thead>
                  <tr className="bg-[#F8FAFC] border-b border-neutral-200/80 text-[11px] font-semibold uppercase tracking-wider text-neutral-500">
                    <th className="py-2.5 pl-4 pr-2 w-9">
                      <span className="sr-only">Pilih</span>
                    </th>
                    <th className="py-2.5 px-3 min-w-[200px]">Nama Sheet Excel</th>
                    <th className="py-2.5 px-3 min-w-[240px]">Target Template di Aplikasi</th>
                    <th className="py-2.5 px-3 w-[128px]">Kecocokan</th>
                    <th className="py-2.5 px-3 text-right w-[130px]">Data Terbaca</th>
                    <th className="py-2.5 px-3 w-[160px]">Status Import</th>
                    <th className="py-2.5 pl-3 pr-4 text-right w-[138px]">Aksi</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-neutral-200/70 text-[12.5px]">
                  {plans.map((plan, idx) => {
                    const conf = confidenceLabel(
                      plan.sheet.autoMatch?.confidence ?? null,
                      plan.isManualTarget
                    );
                    const isExpanded = expandedSheetIndex === idx;
                    const canCheck = plan.targetId !== '' && plan.sheet.dataRowCount > 0;
                    const targetMeta = plan.targetId
                      ? catalogById.get(plan.targetId as ImportTargetId)
                      : undefined;

                    return (
                      <React.Fragment key={`${plan.sheet.sheetIndex}-${plan.sheet.sheetName}`}>
                        <tr
                          data-testid={`sheet-plan-row-${idx}`}
                          className={`transition-colors ${
                            plan.state.status === 'success'
                              ? 'bg-emerald-50/30 hover:bg-emerald-50/50'
                              : plan.state.status === 'error'
                                ? 'bg-rose-50/40 hover:bg-rose-50/60'
                                : 'hover:bg-neutral-50/80'
                          }`}
                        >
                          <td className="py-2.5 pl-4 pr-2 align-middle">
                            <input
                              type="checkbox"
                              checked={plan.selected}
                              disabled={!canCheck || isImporting}
                              onChange={() => togglePlanSelected(idx)}
                              aria-label={`Pilih sheet ${plan.sheet.sheetName}`}
                              className="w-3.5 h-3.5 rounded border-neutral-300 text-neutral-900 focus:ring-neutral-900 disabled:opacity-40"
                            />
                          </td>

                          <td className="py-2.5 px-3 align-middle">
                            <div className="flex items-center gap-2 min-w-0">
                              <FileSpreadsheet className="w-3.5 h-3.5 text-neutral-400 shrink-0" />
                              <span className="font-medium text-neutral-900 truncate">
                                {plan.sheet.sheetName}
                              </span>
                            </div>
                            {plan.sheet.strippedGroupHeader && (
                              <p className="text-[11px] text-neutral-400 mt-0.5 pl-5.5">
                                Header grup otomatis dibersihkan
                              </p>
                            )}
                          </td>

                          <td className="py-2.5 px-3 align-middle">
                            <select
                              data-testid={`sheet-target-select-${idx}`}
                              value={plan.targetId}
                              disabled={isImporting}
                              onChange={(e) =>
                                updatePlanTarget(idx, e.target.value as ImportTargetId | '')
                              }
                              className={`h-8 w-full max-w-[280px] rounded-md border px-2.5 text-[12px] font-medium bg-white focus:outline-none focus:border-blue-500 disabled:opacity-60 ${
                                plan.targetId
                                  ? 'border-neutral-200 text-neutral-900'
                                  : 'border-amber-300/90 text-amber-800 bg-amber-50/40'
                              }`}
                            >
                              <option value="">— Lewati (Jangan Import) —</option>
                              {groupedCatalog.map(([groupName, items]) => (
                                <optgroup key={groupName} label={groupName}>
                                  {items.map((item) => (
                                    <option key={item.id} value={item.id}>
                                      {item.displayLabel} ({item.columnCount} kol)
                                    </option>
                                  ))}
                                </optgroup>
                              ))}
                            </select>
                          </td>

                          <td className="py-2.5 px-3 align-middle whitespace-nowrap">
                            <span className={`text-[12px] font-medium ${conf.toneClass}`}>
                              {conf.text}
                            </span>
                          </td>

                          <td className="py-2.5 px-3 align-middle text-right font-mono tabular-nums whitespace-nowrap text-[12px] text-neutral-700">
                            {plan.sheet.dataRowCount.toLocaleString('id-ID')} baris
                            <span className="text-neutral-400"> · {plan.sheet.columnCount} kol</span>
                          </td>

                          <td className="py-2.5 px-3 align-middle whitespace-nowrap text-[12px]">
                            {plan.state.status === 'importing' ? (
                              <span className="inline-flex items-center gap-1.5 text-blue-700 font-medium">
                                <Loader2 className="w-3.5 h-3.5 animate-spin" />
                                Memproses...
                              </span>
                            ) : plan.state.status === 'success' ? (
                              <span
                                data-testid={`sheet-status-success-${idx}`}
                                className="inline-flex items-center gap-1 text-emerald-700 font-medium font-mono tabular-nums"
                              >
                                <Check className="w-3.5 h-3.5 shrink-0" />
                                {plan.state.mode === 'replace' ? 'Diganti' : 'Dipaste'} (
                                {plan.state.importedCount.toLocaleString('id-ID')})
                              </span>
                            ) : plan.state.status === 'error' ? (
                              <span
                                title={plan.state.message}
                                className="inline-flex items-center gap-1 text-rose-700 font-medium truncate max-w-[155px]"
                              >
                                <AlertCircle className="w-3.5 h-3.5 shrink-0" />
                                {plan.state.message}
                              </span>
                            ) : plan.state.status === 'skipped' ? (
                              <span className="text-neutral-400">{plan.state.reason}</span>
                            ) : plan.selected && plan.targetId ? (
                              <span className="text-neutral-600">Siap diimpor</span>
                            ) : (
                              <span className="text-neutral-400">Dilewati</span>
                            )}
                          </td>

                          <td className="py-2.5 pl-3 pr-4 align-middle text-right whitespace-nowrap">
                            <div className="inline-flex items-center gap-2">
                              {plan.sheet.previewRows.length > 0 && (
                                <button
                                  type="button"
                                  onClick={() =>
                                    setExpandedSheetIndex((cur) => (cur === idx ? null : idx))
                                  }
                                  className="inline-flex items-center gap-1 text-[12px] font-medium text-neutral-600 hover:text-neutral-900"
                                >
                                  <Eye className="w-3.5 h-3.5" />
                                  <span>{isExpanded ? 'Tutup' : 'Preview'}</span>
                                </button>
                              )}
                              {targetMeta && (
                                <button
                                  type="button"
                                  data-testid={`open-target-tab-${idx}`}
                                  onClick={() => onNavigateToTab(targetMeta.id)}
                                  className="inline-flex items-center gap-0.5 text-[12px] font-medium text-blue-600 hover:text-blue-800"
                                >
                                  <span>Buka</span>
                                  <ArrowUpRight className="w-3 h-3" />
                                </button>
                              )}
                            </div>
                          </td>
                        </tr>

                        {/* Expandable Mini-Preview Drawer Row */}
                        {isExpanded && (
                          <tr className="bg-[#FAFBFC]">
                            <td colSpan={7} className="px-4 py-3 border-t border-neutral-200/70">
                              <div className="flex items-center justify-between gap-2 mb-2">
                                <span className="text-[11.5px] font-semibold text-neutral-700">
                                  Cuplikan isi sheet &ldquo;{plan.sheet.sheetName}&rdquo;
                                  (menampilkan {plan.sheet.previewRows.length} dari{' '}
                                  {plan.sheet.dataRowCount.toLocaleString('id-ID')} baris)
                                </span>
                                {targetMeta && (
                                  <span className="text-[11.5px] text-neutral-500">
                                    Target:{' '}
                                    <strong className="text-neutral-800">
                                      {targetMeta.displayLabel}
                                    </strong>
                                  </span>
                                )}
                              </div>
                              <div className="overflow-x-auto border border-neutral-200/80 rounded-md bg-white">
                                <table className="w-full border-collapse text-[11.5px]">
                                  <thead>
                                    <tr className="bg-neutral-50 border-b border-neutral-200/80 text-neutral-600">
                                      <th className="py-1.5 px-2.5 text-right font-mono w-9 border-r border-neutral-200/60">
                                        #
                                      </th>
                                      {plan.sheet.previewHeaders.slice(0, 14).map((h, hIdx) => (
                                        <th
                                          key={hIdx}
                                          className="py-1.5 px-2.5 text-left font-semibold whitespace-nowrap border-r border-neutral-200/60 last:border-r-0"
                                        >
                                          {h || `Kolom ${hIdx + 1}`}
                                        </th>
                                      ))}
                                      {plan.sheet.previewHeaders.length > 14 && (
                                        <th className="py-1.5 px-2.5 text-left font-medium text-neutral-400 whitespace-nowrap">
                                          +{plan.sheet.previewHeaders.length - 14} kolom lain
                                        </th>
                                      )}
                                    </tr>
                                  </thead>
                                  <tbody className="divide-y divide-neutral-100">
                                    {plan.sheet.previewRows.map((row, rIdx) => (
                                      <tr key={rIdx} className="hover:bg-neutral-50/70">
                                        <td className="py-1.5 px-2.5 text-right font-mono tabular-nums text-neutral-400 border-r border-neutral-100">
                                          {rIdx + 1}
                                        </td>
                                        {plan.sheet.previewHeaders.slice(0, 14).map((_, cIdx) => (
                                          <td
                                            key={cIdx}
                                            className="py-1.5 px-2.5 text-neutral-800 whitespace-nowrap max-w-[200px] truncate border-r border-neutral-100 last:border-r-0"
                                          >
                                            {row[cIdx] ?? ''}
                                          </td>
                                        ))}
                                        {plan.sheet.previewHeaders.length > 14 && (
                                          <td className="py-1.5 px-2.5 text-neutral-400">...</td>
                                        )}
                                      </tr>
                                    ))}
                                  </tbody>
                                </table>
                              </div>
                            </td>
                          </tr>
                        )}
                      </React.Fragment>
                    );
                  })}
                </tbody>
              </table>
            </div>
          </section>
        )}

        {/* Supported Template Directory (always visible when empty, collapsible when file is loaded) */}
        <section className="border border-neutral-200/90 rounded-lg bg-white overflow-hidden">
          <button
            type="button"
            onClick={() => setShowDirectory((v) => !v)}
            className="w-full px-4 py-2.5 bg-[var(--surface-panel)] border-b border-neutral-200/80 flex items-center justify-between gap-2 text-left hover:bg-neutral-100/50 transition-colors"
          >
            <div className="flex items-center gap-2 min-w-0">
              {plans.length === 0 || showDirectory ? (
                <ChevronDown className="w-3.5 h-3.5 text-neutral-500 shrink-0" />
              ) : (
                <ChevronRight className="w-3.5 h-3.5 text-neutral-500 shrink-0" />
              )}
              <Sparkles className="w-3.5 h-3.5 text-neutral-600 shrink-0" />
              <span className="text-[12.5px] font-semibold text-neutral-800">
                Daftar Nama Sheet Excel yang Dikenali Otomatis ({catalog.length} Template)
              </span>
            </div>
            <span className="text-[11.5px] text-neutral-500 shrink-0">
              Samakan nama tab sheet di Excel agar otomatis terpaste
            </span>
          </button>

          {(plans.length === 0 || showDirectory) && (
            <div className="divide-y divide-neutral-200/70">
              <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 divide-y sm:divide-y-0">
                {catalog.map((item) => {
                  const rowCount = getCurrentCountForTarget(item.id);
                  return (
                    <div
                      key={item.id}
                      className="px-4 py-2.5 border-b border-r border-neutral-200/60 flex items-center justify-between gap-3 hover:bg-neutral-50/70 transition-colors"
                    >
                      <div className="min-w-0">
                        <div className="flex items-center gap-1.5 min-w-0">
                          <span className="text-[12.5px] font-semibold text-neutral-900 truncate">
                            {item.displayLabel}
                          </span>
                        </div>
                        <p className="text-[11px] text-neutral-500 truncate mt-0.5">
                          Sheet Excel:{' '}
                          <span className="font-mono text-neutral-700">{item.excelSheetName}</span>
                        </p>
                      </div>

                      <div className="flex items-center gap-2.5 shrink-0">
                        <span className="text-[11.5px] font-mono tabular-nums text-neutral-500">
                          {rowCount.toLocaleString('id-ID')} baris
                        </span>
                        <button
                          type="button"
                          onClick={() => onNavigateToTab(item.id)}
                          title={`Buka ${item.displayLabel}`}
                          className="text-neutral-400 hover:text-neutral-800 transition-colors p-0.5"
                        >
                          <ArrowUpRight className="w-3.5 h-3.5" />
                        </button>
                      </div>
                    </div>
                  );
                })}
              </div>
            </div>
          )}
        </section>
      </div>
    </div>
  );
};
