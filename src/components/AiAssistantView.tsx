import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertCircle,
  ArrowUp,
  Brain,
  Check,
  CheckCircle2,
  Cpu,
  Download,
  FileSpreadsheet,
  FileText,
  FlaskConical,
  HelpCircle,
  History,
  Layers,
  Loader2,
  MessageSquarePlus,
  Paperclip,
  Plus,
  ShieldCheck,
  Sparkles,
  Table2,
  Trash2,
  UploadCloud,
  X,
} from 'lucide-react';
import type { AppStatePayload } from '../types/transfer';
import {
  interpretCommandLocally,
  interpretCommandWithGemini,
} from '../ai/aiInterpreter';
import {
  downloadAsPdf,
  downloadDatasetAsExcel,
  downloadDatasetAsXls,
  downloadWordDocumentAsDocx,
} from '../ai/downloadManager';
import {
  auditAndRepairDatasetFormulas,
  recalculateDatasetAfterEdit,
} from '../ai/formulaEngine';
import { formatFileSize, processUploadedFileInWorker } from '../ai/fileProcessor';
import {
  appendJobHistory,
  findSavedFormatByName,
  incrementFormatUsage,
  loadPersistentMemory,
  recordLearnedPattern,
  savePersistentMemory,
  upsertPreferenceRule,
  upsertSavedFormat,
} from '../ai/memoryStore';
import { resolveColumnName, stripDerivedDatasetSuffix } from '../ai/excelEngine';
import { executeCommandPlan } from '../ai/taskPlanner';
import {
  buildTemplateCatalog,
  loadCustomTemplates,
  saveCustomTemplates,
} from '../ai/templateRegistry';
import { convertDatasetToWordDocument } from '../ai/wordEngine';
import type {
  AiChatMessage,
  AiChatThread,
  AiCommandPlan,
  AiDataset,
  AiEngineMode,
  AiExecutionResult,
  AiFileUploadProgress,
  AiLearnedPattern,
  AiPersistentMemory,
  AiPlanStep,
  AiUploadedFile,
  AiUserPreferenceRule,
  AiWordDocument,
} from '../ai/types';
import type { CustomTableDef } from '../types/customization';
import { AiMemoryPanel } from './AiMemoryPanel';
import { AiResultViewer } from './AiResultViewer';

interface AiAssistantViewProps {
  appState: AppStatePayload;
  customTables?: CustomTableDef[];
  onNotify: (message: string) => void;
}

const CHAT_HISTORY_STORAGE_KEY = 'yuna_ai_chat_history_v1';
const ACTIVE_THREAD_STORAGE_KEY = 'yuna_ai_active_thread_v1';
const CUSTOM_QUICK_OPTIONS_STORAGE_KEY = 'yuna_ai_custom_quick_options_v1';

function loadCustomQuickOptions(): string[] {
  if (typeof window === 'undefined' || !window.localStorage) return [];
  try {
    const raw = window.localStorage.getItem(CUSTOM_QUICK_OPTIONS_STORAGE_KEY);
    if (!raw) return [];
    const parsed = JSON.parse(raw);
    if (!Array.isArray(parsed)) return [];
    return parsed.filter((item): item is string => typeof item === 'string' && item.trim().length > 0);
  } catch {
    return [];
  }
}

function persistCustomQuickOptions(options: string[]): void {
  if (typeof window === 'undefined' || !window.localStorage) return;
  try {
    window.localStorage.setItem(CUSTOM_QUICK_OPTIONS_STORAGE_KEY, JSON.stringify(options.slice(0, 20)));
  } catch {
    // Ignore storage quota errors gracefully
  }
}

function hasStatusColumnInDataset(ds?: AiDataset): boolean {
  if (!ds) return false;
  return [ds, ...(ds.extraSheets ?? [])].some((sheet) =>
    Boolean(resolveColumnName('Status', sheet.columns))
  );
}

function normalizeManualOptionCommand(raw: string, ds?: AiDataset): string {
  const trimmed = raw.trim();
  if (!trimmed) return '';

  // Already a full command with explicit verb or comparison operator
  const hasExplicitVerbOrOperator =
    /[=><:]/.test(trimmed) ||
    /\b(filter|saring|tampilkan|ambil|urut|urutkan|sort|jumlah|total|rekap|hitung|hapus|pisah|ubah|ganti|konversi|download|unduh|simpan|periksa|cek|buat|buatkan|pivot|grafik|word|pdf|excel|sheet|bandingkan|gabung|gabungkan|tambah|tambahkan)\b/i.test(
      trimmed
    );
  if (hasExplicitVerbOrOperator) {
    return trimmed;
  }

  // Already starts with "Status ..."
  if (/^status\b/i.test(trimmed)) {
    return /\b(saja|aja|only)\b/i.test(trimmed) ? trimmed : `${trimmed} saja`;
  }

  // Shorthand "<Column> <Value>" (e.g. "Brand HERSCHEL", "From WH YRG10001", "Wilayah Jakarta")
  const allCols = ds
    ? Array.from(new Set([...ds.columns, ...(ds.extraSheets ?? []).flatMap((sh) => sh.columns)]))
    : [];
  const sortedCols = [...allCols]
    .filter((c) => c.trim().length >= 2)
    .sort((a, b) => b.length - a.length);
  const lower = trimmed.toLowerCase();
  const matchesDatasetColumn = sortedCols.some(
    (col) => lower.startsWith(`${col.toLowerCase()} `) && trimmed.length > col.length + 1
  );
  const matchesCommonField =
    /^(brand|store|toko|gudang|warehouse|kota|city|wilayah|cabang|customer|produk|supplier|kategori|category)\s+\S+/i.test(
      trimmed
    );
  if (matchesDatasetColumn || matchesCommonField) {
    return `Filter ${trimmed}`;
  }

  // Bare value (e.g. "Closed", "Pending", "Delivered", "TIn") -> Status filter
  return `Status: ${trimmed} saja`;
}

const STARTER_COMMANDS: Array<{ title: string; prompt: string; category: string }> = [
  {
    category: 'Tabel Kolom Tepat',
    title: 'Buat tabel Brand, Total Qty, dan Persentase',
    prompt: 'Buatkan tabel dengan kolom Brand, Total Qty, dan Persentase dari template 1',
  },
  {
    category: 'Multi-Tahap Cerdas',
    title: 'Gabungkan Template 1 & 2, jumlahkan Qty & buat laporan',
    prompt:
      'Gabungkan template 1 dan template 2, kalau ada Brand yang sama jumlahkan Qty-nya, urutkan dari terbesar, lalu buatkan laporan akhirnya',
  },
  {
    category: 'Perbandingan',
    title: 'Bandingkan Template 1 & 2 cari selisih',
    prompt: 'Bandingkan template 1 dan template 2 lalu cari data yang berbeda',
  },
  {
    category: 'Pivot Excel',
    title: 'Buat Pivot Table Qty berdasarkan Brand',
    prompt: 'Buat Pivot Table berdasarkan Brand dan jumlahkan Qty dari template 1',
  },
  {
    category: 'Laporan Word',
    title: 'Ubah Template 1 jadi laporan Word & kesimpulan',
    prompt: 'Ubah data template 1 menjadi laporan Word dengan tabel dan kesimpulan',
  },
  {
    category: 'Rumus Excel 13 Kategori',
    title: 'Uji kompatibilitas 13 kategori fungsi Excel',
    prompt: 'Uji kompatibilitas 13 kategori rumus Excel',
  },
];

function createEmptyThread(): AiChatThread {
  return {
    id: `thread-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
    title: 'Percakapan Baru',
    updatedAt: new Date().toISOString(),
    messages: [],
    resultHistory: [],
  };
}

function cleanLegacyDatasetName(ds?: AiDataset): AiDataset | undefined {
  if (!ds) return undefined;
  if (!/\(Terfilter\)/i.test(ds.name)) return ds;
  return {
    ...ds,
    name: stripDerivedDatasetSuffix(ds.name),
  };
}

function loadSavedThreads(): AiChatThread[] {
  if (typeof window === 'undefined' || !window.localStorage) return [createEmptyThread()];
  try {
    const raw = window.localStorage.getItem(CHAT_HISTORY_STORAGE_KEY);
    if (!raw) return [createEmptyThread()];
    const parsed = JSON.parse(raw);
    if (!Array.isArray(parsed) || parsed.length === 0) return [createEmptyThread()];
    return parsed.map((t: AiChatThread) => ({
      ...t,
      activeDataset: cleanLegacyDatasetName(t.activeDataset),
      messages: (t.messages ?? [])
        .filter((m) => !(m.preview && !m.result && !m.errorDetail && !m.clarification))
        .map((m) => ({
          ...m,
          preview: undefined,
          result: m.result
            ? { ...m.result, dataset: cleanLegacyDatasetName(m.result.dataset) }
            : undefined,
        })),
    }));
  } catch {
    return [createEmptyThread()];
  }
}

function trimDatasetForStorage(ds: AiDataset | undefined, maxRows: number): AiDataset | undefined {
  if (!ds) return undefined;
  return {
    ...ds,
    rows: ds.rows.slice(0, maxRows),
    extraSheets: ds.extraSheets?.map((sh) => ({
      ...sh,
      rows: sh.rows.slice(0, Math.min(maxRows, 100)),
    })),
  };
}

function persistThreads(threads: AiChatThread[]): void {
  if (typeof window === 'undefined' || !window.localStorage) return;
  try {
    const trimmed = threads.slice(0, 20).map((t) => ({
      ...t,
      activeDataset: trimDatasetForStorage(t.activeDataset, 250),
      resultHistory: (t.resultHistory ?? []).slice(-6).map((r) => ({
        ...r,
        dataset: trimDatasetForStorage(r.dataset, 120),
        secondaryDataset: trimDatasetForStorage(r.secondaryDataset, 80),
      })),
      messages: t.messages.slice(-30).map((m) => ({
        ...m,
        result: m.result
          ? {
              ...m.result,
              dataset: trimDatasetForStorage(m.result.dataset, 250),
              secondaryDataset: trimDatasetForStorage(m.result.secondaryDataset, 100),
            }
          : undefined,
      })),
    }));
    window.localStorage.setItem(CHAT_HISTORY_STORAGE_KEY, JSON.stringify(trimmed));
  } catch {
    // Ignore quota limits gracefully
  }
}

export const AiAssistantView: React.FC<AiAssistantViewProps> = ({
  appState,
  customTables = [],
  onNotify,
}) => {
  const [customTemplates, setCustomTemplates] = useState<AiDataset[]>(() => loadCustomTemplates());
  const [persistentMemory, setPersistentMemory] = useState<AiPersistentMemory>(() =>
    loadPersistentMemory()
  );
  const [threads, setThreads] = useState<AiChatThread[]>(() => loadSavedThreads());
  const [activeThreadId, setActiveThreadId] = useState<string>(() => {
    if (typeof window !== 'undefined' && window.localStorage) {
      const saved = window.localStorage.getItem(ACTIVE_THREAD_STORAGE_KEY);
      if (saved && threads.some((t) => t.id === saved)) return saved;
    }
    return threads[0]?.id ?? '';
  });

  const [inputValue, setInputValue] = useState('');
  const [selectedTemplateIds, setSelectedTemplateIds] = useState<string[]>([]);
  const [uploadedFiles, setUploadedFiles] = useState<AiUploadedFile[]>([]);
  const [engineMode, setEngineMode] = useState<AiEngineMode>('local');
  const [geminiConfigured, setGeminiConfigured] = useState<boolean>(false);

  const [isRunning, setIsRunning] = useState(false);
  const [uploadProgress, setUploadProgress] = useState<AiFileUploadProgress | null>(null);
  const [isDragOver, setIsDragOver] = useState(false);
  const [historyRailOpen, setHistoryRailOpen] = useState(false);
  const [memoryPanelOpen, setMemoryPanelOpen] = useState(false);
  const [templatePickerOpen, setTemplatePickerOpen] = useState(false);
  const [activeResultId, setActiveResultId] = useState<string | null>(null);
  const [resultExpanded, setResultExpanded] = useState(false);
  const [mobilePanel, setMobilePanel] = useState<'chat' | 'result'>('chat');
  const [customQuickOptions, setCustomQuickOptions] = useState<string[]>(() =>
    loadCustomQuickOptions()
  );
  const [manualOptionMsgId, setManualOptionMsgId] = useState<string | null>(null);
  const [manualOptionDraft, setManualOptionDraft] = useState('');

  const fileInputRef = useRef<HTMLInputElement>(null);
  const chatEndRef = useRef<HTMLDivElement>(null);
  const templatePickerRef = useRef<HTMLDivElement>(null);
  const textareaRef = useRef<HTMLTextAreaElement>(null);
  const uploadAbortRef = useRef<AbortController | null>(null);
  const dragCounterRef = useRef(0);

  const mergedCustomTemplates = useMemo<AiDataset[]>(() => {
    const manualDatasets: AiDataset[] = customTables.map((tbl) => ({
      id: tbl.id,
      name: tbl.label,
      sourceType: 'custom-template',
      columns: tbl.columns.map((c) => c.label),
      rows: tbl.rows.map((r) => {
        const obj: Record<string, string | number> = {};
        for (const col of tbl.columns) {
          obj[col.label] = r[col.key] ?? (col.type === 'number' || col.type === 'decimal' ? 0 : '');
        }
        return obj;
      }),
    }));
    const manualIds = new Set(manualDatasets.map((d) => d.id));
    return [...manualDatasets, ...customTemplates.filter((d) => !manualIds.has(d.id))];
  }, [customTables, customTemplates]);

  const catalog = useMemo(
    () => buildTemplateCatalog(appState, mergedCustomTemplates),
    [appState, mergedCustomTemplates]
  );

  const activeThread = useMemo(
    () => threads.find((t) => t.id === activeThreadId) ?? threads[0],
    [threads, activeThreadId]
  );

  useEffect(() => {
    persistCustomQuickOptions(customQuickOptions);
  }, [customQuickOptions]);

  const handleSaveCustomQuickOption = useCallback(
    (raw: string) => {
      const cleaned = raw.trim();
      if (!cleaned) return;
      setCustomQuickOptions((prev) => {
        if (prev.some((item) => item.toLowerCase() === cleaned.toLowerCase())) {
          return prev;
        }
        return [...prev, cleaned];
      });
      onNotify(`Pilihan manual "${cleaned}" ditambahkan.`);
    },
    [onNotify]
  );

  const handleRemoveCustomQuickOption = useCallback((option: string) => {
    setCustomQuickOptions((prev) => prev.filter((item) => item !== option));
  }, []);

  useEffect(() => {
    let active = true;
    fetch('/api/ai/status')
      .then((res) => (res.ok ? res.json() : null))
      .then((data: { geminiConfigured?: boolean } | null) => {
        if (active && data && typeof data.geminiConfigured === 'boolean') {
          setGeminiConfigured(data.geminiConfigured);
        }
      })
      .catch(() => {});
    return () => {
      active = false;
    };
  }, []);

  useEffect(() => {
    persistThreads(threads);
  }, [threads]);

  useEffect(() => {
    return () => {
      uploadAbortRef.current?.abort();
    };
  }, []);

  useEffect(() => {
    savePersistentMemory(persistentMemory);
  }, [persistentMemory]);

  useEffect(() => {
    if (typeof window !== 'undefined' && window.localStorage && activeThreadId) {
      try {
        window.localStorage.setItem(ACTIVE_THREAD_STORAGE_KEY, activeThreadId);
      } catch {
        // Ignore storage errors
      }
    }
  }, [activeThreadId]);

  useEffect(() => {
    if (!templatePickerOpen) return;
    const handleOutside = (e: MouseEvent) => {
      if (templatePickerRef.current && !templatePickerRef.current.contains(e.target as Node)) {
        setTemplatePickerOpen(false);
      }
    };
    document.addEventListener('mousedown', handleOutside);
    return () => document.removeEventListener('mousedown', handleOutside);
  }, [templatePickerOpen]);

  // All execution results on the active thread
  const threadResults: AiExecutionResult[] = useMemo(() => {
    if (!activeThread) return [];
    const fromMessages = activeThread.messages
      .map((m) => m.result)
      .filter((r): r is AiExecutionResult => Boolean(r));
    return fromMessages;
  }, [activeThread]);

  const displayedResult: AiExecutionResult | null = useMemo(() => {
    if (threadResults.length === 0) return null;
    if (activeResultId) {
      const found = threadResults.find((r) => r.id === activeResultId);
      if (found) return found;
    }
    return threadResults[threadResults.length - 1];
  }, [threadResults, activeResultId]);

  const canUndo = useMemo(() => {
    if (!activeThread) return false;
    return (activeThread.resultHistory?.length ?? 0) > 1;
  }, [activeThread]);

  const effectiveActiveDataset: AiDataset | undefined = activeThread?.activeDataset;
  const effectiveActiveDocument = activeThread?.activeDocument;

  const lastExecutableSteps: AiPlanStep[] = useMemo(() => {
    for (let i = threadResults.length - 1; i >= 0; i -= 1) {
      const steps = threadResults[i].executedSteps ?? [];
      if (
        steps.some(
          (s) =>
            s.action !== 'select_source' &&
            s.action !== 'save_format' &&
            s.action !== 'verify_result'
        )
      ) {
        return steps;
      }
    }
    return [];
  }, [threadResults]);

  const scrollToLatest = useCallback(() => {
    requestAnimationFrame(() => {
      chatEndRef.current?.scrollIntoView({ behavior: 'smooth', block: 'end' });
    });
  }, []);

  const handleSaveAsTemplate = useCallback(
    (name: string, dataset: AiDataset) => {
      const cleanName = name.trim() || dataset.name || 'Template AI';
      const newTpl: AiDataset = {
        ...dataset,
        id: `custom-tpl-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
        name: cleanName,
        description: `Disimpan dari Asisten AI (${dataset.rows.length} baris, ${dataset.columns.length} kolom)`,
        sourceType: 'custom-template',
        createdAt: new Date().toISOString(),
      };
      setCustomTemplates((prev) => {
        const next = [...prev, newTpl];
        saveCustomTemplates(next);
        return next;
      });
      onNotify(`Template "${cleanName}" berhasil disimpan dan langsung dapat digunakan.`);
    },
    [onNotify]
  );

  const handleSaveAsFormat = useCallback(
    (name: string, steps: AiPlanStep[]) => {
      const effectiveSteps = steps.length > 0 ? steps : lastExecutableSteps;
      if (effectiveSteps.length === 0) {
        onNotify('Belum ada langkah pekerjaan yang dapat disimpan sebagai format.');
        return;
      }
      setPersistentMemory((prev) => upsertSavedFormat(prev, name, effectiveSteps).memory);
      onNotify(`Format "${name}" berhasil disimpan ke Memori.`);
    },
    [lastExecutableSteps, onNotify]
  );

  const handleUndo = useCallback(() => {
    if (!activeThread || !activeThread.resultHistory || activeThread.resultHistory.length <= 1) {
      return;
    }
    const targetId = activeThread.id;
    const nextHistory = activeThread.resultHistory.slice(0, -1);
    const restored = nextHistory[nextHistory.length - 1];

    setThreads((prev) =>
      prev.map((t) =>
        t.id === targetId
          ? {
              ...t,
              updatedAt: new Date().toISOString(),
              activeDataset: restored.dataset,
              activeDocument: restored.wordDocument,
              resultHistory: nextHistory,
            }
          : t
      )
    );
    setActiveResultId(restored.id);
    onNotify(`Perubahan dibatalkan — kembali ke hasil "${restored.wordDocument?.title || restored.dataset?.name || 'sebelumnya'}".`);
  }, [activeThread, onNotify]);

  const handleEditResultCell = useCallback(
    (rowIndex: number, colName: string, rawInput: string) => {
      if (!activeThread || !displayedResult?.dataset) return;
      const updatedDataset = recalculateDatasetAfterEdit(
        displayedResult.dataset,
        rowIndex,
        colName,
        rawInput
      );
      const updatedResult: AiExecutionResult = {
        ...displayedResult,
        dataset: updatedDataset,
        outputRowCount: updatedDataset.rows.length,
      };
      const targetThreadId = activeThread.id;
      const targetResId = displayedResult.id;

      setThreads((prev) =>
        prev.map((t) =>
          t.id === targetThreadId
            ? {
                ...t,
                updatedAt: new Date().toISOString(),
                activeDataset: updatedDataset,
                messages: t.messages.map((m) =>
                  m.result?.id === targetResId ? { ...m, result: updatedResult } : m
                ),
                resultHistory: (t.resultHistory ?? []).map((r) =>
                  r.id === targetResId ? updatedResult : r
                ),
              }
            : t
        )
      );
      onNotify(
        rawInput.trim().startsWith('=')
          ? `Rumus "${rawInput.trim()}" diterapkan dan seluruh tabel dihitung ulang otomatis.`
          : `Nilai sel diperbarui dan rumus terkait dihitung ulang otomatis.`
      );
    },
    [activeThread, displayedResult, onNotify]
  );

  const handleRepairResultFormulas = useCallback(() => {
    if (!activeThread || !displayedResult?.dataset) return;
    const repaired = auditAndRepairDatasetFormulas(displayedResult.dataset, true);
    const updatedResult: AiExecutionResult = {
      ...displayedResult,
      dataset: repaired.dataset,
    };
    const targetThreadId = activeThread.id;
    const targetResId = displayedResult.id;

    setThreads((prev) =>
      prev.map((t) =>
        t.id === targetThreadId
          ? {
              ...t,
              updatedAt: new Date().toISOString(),
              activeDataset: repaired.dataset,
              messages: t.messages.map((m) =>
                m.result?.id === targetResId ? { ...m, result: updatedResult } : m
              ),
            }
          : t
      )
    );
    onNotify(repaired.detail);
  }, [activeThread, displayedResult, onNotify]);

  const handleEditWordDocument = useCallback(
    (updatedDoc: AiWordDocument) => {
      if (!activeThread || !displayedResult) return;
      const updatedResult: AiExecutionResult = {
        ...displayedResult,
        wordDocument: updatedDoc,
      };
      const targetThreadId = activeThread.id;
      const targetResId = displayedResult.id;

      setThreads((prev) =>
        prev.map((t) =>
          t.id === targetThreadId
            ? {
                ...t,
                updatedAt: new Date().toISOString(),
                activeDocument: updatedDoc,
                messages: t.messages.map((m) =>
                  m.result?.id === targetResId ? { ...m, result: updatedResult } : m
                ),
                resultHistory: (t.resultHistory ?? []).map((r) =>
                  r.id === targetResId ? updatedResult : r
                ),
              }
            : t
        )
      );
      onNotify('Perubahan dokumen Word disimpan dan siap diunduh.');
    },
    [activeThread, displayedResult, onNotify]
  );

  const handleDeleteCustomTemplate = useCallback(
    (id: string) => {
      setCustomTemplates((prev) => {
        const next = prev.filter((t) => t.id !== id);
        saveCustomTemplates(next);
        return next;
      });
      setSelectedTemplateIds((prev) => prev.filter((sid) => sid !== id));
      onNotify('Template tersimpan dihapus.');
    },
    [onNotify]
  );

  const handleCancelUpload = useCallback(() => {
    if (uploadAbortRef.current) {
      uploadAbortRef.current.abort();
      uploadAbortRef.current = null;
    }
    setUploadProgress(null);
  }, []);

  const ingestFiles = useCallback(
    async (files: File[]) => {
      if (files.length === 0) return;

      // Cancel any prior upload in flight cleanly
      if (uploadAbortRef.current) {
        uploadAbortRef.current.abort();
      }
      const controller = new AbortController();
      uploadAbortRef.current = controller;

      const loaded: AiUploadedFile[] = [];
      let wasCancelled = false;

      try {
        for (let i = 0; i < files.length; i += 1) {
          const file = files[i];
          if (controller.signal.aborted) {
            wasCancelled = true;
            break;
          }

          setUploadProgress({
            fileName: file.name,
            fileSize: file.size,
            loadedBytes: 0,
            percent: 0,
            rowsParsed: 0,
            stage: 'reading',
            fileIndex: i + 1,
            totalFiles: files.length,
          });

          try {
            const parsed = await processUploadedFileInWorker(file, {
              signal: controller.signal,
              onProgress: (p) => {
                if (controller.signal.aborted) return;
                setUploadProgress({
                  fileName: file.name,
                  fileSize: file.size,
                  loadedBytes: p.loadedBytes,
                  percent: p.percent,
                  rowsParsed: p.rowsParsed,
                  stage: p.stage,
                  speedMBps: p.speedMBps,
                  fileIndex: i + 1,
                  totalFiles: files.length,
                });
              },
            });
            loaded.push(parsed);
            setUploadedFiles((prev) => [...prev, parsed]);
          } catch (err) {
            if (err instanceof DOMException && err.name === 'AbortError') {
              wasCancelled = true;
              break;
            }
            onNotify(err instanceof Error ? err.message : `Gagal membaca file ${file.name}.`);
          }
        }
      } finally {
        if (uploadAbortRef.current === controller) {
          uploadAbortRef.current = null;
        }
        setUploadProgress(null);
      }

      if (wasCancelled) {
        onNotify(
          loaded.length > 0
            ? `Upload dibatalkan (${loaded.length} file sebelumnya tetap terlampir).`
            : 'Upload file dibatalkan.'
        );
        return;
      }

      if (loaded.some((f) => Boolean(f.dataset)) && activeThreadId) {
        setThreads((prev) =>
          prev.map((t) =>
            t.id === activeThreadId
              ? {
                  ...t,
                  activeDataset: undefined,
                }
              : t
          )
        );
      }

      if (loaded.length === 1) {
        const f = loaded[0];
        if (f.streamNote) {
          onNotify(f.streamNote);
        } else {
          onNotify(
            `File "${f.name}" (${formatFileSize(f.sizeBytes)}) berhasil dibaca (${
              f.dataset
                ? `${f.dataset.rows.length.toLocaleString('id-ID')} baris`
                : 'Dokumen Word'
            }).`
          );
        }
      } else if (loaded.length > 1) {
        const totalSize = loaded.reduce((acc, f) => acc + f.sizeBytes, 0);
        onNotify(
          `${loaded.length} file (${formatFileSize(totalSize)}) berhasil diupload dan siap diproses.`
        );
      }
    },
    [activeThreadId, onNotify]
  );

  const handleFileChange = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const files = e.target.files ? Array.from(e.target.files) : [];
    e.target.value = '';
    await ingestFiles(files);
  };

  const handleComposerDragEnter = (e: React.DragEvent<HTMLFormElement>) => {
    e.preventDefault();
    e.stopPropagation();
    dragCounterRef.current += 1;
    if (e.dataTransfer.types.includes('Files')) {
      setIsDragOver(true);
    }
  };

  const handleComposerDragOver = (e: React.DragEvent<HTMLFormElement>) => {
    e.preventDefault();
    e.stopPropagation();
    e.dataTransfer.dropEffect = 'copy';
  };

  const handleComposerDragLeave = (e: React.DragEvent<HTMLFormElement>) => {
    e.preventDefault();
    e.stopPropagation();
    dragCounterRef.current = Math.max(0, dragCounterRef.current - 1);
    if (dragCounterRef.current === 0) {
      setIsDragOver(false);
    }
  };

  const handleComposerDrop = (e: React.DragEvent<HTMLFormElement>) => {
    e.preventDefault();
    e.stopPropagation();
    dragCounterRef.current = 0;
    setIsDragOver(false);
    const files = e.dataTransfer.files ? Array.from(e.dataTransfer.files) : [];
    if (files.length > 0) {
      void ingestFiles(files);
    }
  };

  const toggleTemplateSelection = (id: string) => {
    setSelectedTemplateIds((prev) =>
      prev.includes(id) ? prev.filter((x) => x !== id) : [...prev, id]
    );
  };

  const handleNewThread = () => {
    const fresh = createEmptyThread();
    setThreads((prev) => [fresh, ...prev]);
    setActiveThreadId(fresh.id);
    setActiveResultId(null);
    setResultExpanded(false);
    setMobilePanel('chat');
    setHistoryRailOpen(false);
  };

  const handleClearActiveContext = useCallback(() => {
    if (!activeThread) return;
    const targetId = activeThread.id;
    setThreads((prev) =>
      prev.map((t) =>
        t.id === targetId
          ? {
              ...t,
              activeDataset: undefined,
              activeDocument: undefined,
            }
          : t
      )
    );
  }, [activeThread]);

  const handleDeleteThread = (threadId: string) => {
    setThreads((prev) => {
      const remaining = prev.filter((t) => t.id !== threadId);
      if (remaining.length === 0) {
        const fresh = createEmptyThread();
        setActiveThreadId(fresh.id);
        return [fresh];
      }
      if (activeThreadId === threadId) {
        setActiveThreadId(remaining[0].id);
      }
      return remaining;
    });
  };

  const executeApprovedPlan = useCallback(
    async (params: {
      plan: AiCommandPlan;
      promptLabel: string;
      targetThreadId: string;
      currentActiveDataset?: AiDataset;
      currentActiveDocument?: AiWordDocument;
    }) => {
      const {
        plan,
        promptLabel,
        targetThreadId,
        currentActiveDataset,
        currentActiveDocument,
      } = params;

      const rawExecResult = executeCommandPlan(plan, {
        catalog,
        uploadedFiles,
        activeDataset: currentActiveDataset,
        activeDocument: currentActiveDocument,
        memory: persistentMemory,
      });

      const execResult: AiExecutionResult = {
        ...rawExecResult,
        sourcePrompt: promptLabel,
      };

      // Update Persistent Memory: saved formats, usage count, learned patterns & job history
      setPersistentMemory((prev) => {
        let next = prev;

        const appliedFmtStep = plan.steps.find(
          (s) => s.action === 'apply_saved_format' && s.formatName
        );
        if (appliedFmtStep?.formatName) {
          const matched = findSavedFormatByName(next, appliedFmtStep.formatName);
          if (matched) next = incrementFormatUsage(next, matched.id);
        }

        if (execResult.requestedSaveFormatName) {
          const stepsToSave =
            execResult.executedSteps &&
            execResult.executedSteps.some(
              (s) => s.action !== 'select_source' && s.action !== 'save_format'
            )
              ? execResult.executedSteps
              : lastExecutableSteps;
          if (stepsToSave.length > 0) {
            next = upsertSavedFormat(next, execResult.requestedSaveFormatName, stepsToSave).memory;
          }
        }

        if (execResult.status !== 'error' && execResult.executedSteps?.length) {
          next = recordLearnedPattern(next, execResult.executedSteps);
        }

        next = appendJobHistory(next, {
          prompt: promptLabel.slice(0, 140),
          summary: execResult.summary.slice(0, 220),
          status: execResult.status,
          processedRows: execResult.processedRowCount,
          outputRows: execResult.outputRowCount,
        });

        return next;
      });

      if (execResult.requestedSaveFormatName) {
        onNotify(`Format "${execResult.requestedSaveFormatName}" berhasil disimpan ke Memori.`);
      }

      if (execResult.requestedSaveTemplateName && execResult.dataset) {
        handleSaveAsTemplate(execResult.requestedSaveTemplateName, execResult.dataset);
      }

      // Auto-trigger download only if user explicitly commanded "download dalam format Excel/Word/PDF"
      if (execResult.requestedExport === 'xlsx' && execResult.dataset) {
        const fname = await downloadDatasetAsExcel(execResult.dataset);
        onNotify(`File Excel "${fname}" mulai diunduh.`);
      } else if (execResult.requestedExport === 'xls' && execResult.dataset) {
        const fname = downloadDatasetAsXls(execResult.dataset);
        onNotify(`File Excel 97–2003 "${fname}" mulai diunduh.`);
      } else if (execResult.requestedExport === 'docx') {
        const doc =
          execResult.wordDocument ??
          (execResult.dataset
            ? convertDatasetToWordDocument(execResult.dataset, { isReport: false })
            : null);
        if (doc) {
          const fname = await downloadWordDocumentAsDocx(doc);
          onNotify(`Dokumen Word "${fname}" mulai diunduh.`);
        }
      } else if (
        execResult.requestedExport === 'pdf' &&
        (execResult.wordDocument || execResult.dataset)
      ) {
        const fname = downloadAsPdf({
          document: execResult.wordDocument,
          dataset: execResult.dataset,
        });
        onNotify(`Dokumen PDF "${fname}" mulai diunduh.`);
      }

      const assistantMsg: AiChatMessage = {
        id: `msg-a-${Date.now()}`,
        role: 'assistant',
        content: execResult.summary,
        timestamp: new Date().toISOString(),
        result: execResult,
      };

      setThreads((prev) =>
        prev.map((t) =>
          t.id === targetThreadId
            ? {
                ...t,
                updatedAt: new Date().toISOString(),
                activeDataset: execResult.dataset ?? t.activeDataset,
                activeDocument: execResult.wordDocument ?? t.activeDocument,
                resultHistory: [...(t.resultHistory ?? []), execResult].slice(-12),
                messages: [...t.messages, assistantMsg],
              }
            : t
        )
      );
      setActiveResultId(execResult.id);
      scrollToLatest();
    },
    [
      catalog,
      uploadedFiles,
      persistentMemory,
      lastExecutableSteps,
      handleSaveAsTemplate,
      onNotify,
      scrollToLatest,
    ]
  );

  const handleCombineSelectedAsSheets = useCallback(
    async (downloadNow = false) => {
      if (isRunning || !activeThread) return;
      const sourceIds: string[] = [...selectedTemplateIds];
      const spreadsheetUploads = uploadedFiles.filter((f) => Boolean(f.dataset));
      if (sourceIds.length < 2 && spreadsheetUploads.length > 0) {
        for (const f of spreadsheetUploads) {
          if (!sourceIds.includes(f.id)) sourceIds.push(f.id);
        }
      }
      if (sourceIds.length === 0) {
        onNotify('Centang minimal 1 template atau upload file terlebih dahulu.');
        return;
      }

      const selectedLabels = sourceIds.map((id) => {
        const tpl = catalog.descriptors.find((d) => d.id === id);
        if (tpl) return `Template ${tpl.index} (${tpl.name})`;
        const up = uploadedFiles.find((f) => f.id === id);
        return up?.name ?? id;
      });

      const promptLabel = downloadNow
        ? `Buatkan dan unduh 1 file Excel (.xlsx) masing-masing sheet dari pilihan: ${selectedLabels.join(', ')}`
        : `Buatkan hasil dari pilihan yang dicentang (${selectedLabels.join(', ')}) menjadi 1 file namun masing-masing sheet`;

      const targetThreadId = activeThread.id;
      const consumedIds = [...selectedTemplateIds];
      setTemplatePickerOpen(false);
      setSelectedTemplateIds([]);
      setIsRunning(true);

      const userMsg: AiChatMessage = {
        id: `msg-u-${Date.now()}`,
        role: 'user',
        content: promptLabel,
        timestamp: new Date().toISOString(),
        attachedTemplateIds: consumedIds.length > 0 ? consumedIds : undefined,
      };

      setThreads((prev) =>
        prev.map((t) =>
          t.id === targetThreadId
            ? {
                ...t,
                title: t.messages.length === 0 ? `Multi-Sheet (${sourceIds.length} Sheet)` : t.title,
                updatedAt: new Date().toISOString(),
                messages: [...t.messages, userMsg],
              }
            : t
        )
      );
      scrollToLatest();

      const plan: AiCommandPlan = {
        intentSummary: `Menyatukan ${sourceIds.length} pilihan ke dalam 1 file Excel (masing-masing sheet terpisah)`,
        engineUsed: 'local',
        steps: [
          {
            action: 'combine_sheets',
            label: `Menyatukan ${sourceIds.length} pilihan ke dalam 1 file Excel (masing-masing sheet terpisah)`,
            sources: sourceIds,
          },
          ...(downloadNow
            ? [
                {
                  action: 'export_file' as const,
                  label: 'Menyiapkan unduhan file Excel (.xlsx)',
                  exportFormat: 'xlsx' as const,
                },
              ]
            : []),
        ],
        outputSpec: {
          outputType: 'multi_sheet_excel',
          strictColumnMode: false,
          includePercentage: false,
          includeRowCount: false,
          includeTotalRow: false,
          includeChart: false,
          includeConclusion: false,
          includeSourceColumn: false,
          requestedFileFormat: downloadNow ? 'xlsx' : undefined,
          originalPrompt: promptLabel,
        },
      };

      try {
        await executeApprovedPlan({
          plan,
          promptLabel,
          targetThreadId,
          currentActiveDataset: effectiveActiveDataset,
          currentActiveDocument: effectiveActiveDocument,
        });
      } finally {
        setIsRunning(false);
      }
    },
    [
      isRunning,
      activeThread,
      selectedTemplateIds,
      uploadedFiles,
      catalog.descriptors,
      onNotify,
      scrollToLatest,
      executeApprovedPlan,
      effectiveActiveDataset,
      effectiveActiveDocument,
    ]
  );

  const handleReprocessResult = useCallback(
    (result: AiExecutionResult) => {
      if (!activeThread || isRunning) return;
      const promptText =
        result.sourcePrompt ||
        result.outputSpec?.originalPrompt ||
        result.wordDocument?.title ||
        result.dataset?.name ||
        '';

      setInputValue(promptText);
      setMobilePanel('chat');
      setResultExpanded(false);
      requestAnimationFrame(() => {
        textareaRef.current?.focus();
      });
    },
    [activeThread, isRunning]
  );

  const runCommand = useCallback(
    async (rawPrompt: string, overrideActiveDataset?: AiDataset) => {
      const trimmed = rawPrompt.trim();
      if (!trimmed || isRunning || !activeThread) return;

      const consumedTemplateIds = [...selectedTemplateIds];
      const currentActiveDataset = overrideActiveDataset ?? effectiveActiveDataset;
      const currentActiveDocument = effectiveActiveDocument;

      setInputValue('');
      setSelectedTemplateIds([]);
      setTemplatePickerOpen(false);
      setIsRunning(true);

      const userMsg: AiChatMessage = {
        id: `msg-u-${Date.now()}`,
        role: 'user',
        content: trimmed,
        timestamp: new Date().toISOString(),
        attachedTemplateIds: consumedTemplateIds.length > 0 ? consumedTemplateIds : undefined,
        attachedFileNames: uploadedFiles.length > 0 ? uploadedFiles.map((f) => f.name) : undefined,
      };

      const targetThreadId = activeThread.id;
      const recentHistory = activeThread.messages.slice(-6).map((m) => ({
        role: m.role,
        content: m.content.slice(0, 300),
      }));

      setThreads((prev) =>
        prev.map((t) =>
          t.id === targetThreadId
            ? {
                ...t,
                title: t.messages.length === 0 ? trimmed.slice(0, 48) : t.title,
                updatedAt: new Date().toISOString(),
                messages: [...t.messages, userMsg],
              }
            : t
        )
      );
      scrollToLatest();

      try {
        const interpretCtx = {
          prompt: trimmed,
          selectedTemplateIds: consumedTemplateIds,
          catalog,
          uploadedFiles,
          activeDataset: currentActiveDataset,
          activeDocument: currentActiveDocument,
          activeDocumentTitle: currentActiveDocument?.title,
          memory: persistentMemory,
          recentHistory,
        };

        const plan =
          engineMode === 'local'
            ? interpretCommandLocally(interpretCtx)
            : await interpretCommandWithGemini(interpretCtx, engineMode);

        // If AI genuinely needs clarification before running, show interactive clarification options
        if (plan.clarification) {
          const clarMsg: AiChatMessage = {
            id: `msg-c-${Date.now()}`,
            role: 'assistant',
            content: plan.clarification.question,
            clarification: plan.clarification,
            timestamp: new Date().toISOString(),
          };
          setThreads((prev) =>
            prev.map((t) =>
              t.id === targetThreadId
                ? {
                    ...t,
                    updatedAt: new Date().toISOString(),
                    messages: [...t.messages, clarMsg],
                  }
                : t
            )
          );
          scrollToLatest();
          return;
        }

        // Execute user's command directly without blocking behind a pre-execution preview notification
        await executeApprovedPlan({
          plan,
          promptLabel: trimmed,
          targetThreadId,
          currentActiveDataset,
          currentActiveDocument,
        });
      } catch (err) {
        const errorText =
          err instanceof Error ? err.message : 'Terjadi kendala saat memproses perintah.';
        const errMsg: AiChatMessage = {
          id: `msg-e-${Date.now()}`,
          role: 'assistant',
          content: errorText,
          errorDetail: errorText,
          timestamp: new Date().toISOString(),
        };
        setThreads((prev) =>
          prev.map((t) =>
            t.id === targetThreadId
              ? {
                  ...t,
                  updatedAt: new Date().toISOString(),
                  messages: [...t.messages, errMsg],
                }
              : t
          )
        );
        scrollToLatest();
      } finally {
        setIsRunning(false);
      }
    },
    [
      isRunning,
      activeThread,
      selectedTemplateIds,
      effectiveActiveDataset,
      effectiveActiveDocument,
      uploadedFiles,
      catalog,
      persistentMemory,
      engineMode,
      executeApprovedPlan,
      scrollToLatest,
    ]
  );

  const handleSubmitForm = (e: React.FormEvent) => {
    e.preventDefault();
    void runCommand(inputValue);
  };

  const handleTextareaKeyDown = (e: React.KeyboardEvent<HTMLTextAreaElement>) => {
    if (e.key === 'Enter' && !e.shiftKey) {
      e.preventDefault();
      void runCommand(inputValue);
    }
  };

  const selectedDescriptors = useMemo(
    () => catalog.descriptors.filter((d) => selectedTemplateIds.includes(d.id)),
    [catalog.descriptors, selectedTemplateIds]
  );

  const memoryBadgeCount =
    persistentMemory.savedFormats.length +
    persistentMemory.preferences.filter((p) => p.enabled).length;

  return (
    <div className="flex-1 h-[calc(100vh-56px)] lg:h-full min-h-0 flex bg-white overflow-hidden relative">
      {/* Collapsible Left Rail: Conversation History & Saved Templates */}
      {historyRailOpen && (
        <aside
          aria-label="Riwayat Percakapan dan Template"
          className="w-[260px] max-w-[82vw] shrink-0 border-r border-neutral-200/80 bg-[var(--surface-panel)] flex flex-col z-20 absolute lg:static inset-y-0 left-0 shadow-xl lg:shadow-none"
        >
          <div className="px-3 py-2.5 border-b border-neutral-200/75 flex items-center justify-between gap-2">
            <button
              type="button"
              onClick={handleNewThread}
              className="saas-btn-primary flex-1 h-8 px-3 rounded-md inline-flex items-center justify-center gap-1.5 text-[12px] font-medium"
            >
              <MessageSquarePlus className="w-3.5 h-3.5" />
              <span>Percakapan Baru</span>
            </button>
            <button
              type="button"
              onClick={() => setHistoryRailOpen(false)}
              aria-label="Tutup panel riwayat"
              className="saas-btn-ghost h-8 w-8 rounded-md inline-flex items-center justify-center shrink-0"
            >
              <X className="w-3.5 h-3.5" />
            </button>
          </div>

          <div className="flex-1 overflow-y-auto sidebar-scroll p-2.5 space-y-5">
            <div>
              <div className="px-2 mb-1.5 text-[11px] font-semibold text-neutral-400">
                Riwayat Percakapan
              </div>
              <div className="space-y-0.5">
                {threads.map((t) => {
                  const isCurr = t.id === activeThread?.id;
                  return (
                    <div
                      key={t.id}
                      className={`group flex items-center gap-1 rounded-md px-2 py-1.5 transition-colors ${
                        isCurr
                          ? 'bg-black/[0.06] text-neutral-950 font-medium'
                          : 'text-neutral-600 hover:bg-black/[0.035] hover:text-neutral-950'
                      }`}
                    >
                      <button
                        type="button"
                        onClick={() => {
                          setActiveThreadId(t.id);
                          setActiveResultId(null);
                          setMobilePanel('chat');
                        }}
                        className="flex-1 min-w-0 text-left text-[12.5px] truncate"
                      >
                        {t.title}
                      </button>
                      <button
                        type="button"
                        onClick={() => handleDeleteThread(t.id)}
                        aria-label={`Hapus percakapan ${t.title}`}
                        className="opacity-0 group-hover:opacity-100 focus:opacity-100 p-1 rounded text-neutral-400 hover:text-rose-600 transition-opacity shrink-0"
                      >
                        <Trash2 className="w-3 h-3" />
                      </button>
                    </div>
                  );
                })}
              </div>
            </div>

            <div>
              <div className="px-2 mb-1.5 text-[11px] font-semibold text-neutral-400">
                Template Tersedia ({catalog.descriptors.length})
              </div>
              <div className="space-y-0.5">
                {catalog.descriptors.map((tpl) => {
                  const checked = selectedTemplateIds.includes(tpl.id);
                  return (
                    <div
                      key={tpl.id}
                      className={`group flex items-center gap-1.5 rounded-md px-2 py-1.5 text-[12px] transition-colors ${
                        checked
                          ? 'bg-indigo-50/80 text-indigo-950'
                          : 'text-neutral-600 hover:bg-black/[0.035]'
                      }`}
                    >
                      <button
                        type="button"
                        onClick={() => toggleTemplateSelection(tpl.id)}
                        className="flex-1 min-w-0 flex items-center justify-between gap-1.5 text-left"
                      >
                        <span className="truncate font-medium">
                          {tpl.index}. {tpl.name}
                        </span>
                        <span className="font-mono tabular-nums text-[10.5px] text-neutral-400 shrink-0">
                          {tpl.rowCount}
                        </span>
                      </button>
                      {tpl.sourceType === 'custom-template' && (
                        <button
                          type="button"
                          onClick={() => handleDeleteCustomTemplate(tpl.id)}
                          aria-label={`Hapus template ${tpl.name}`}
                          className="opacity-0 group-hover:opacity-100 focus:opacity-100 p-0.5 text-neutral-400 hover:text-rose-600 shrink-0"
                        >
                          <Trash2 className="w-3 h-3" />
                        </button>
                      )}
                    </div>
                  );
                })}
              </div>
            </div>
          </div>
        </aside>
      )}

      {/* Main Split Container: Chat Stream + Live Result Viewer */}
      <div className="flex-1 min-w-0 flex flex-col lg:flex-row overflow-hidden">
        {/* Left/Center Chat Column */}
        <div
          className={`flex-1 min-w-0 flex flex-col bg-white overflow-hidden ${
            displayedResult && resultExpanded ? 'hidden' : ''
          } ${displayedResult && mobilePanel === 'result' ? 'hidden lg:flex' : 'flex'}`}
        >
          {/* Compact Workspace Sub-Header */}
          <div className="px-3 sm:px-4 py-2 border-b border-neutral-200/80 bg-[var(--surface-panel)] flex items-center justify-between gap-1.5 shrink-0">
            <div className="flex items-center gap-1 min-w-0">
              <button
                type="button"
                onClick={() => setHistoryRailOpen((p) => !p)}
                aria-label="Buka riwayat percakapan"
                className="saas-btn-secondary h-7 px-2 rounded-md inline-flex items-center gap-1 text-[11.5px] font-medium shrink-0"
              >
                <History className="w-3.5 h-3.5 text-neutral-500" />
                <span className="hidden xl:inline">Riwayat</span>
              </button>
              <button
                type="button"
                onClick={() => setMemoryPanelOpen(true)}
                aria-label="Buka Memori AI"
                data-testid="open-memory-btn"
                className="saas-btn-secondary h-7 px-2 rounded-md inline-flex items-center gap-1 text-[11.5px] font-medium shrink-0"
              >
                <Brain className="w-3.5 h-3.5 text-indigo-600" />
                <span>Memori</span>
                {memoryBadgeCount > 0 && (
                  <span className="font-mono text-[10px] text-indigo-700 bg-indigo-50 px-1 rounded">
                    {memoryBadgeCount}
                  </span>
                )}
              </button>
              <button
                type="button"
                onClick={() => void runCommand('Uji kompatibilitas 13 kategori rumus Excel')}
                aria-label="Uji Kompatibilitas 13 Kategori Rumus Excel"
                data-testid="run-compat-test-btn"
                className="saas-btn-secondary h-7 px-2 rounded-md inline-flex items-center gap-1 text-[11.5px] font-medium shrink-0"
              >
                <FlaskConical className="w-3.5 h-3.5 text-emerald-600" />
                <span className="hidden sm:inline">Uji Rumus</span>
              </button>
              <button
                type="button"
                onClick={handleNewThread}
                className="saas-btn-ghost h-7 px-2 rounded-md inline-flex items-center gap-1 text-[11.5px] font-medium shrink-0"
              >
                <MessageSquarePlus className="w-3.5 h-3.5 text-neutral-500" />
                <span className="hidden xl:inline">Baru</span>
              </button>
            </div>

            <div className="flex items-center gap-1.5 shrink-0">
              {displayedResult && (
                <button
                  type="button"
                  onClick={() => setMobilePanel('result')}
                  className="lg:hidden saas-btn-primary h-7 px-2.5 rounded-md inline-flex items-center gap-1.5 text-[12px] font-medium"
                >
                  <Table2 className="w-3.5 h-3.5" />
                  <span>Hasil</span>
                </button>
              )}

              <div className="flex items-center gap-1">
                <Cpu className="w-3.5 h-3.5 text-neutral-400 hidden xl:block" />
                <select
                  aria-label="Pilih mesin pemrosesan AI"
                  value={engineMode}
                  onChange={(e) => setEngineMode(e.target.value as AiEngineMode)}
                  className="saas-input h-7 pl-2 pr-6 rounded-md text-[11.5px] font-medium text-neutral-700 max-w-[165px]"
                >
                  <option value="local">Mesin Lokal (Gratis)</option>
                  <option value="gemini-4-hydrogen">
                    Gemini 4 Hydrogen{geminiConfigured ? '' : ' (Butuh API Key)'}
                  </option>
                  <option value="gemini-3.5-flash-lite">
                    Gemini 3.5 Flash Lite{geminiConfigured ? '' : ' (Butuh API Key)'}
                  </option>
                </select>
              </div>
            </div>
          </div>

          {/* Conversation Stream */}
          <div className="flex-1 overflow-y-auto subtle-scroll px-3 sm:px-6 py-5">
            {!activeThread || activeThread.messages.length === 0 ? (
              <div className="max-w-2xl mx-auto pt-4 sm:pt-8 pb-6">
                <div className="flex items-center gap-2.5">
                  <div className="w-9 h-9 rounded-lg bg-neutral-900 text-white flex items-center justify-center shrink-0">
                    <Sparkles className="w-4 h-4" />
                  </div>
                  <div>
                    <h2 className="text-[17px] font-semibold tracking-tight text-neutral-950">
                      AI Work Agent Operasional
                    </h2>
                    <p className="text-[12.5px] text-neutral-500 mt-0.5">
                      Perintahkan dalam bahasa sehari-hari untuk menggabungkan file berbeda struktur, menghitung otomatis, menyimpan format ke Memori, memeriksa akurasi, hingga menyusun laporan Excel & Word.
                    </p>
                  </div>
                </div>

                {/* Starter Command Cards */}
                <div className="mt-6 grid grid-cols-1 sm:grid-cols-2 gap-2.5">
                  {STARTER_COMMANDS.map((item) => (
                    <button
                      key={item.title}
                      type="button"
                      onClick={() => void runCommand(item.prompt)}
                      className="group text-left p-3.5 rounded-lg border border-neutral-200/90 bg-white hover:bg-[var(--surface-sidebar)] hover:border-neutral-300 transition-colors"
                    >
                      <div className="text-[11px] font-medium text-indigo-600">{item.category}</div>
                      <div className="text-[13px] font-semibold text-neutral-900 mt-0.5 leading-snug">
                        {item.title}
                      </div>
                      <div className="text-[11.5px] text-neutral-500 mt-1 line-clamp-2">
                        “{item.prompt}”
                      </div>
                    </button>
                  ))}
                </div>
              </div>
            ) : (
              <div className="max-w-2xl mx-auto space-y-5 pb-4">
                {activeThread.messages.map((msg) => {
                  const isUser = msg.role === 'user';
                  const isSelectedResult =
                    msg.result && displayedResult && msg.result.id === displayedResult.id;

                  return (
                    <div
                      key={msg.id}
                      className={`flex ${isUser ? 'justify-end' : 'justify-start'}`}
                    >
                      {isUser ? (
                        <div className="max-w-[85%] rounded-2xl rounded-br-sm bg-neutral-900 text-white px-4 py-2.5 text-[13px] leading-relaxed">
                          <div>{msg.content}</div>
                          {((msg.attachedTemplateIds && msg.attachedTemplateIds.length > 0) ||
                            (msg.attachedFileNames && msg.attachedFileNames.length > 0)) && (
                            <div className="mt-2 pt-1.5 border-t border-white/15 flex flex-wrap gap-1.5 text-[11px] text-neutral-300">
                              {msg.attachedTemplateIds?.map((tid) => {
                                const desc = catalog.descriptors.find((d) => d.id === tid);
                                return (
                                  <span key={tid} className="inline-flex items-center gap-1">
                                    <Layers className="w-3 h-3" />
                                    {desc ? desc.name : tid}
                                  </span>
                                );
                              })}
                              {msg.attachedFileNames?.map((fname) => (
                                <span key={fname} className="inline-flex items-center gap-1">
                                  <Paperclip className="w-3 h-3" />
                                  {fname}
                                </span>
                              ))}
                            </div>
                          )}
                        </div>
                      ) : (
                        <div className="w-full flex items-start gap-2.5">
                          <div className="w-7 h-7 rounded-md bg-neutral-100 border border-neutral-200/80 text-neutral-700 flex items-center justify-center shrink-0 mt-0.5">
                            <Sparkles className="w-3.5 h-3.5" />
                          </div>
                          <div className="flex-1 min-w-0 space-y-2.5">
                            {msg.errorDetail ? (
                              <div
                                role="alert"
                                className="p-3 rounded-lg bg-rose-50 border border-rose-200/80 text-[12.5px] text-rose-900 flex items-start gap-2"
                              >
                                <AlertCircle className="w-4 h-4 text-rose-600 shrink-0 mt-0.5" />
                                <div className="space-y-1.5">
                                  <div>{msg.errorDetail}</div>
                                  {engineMode !== 'local' && (
                                    <button
                                      type="button"
                                      onClick={() => setEngineMode('local')}
                                      className="text-[12px] font-semibold text-rose-800 underline hover:text-rose-950"
                                    >
                                      Beralih ke Mesin Lokal (Gratis)
                                    </button>
                                  )}
                                </div>
                              </div>
                            ) : msg.clarification ? (
                              <div
                                data-testid="ai-clarification-card"
                                className="p-3.5 rounded-lg border border-indigo-200/90 bg-indigo-50/40 space-y-2.5"
                              >
                                <div className="flex items-start gap-2">
                                  <HelpCircle className="w-4 h-4 text-indigo-600 shrink-0 mt-0.5" />
                                  <div>
                                    <div className="text-[13px] font-medium text-neutral-900">
                                      {msg.clarification.question}
                                    </div>
                                    <div className="text-[11.5px] text-neutral-500 mt-0.5">
                                      {msg.clarification.reason}
                                    </div>
                                  </div>
                                </div>
                                {msg.clarification.options.length > 0 && (
                                  <div className="flex flex-wrap gap-1.5">
                                    {msg.clarification.options.map((opt) => (
                                      <button
                                        key={opt.label}
                                        type="button"
                                        onClick={() => void runCommand(opt.command)}
                                        className="px-2.5 py-1.5 rounded-md border border-indigo-200 bg-white hover:bg-indigo-50 text-[12px] font-medium text-indigo-900 transition-colors"
                                      >
                                        {opt.label}
                                      </button>
                                    ))}
                                  </div>
                                )}
                              </div>
                            ) : (
                              <>
                                <p className="text-[13px] text-neutral-800 leading-relaxed">
                                  {msg.content}
                                </p>

                                {msg.result && (
                                  <div
                                    className={`rounded-lg border p-3 transition-colors ${
                                      isSelectedResult
                                        ? 'border-indigo-300 bg-indigo-50/25'
                                        : 'border-neutral-200/90 bg-[var(--surface-panel)]'
                                    }`}
                                  >
                                    <div className="flex flex-wrap items-center justify-between gap-2">
                                      <div className="flex items-center gap-2 min-w-0">
                                        <CheckCircle2 className="w-4 h-4 text-emerald-600 shrink-0" />
                                        <span className="text-[12.5px] font-semibold text-neutral-900 truncate">
                                          {msg.result.wordDocument?.title ||
                                            msg.result.dataset?.name ||
                                            'Hasil Pekerjaan'}
                                        </span>
                                      </div>
                                      <div className="flex items-center gap-1.5 shrink-0">
                                        {msg.result.selfCheck && (
                                          <span
                                            className={`inline-flex items-center gap-1 text-[10.5px] font-medium px-1.5 py-0.5 rounded ${
                                              msg.result.selfCheck.overallStatus === 'pass'
                                                ? 'bg-emerald-50 text-emerald-700'
                                                : 'bg-amber-50 text-amber-700'
                                            }`}
                                          >
                                            <ShieldCheck className="w-3 h-3" />
                                            <span>
                                              {msg.result.selfCheck.overallStatus === 'pass'
                                                ? 'Terverifikasi'
                                                : 'Cek Audit'}
                                            </span>
                                          </span>
                                        )}
                                        <button
                                          type="button"
                                          onClick={() => {
                                            setActiveResultId(msg.result!.id);
                                            setMobilePanel('result');
                                            if (activeThread && (msg.result?.dataset || msg.result?.wordDocument)) {
                                              const targetId = activeThread.id;
                                              setThreads((prev) =>
                                                prev.map((t) =>
                                                  t.id === targetId
                                                    ? {
                                                        ...t,
                                                        activeDataset: msg.result!.dataset ?? t.activeDataset,
                                                        activeDocument: msg.result!.wordDocument ?? t.activeDocument,
                                                      }
                                                    : t
                                                )
                                              );
                                            }
                                          }}
                                          className="saas-btn-secondary h-7 px-2.5 rounded-md text-[11.5px] font-medium"
                                        >
                                          {isSelectedResult ? 'Sedang Ditampilkan' : 'Buka Hasil'}
                                        </button>
                                      </div>
                                    </div>

                                    <div className="mt-2 space-y-1">
                                      {msg.result.stepLogs.map((s) => (
                                        <div
                                          key={s.stepNumber}
                                          className="text-[11.5px] text-neutral-600 flex items-baseline gap-1.5"
                                        >
                                          <span className="font-mono text-neutral-400 shrink-0">
                                            {s.stepNumber}.
                                          </span>
                                          <span>{s.detail}</span>
                                        </div>
                                      ))}
                                    </div>
                                  </div>
                                )}

                                {msg.result &&
                                  (msg.result.suggestedFollowUps.length > 0 || msg.result.dataset) && (() => {
                                    const resultDataset = msg.result.dataset;
                                    const hasStatusCol = hasStatusColumnInDataset(resultDataset);
                                    const displayFollowUps: string[] = [];
                                    if (hasStatusCol) {
                                      displayFollowUps.push('Status: Open saja');
                                    }
                                    for (const fup of msg.result.suggestedFollowUps) {
                                      if (
                                        !displayFollowUps.some(
                                          (existing) => existing.toLowerCase() === fup.toLowerCase()
                                        )
                                      ) {
                                        displayFollowUps.push(fup);
                                      }
                                    }
                                    const isManualOpen = manualOptionMsgId === msg.id;

                                    return (
                                      <div className="space-y-1.5 pt-0.5">
                                        <div className="flex flex-wrap items-center gap-1.5">
                                          {displayFollowUps.map((fup) => {
                                            const isOpenStatusChip =
                                              fup.toLowerCase() === 'status: open saja';
                                            return (
                                              <button
                                                key={fup}
                                                type="button"
                                                data-testid={
                                                  isOpenStatusChip
                                                    ? 'quick-status-open-btn'
                                                    : undefined
                                                }
                                                onClick={() =>
                                                  void runCommand(fup, resultDataset)
                                                }
                                                className={
                                                  isOpenStatusChip
                                                    ? 'px-2.5 py-1 rounded-md border border-emerald-200 bg-emerald-50/75 hover:bg-emerald-100/80 hover:border-emerald-300 text-[11.5px] font-medium text-emerald-800 transition-colors'
                                                    : 'px-2.5 py-1 rounded-md border border-neutral-200/90 bg-white hover:bg-neutral-50 hover:border-neutral-300 text-[11.5px] text-neutral-700 transition-colors'
                                                }
                                              >
                                                {fup}
                                              </button>
                                            );
                                          })}

                                          {resultDataset &&
                                            customQuickOptions.map((opt) => (
                                              <span
                                                key={opt}
                                                data-testid="custom-quick-option-chip"
                                                className="inline-flex items-center rounded-md border border-indigo-200 bg-indigo-50/60 text-[11.5px] text-indigo-800 transition-colors"
                                              >
                                                <button
                                                  type="button"
                                                  onClick={() =>
                                                    void runCommand(
                                                      normalizeManualOptionCommand(opt, resultDataset),
                                                      resultDataset
                                                    )
                                                  }
                                                  className="pl-2.5 pr-1.5 py-1 font-medium hover:text-indigo-950"
                                                >
                                                  {opt}
                                                </button>
                                                <button
                                                  type="button"
                                                  onClick={() => handleRemoveCustomQuickOption(opt)}
                                                  aria-label={`Hapus pilihan ${opt}`}
                                                  className="pr-1.5 pl-0.5 py-1 text-indigo-400 hover:text-indigo-700"
                                                >
                                                  <X className="w-3 h-3" />
                                                </button>
                                              </span>
                                            ))}

                                          {resultDataset && (
                                            <button
                                              type="button"
                                              data-testid="toggle-manual-option-btn"
                                              onClick={() => {
                                                if (isManualOpen) {
                                                  setManualOptionMsgId(null);
                                                  setManualOptionDraft('');
                                                } else {
                                                  setManualOptionMsgId(msg.id);
                                                  setManualOptionDraft('');
                                                }
                                              }}
                                              className={`inline-flex items-center gap-1 px-2.5 py-1 rounded-md border border-dashed text-[11.5px] font-medium transition-colors ${
                                                isManualOpen
                                                  ? 'border-indigo-400 bg-indigo-50 text-indigo-700'
                                                  : 'border-neutral-300 bg-white hover:bg-neutral-50 hover:border-indigo-300 text-neutral-700'
                                              }`}
                                            >
                                              <Plus className="w-3 h-3" />
                                              <span>Pilihan Manual</span>
                                            </button>
                                          )}
                                        </div>

                                        {resultDataset && isManualOpen && (
                                          <form
                                            data-testid="manual-option-form"
                                            onSubmit={(e) => {
                                              e.preventDefault();
                                              const cmd = normalizeManualOptionCommand(
                                                manualOptionDraft,
                                                resultDataset
                                              );
                                              if (!cmd) return;
                                              setManualOptionMsgId(null);
                                              setManualOptionDraft('');
                                              void runCommand(cmd, resultDataset);
                                            }}
                                            className="flex flex-wrap items-center gap-1.5 p-2 rounded-lg border border-indigo-200/90 bg-indigo-50/40"
                                          >
                                            <input
                                              type="text"
                                              value={manualOptionDraft}
                                              onChange={(e) =>
                                                setManualOptionDraft(e.target.value)
                                              }
                                              data-testid="manual-option-input"
                                              placeholder="Ketik status (mis. Closed, Pending) atau pilihan manual..."
                                              autoFocus
                                              className="flex-1 min-w-[210px] h-7 px-2.5 rounded-md border border-neutral-200 bg-white text-[11.5px] text-neutral-800 placeholder:text-neutral-400 focus:outline-none focus:border-indigo-400"
                                            />
                                            <button
                                              type="submit"
                                              data-testid="apply-manual-option-btn"
                                              disabled={!manualOptionDraft.trim() || isRunning}
                                              className="h-7 px-2.5 rounded-md bg-indigo-600 hover:bg-indigo-700 disabled:opacity-40 text-white text-[11.5px] font-medium transition-colors"
                                            >
                                              Terapkan
                                            </button>
                                            <button
                                              type="button"
                                              data-testid="save-manual-option-btn"
                                              disabled={!manualOptionDraft.trim()}
                                              onClick={() => {
                                                handleSaveCustomQuickOption(manualOptionDraft);
                                                setManualOptionDraft('');
                                              }}
                                              className="h-7 px-2.5 rounded-md border border-indigo-200 bg-white hover:bg-indigo-50 disabled:opacity-40 text-indigo-700 text-[11.5px] font-medium transition-colors"
                                            >
                                              + Simpan Pilihan
                                            </button>
                                            <button
                                              type="button"
                                              onClick={() => {
                                                setManualOptionMsgId(null);
                                                setManualOptionDraft('');
                                              }}
                                              aria-label="Tutup pilihan manual"
                                              className="h-7 w-7 inline-flex items-center justify-center rounded-md text-neutral-400 hover:text-neutral-600 hover:bg-white/80"
                                            >
                                              <X className="w-3.5 h-3.5" />
                                            </button>
                                          </form>
                                        )}
                                      </div>
                                    );
                                  })()}
                              </>
                            )}
                          </div>
                        </div>
                      )}
                    </div>
                  );
                })}

                {isRunning && (
                  <div className="flex items-center gap-2.5 text-[12.5px] text-neutral-500">
                    <div className="w-7 h-7 rounded-md bg-neutral-100 border border-neutral-200/80 flex items-center justify-center">
                      <Sparkles className="w-3.5 h-3.5 animate-pulse text-indigo-600" />
                    </div>
                    <span>Memproses perintah, menyelaraskan kolom & memeriksa hasil...</span>
                  </div>
                )}

                <div ref={chatEndRef} />
              </div>
            )}
          </div>

          {/* Bottom Chat Composer */}
          <div className="px-3 sm:px-6 pb-3.5 pt-2 border-t border-neutral-200/75 bg-white shrink-0">
            <div className="max-w-2xl mx-auto">
              {(selectedDescriptors.length > 0 ||
                uploadedFiles.length > 0 ||
                (effectiveActiveDataset && selectedDescriptors.length === 0)) && (
                <div className="mb-2 flex flex-wrap items-center gap-1.5">
                  {effectiveActiveDataset && selectedDescriptors.length === 0 && (
                    <span
                      data-testid="active-context-chip"
                      className="inline-flex items-center gap-1.5 pl-2 pr-1 py-0.5 rounded-md bg-neutral-100 border border-neutral-200/90 text-[11.5px] font-medium text-neutral-700"
                    >
                      <Table2 className="w-3 h-3 text-neutral-500 shrink-0" />
                      <span className="truncate max-w-[260px]">
                        Konteks Aktif: {effectiveActiveDataset.name} (
                        {effectiveActiveDataset.rows.length} brs)
                      </span>
                      <button
                        type="button"
                        onClick={handleClearActiveContext}
                        aria-label="Hapus konteks aktif"
                        data-testid="clear-active-context-btn"
                        className="p-0.5 rounded hover:bg-neutral-200 text-neutral-500"
                      >
                        <X className="w-3 h-3" />
                      </button>
                    </span>
                  )}
                  {selectedDescriptors.map((tpl) => (
                    <span
                      key={tpl.id}
                      className="inline-flex items-center gap-1.5 pl-2 pr-1 py-0.5 rounded-md bg-indigo-50 border border-indigo-200/80 text-[11.5px] font-medium text-indigo-900"
                    >
                      <Layers className="w-3 h-3 text-indigo-600" />
                      <span className="truncate max-w-[160px]">
                        T{tpl.index}: {tpl.name}
                      </span>
                      <button
                        type="button"
                        onClick={() => toggleTemplateSelection(tpl.id)}
                        aria-label={`Hapus pilihan template ${tpl.name}`}
                        className="p-0.5 rounded hover:bg-indigo-100 text-indigo-500"
                      >
                        <X className="w-3 h-3" />
                      </button>
                    </span>
                  ))}
                  {selectedDescriptors.length >= 2 && (
                    <button
                      type="button"
                      data-testid="chip-multisheet-btn"
                      disabled={isRunning}
                      onClick={() => void handleCombineSelectedAsSheets(false)}
                      title={`Satukan ${selectedDescriptors.length} template yang dicentang ke 1 file Excel dengan masing-masing sheet terpisah`}
                      className="inline-flex items-center gap-1 px-2 py-0.5 rounded-md bg-emerald-600 hover:bg-emerald-700 text-white text-[11.5px] font-medium transition-colors disabled:opacity-50"
                    >
                      <FileSpreadsheet className="w-3 h-3" />
                      <span>1 File ({selectedDescriptors.length} Sheet)</span>
                    </button>
                  )}
                  {uploadedFiles.map((file) => {
                    const loadedRows = file.dataset?.rows.length ?? 0;
                    const totalRows = file.totalSourceRows ?? loadedRows;
                    const rowMeta = file.dataset
                      ? file.isStreamSampled
                        ? `${loadedRows.toLocaleString('id-ID')}/${totalRows.toLocaleString('id-ID')} brs`
                        : `${loadedRows.toLocaleString('id-ID')} brs`
                      : 'Word';
                    return (
                      <span
                        key={file.id}
                        data-testid="uploaded-file-chip"
                        title={
                          file.streamNote ||
                          `${file.name} · ${formatFileSize(file.sizeBytes)} · ${rowMeta}`
                        }
                        className="inline-flex items-center gap-1.5 pl-2 pr-1 py-0.5 rounded-md bg-emerald-50 border border-emerald-200/80 text-[11.5px] font-medium text-emerald-900"
                      >
                        {file.kind === 'document' ? (
                          <FileText className="w-3 h-3 text-blue-600 shrink-0" />
                        ) : (
                          <FileSpreadsheet className="w-3 h-3 text-emerald-600 shrink-0" />
                        )}
                        <span className="truncate max-w-[160px]">{file.name}</span>
                        <span className="text-[10.5px] font-mono text-emerald-700/80 shrink-0">
                          {formatFileSize(file.sizeBytes)} · {rowMeta}
                        </span>
                        <button
                          type="button"
                          onClick={() =>
                            setUploadedFiles((prev) => prev.filter((f) => f.id !== file.id))
                          }
                          aria-label={`Hapus file ${file.name}`}
                          className="p-0.5 rounded hover:bg-emerald-100 text-emerald-600"
                        >
                          <X className="w-3 h-3" />
                        </button>
                      </span>
                    );
                  })}
                </div>
              )}

              {uploadProgress && (
                <div
                  data-testid="ai-upload-progress"
                  className="mb-2 px-3 py-2 rounded-lg border border-indigo-200/90 bg-indigo-50/40 space-y-1.5"
                >
                  <div className="flex items-center justify-between gap-2 text-[11.5px]">
                    <div className="flex items-center gap-1.5 min-w-0 text-neutral-800 font-medium">
                      <Loader2 className="w-3.5 h-3.5 text-indigo-600 animate-spin shrink-0" />
                      <span className="truncate">
                        {uploadProgress.totalFiles > 1
                          ? `[${uploadProgress.fileIndex}/${uploadProgress.totalFiles}] `
                          : ''}
                        {uploadProgress.fileName}
                      </span>
                      <span className="text-[11px] font-normal text-neutral-500 shrink-0">
                        ·{' '}
                        {uploadProgress.stage === 'reading'
                          ? 'Membaca stream'
                          : uploadProgress.stage === 'parsing'
                            ? 'Memproses tabel'
                            : 'Menyelesaikan'}
                      </span>
                    </div>
                    <div className="flex items-center gap-2 shrink-0">
                      <span className="font-mono text-[11px] text-indigo-700">
                        {formatFileSize(uploadProgress.loadedBytes)} /{' '}
                        {formatFileSize(uploadProgress.fileSize)} ({uploadProgress.percent}%)
                      </span>
                      <button
                        type="button"
                        onClick={handleCancelUpload}
                        data-testid="cancel-upload-btn"
                        className="text-[11px] font-medium text-rose-600 hover:text-rose-700 hover:underline"
                      >
                        Batalkan
                      </button>
                    </div>
                  </div>
                  <div className="w-full h-1.5 rounded-full bg-indigo-100 overflow-hidden">
                    <div
                      className="h-full bg-indigo-600 transition-all duration-150"
                      style={{ width: `${Math.max(4, uploadProgress.percent)}%` }}
                    />
                  </div>
                  <div className="flex items-center justify-between text-[10.5px] text-neutral-500 font-mono">
                    <span>
                      {uploadProgress.rowsParsed > 0
                        ? `${uploadProgress.rowsParsed.toLocaleString('id-ID')} baris dipindai`
                        : 'Menyiapkan pembacaan chunk...'}
                    </span>
                    {uploadProgress.speedMBps !== undefined && uploadProgress.speedMBps > 0 && (
                      <span>{uploadProgress.speedMBps.toFixed(1)} MB/s</span>
                    )}
                  </div>
                </div>
              )}

              <form
                onSubmit={handleSubmitForm}
                onDragEnter={handleComposerDragEnter}
                onDragOver={handleComposerDragOver}
                onDragLeave={handleComposerDragLeave}
                onDrop={handleComposerDrop}
                className={`relative rounded-xl border bg-white shadow-xs transition-all ${
                  isDragOver
                    ? 'border-indigo-500 ring-2 ring-indigo-500/20 bg-indigo-50/25'
                    : 'border-neutral-300/90 focus-within:border-indigo-500 focus-within:ring-2 focus-within:ring-indigo-500/15'
                }`}
              >
                {isDragOver && (
                  <div className="absolute inset-0 z-30 rounded-xl bg-white/92 backdrop-blur-[1px] border-2 border-dashed border-indigo-400 flex flex-col items-center justify-center gap-1 pointer-events-none">
                    <UploadCloud className="w-5 h-5 text-indigo-600" />
                    <div className="text-[12.5px] font-semibold text-indigo-950">
                      Lepaskan file di sini untuk diupload
                    </div>
                    <div className="text-[11px] text-neutral-500">
                      Mendukung file besar hingga 10 GB (Excel .xlsx/.xls/.xlsb, CSV, TSV, JSONL, Word)
                    </div>
                  </div>
                )}

                <textarea
                  ref={textareaRef}
                  rows={2}
                  value={inputValue}
                  onChange={(e) => setInputValue(e.target.value)}
                  onKeyDown={handleTextareaKeyDown}
                  placeholder="Ketik perintah Anda... (mis. Gabungkan kedua file ini, jumlahkan Qty berdasarkan kode barang, lalu buat laporan akhirnya)"
                  aria-label="Kolom perintah Asisten AI"
                  className="w-full resize-none bg-transparent px-3.5 pt-3 pb-1.5 text-[13px] text-neutral-900 placeholder:text-neutral-400 focus:outline-none leading-relaxed"
                />

                <div className="px-2.5 pb-2.5 pt-1 flex items-center justify-between gap-2">
                  <div className="flex items-center gap-1 relative" ref={templatePickerRef}>
                    <input
                      ref={fileInputRef}
                      type="file"
                      multiple
                      accept=".xlsx,.xls,.xlsb,.csv,.tsv,.txt,.json,.jsonl,.ndjson,.docx"
                      onChange={(e) => void handleFileChange(e)}
                      className="hidden"
                    />
                    <button
                      type="button"
                      onClick={() => fileInputRef.current?.click()}
                      disabled={Boolean(uploadProgress)}
                      className="saas-btn-ghost h-8 px-2.5 rounded-md inline-flex items-center gap-1.5 text-[12px] font-medium disabled:opacity-50"
                      title="Upload file besar hingga 10 GB — Excel (.xlsx/.xls/.xlsb), CSV, TSV, JSONL, atau Word (.docx). Bisa juga seret & lepas langsung ke kolom ini."
                    >
                      <Paperclip className="w-3.5 h-3.5 text-neutral-500" />
                      <span>Upload File</span>
                      <span className="hidden sm:inline text-[10.5px] font-normal text-neutral-400">
                        (hingga 10 GB)
                      </span>
                    </button>

                    <button
                      type="button"
                      onClick={() => setTemplatePickerOpen((p) => !p)}
                      aria-expanded={templatePickerOpen}
                      className={`h-8 px-2.5 rounded-md inline-flex items-center gap-1.5 text-[12px] font-medium transition-colors ${
                        templatePickerOpen || selectedTemplateIds.length > 0
                          ? 'bg-indigo-50 text-indigo-700 border border-indigo-200/80'
                          : 'saas-btn-ghost'
                      }`}
                    >
                      <Layers className="w-3.5 h-3.5" />
                      <span>
                        Pilih Template
                        {selectedTemplateIds.length > 0 ? ` (${selectedTemplateIds.length})` : ''}
                      </span>
                    </button>

                    {templatePickerOpen && (
                      <div className="absolute bottom-full left-0 mb-2 w-80 max-w-[85vw] bg-white border border-neutral-200/90 rounded-lg shadow-xl z-40 overflow-hidden">
                        <div className="px-3 py-2 border-b border-neutral-200/75 bg-[var(--surface-panel)] flex items-center justify-between">
                          <span className="text-[12px] font-semibold text-neutral-900">
                            Template Tersimpan ({catalog.descriptors.length})
                          </span>
                          {selectedTemplateIds.length > 0 && (
                            <button
                              type="button"
                              onClick={() => setSelectedTemplateIds([])}
                              className="text-[11px] text-indigo-600 hover:underline font-medium"
                            >
                              Reset
                            </button>
                          )}
                        </div>
                        <div className="max-h-64 overflow-y-auto subtle-scroll p-1.5 space-y-0.5">
                          {catalog.descriptors.map((tpl) => {
                            const checked = selectedTemplateIds.includes(tpl.id);
                            return (
                              <button
                                key={tpl.id}
                                type="button"
                                onClick={() => toggleTemplateSelection(tpl.id)}
                                className={`w-full px-2.5 py-2 rounded-md text-left flex items-start gap-2.5 transition-colors ${
                                  checked
                                    ? 'bg-indigo-50/80 text-indigo-950'
                                    : 'hover:bg-neutral-50 text-neutral-800'
                                }`}
                              >
                                <span
                                  className={`w-4 h-4 rounded border mt-0.5 flex items-center justify-center shrink-0 ${
                                    checked
                                      ? 'bg-neutral-900 border-neutral-900 text-white'
                                      : 'border-neutral-300 bg-white'
                                  }`}
                                >
                                  {checked && <Check className="w-3 h-3" />}
                                </span>
                                <div className="min-w-0 flex-1">
                                  <div className="flex items-center justify-between gap-2">
                                    <span className="text-[12.5px] font-medium truncate">
                                      Template {tpl.index} · {tpl.name}
                                    </span>
                                    <span className="text-[11px] font-mono text-neutral-400 shrink-0">
                                      {tpl.rowCount} brs
                                    </span>
                                  </div>
                                  <div className="text-[11px] text-neutral-500 truncate mt-0.5">
                                    {tpl.columns.slice(0, 5).join(', ')}
                                  </div>
                                </div>
                              </button>
                            );
                          })}
                        </div>
                        {selectedTemplateIds.length > 0 && (
                          <div className="px-2.5 py-2 border-t border-neutral-200/80 bg-[var(--surface-panel)] flex items-center gap-1.5">
                            <button
                              type="button"
                              data-testid="create-multisheet-from-selected-btn"
                              disabled={isRunning}
                              onClick={() => void handleCombineSelectedAsSheets(false)}
                              className="flex-1 saas-btn-primary h-7 px-2.5 rounded-md inline-flex items-center justify-center gap-1.5 text-[11.5px] font-medium disabled:opacity-50"
                              title="Buat 1 file Excel dengan masing-masing sheet dari template yang dicentang"
                            >
                              <FileSpreadsheet className="w-3.5 h-3.5" />
                              <span>
                                Buat 1 File ({selectedTemplateIds.length} Sheet)
                              </span>
                            </button>
                            <button
                              type="button"
                              data-testid="download-multisheet-from-selected-btn"
                              disabled={isRunning}
                              onClick={() => void handleCombineSelectedAsSheets(true)}
                              className="saas-btn-secondary h-7 px-2 rounded-md inline-flex items-center justify-center gap-1 text-[11.5px] font-medium disabled:opacity-50"
                              title="Langsung unduh 1 file .xlsx berisi masing-masing sheet"
                            >
                              <Download className="w-3.5 h-3.5 text-emerald-600" />
                              <span>.xlsx</span>
                            </button>
                          </div>
                        )}
                      </div>
                    )}
                  </div>

                  <button
                    type="submit"
                    disabled={isRunning || !inputValue.trim()}
                    aria-label="Jalankan perintah"
                    className="saas-btn-primary h-8 px-3.5 rounded-lg inline-flex items-center gap-1.5 text-[12px] font-medium disabled:opacity-45"
                  >
                    <span>Jalankan</span>
                    <ArrowUp className="w-3.5 h-3.5" />
                  </button>
                </div>
              </form>

              <p className="mt-1.5 text-[11px] text-neutral-400 text-center">
                {engineMode === 'local'
                  ? 'Eksekusi Excel, Word, Memori & Self-Check berjalan 100% lokal (gratis) tanpa mengubah data asli.'
                  : 'Pemahaman instruksi menggunakan Gemini AI di server (mengikuti kuota API); data mentah tetap diproses lokal.'}
              </p>
            </div>
          </div>
        </div>

        {/* Right Live Result Viewer Panel */}
        {displayedResult && (
          <div
            className={`border-t lg:border-t-0 lg:border-l border-neutral-200/80 min-w-0 flex-col bg-white overflow-hidden ${
              resultExpanded ? 'flex-1 flex' : 'lg:w-[49%] xl:w-[52%] lg:flex'
            } ${mobilePanel === 'result' ? 'flex flex-1' : 'hidden lg:flex'}`}
          >
            <div className="lg:hidden px-3 py-2 border-b border-neutral-200/80 bg-[var(--surface-panel)] flex items-center justify-between">
              <button
                type="button"
                onClick={() => setMobilePanel('chat')}
                className="saas-btn-secondary h-7 px-2.5 rounded-md text-[12px] font-medium"
              >
                ← Kembali ke Chat
              </button>
              <span className="text-[12px] font-semibold text-neutral-700">Hasil Pekerjaan</span>
            </div>

            <div className="flex-1 min-h-0">
              <AiResultViewer
                key={displayedResult.id}
                result={displayedResult}
                expanded={resultExpanded}
                canUndo={canUndo}
                onUndo={handleUndo}
                onToggleExpand={() => setResultExpanded((p) => !p)}
                onSaveAsTemplate={handleSaveAsTemplate}
                onSaveAsFormat={handleSaveAsFormat}
                onEditCell={handleEditResultCell}
                onEditWordDocument={handleEditWordDocument}
                onReprocess={handleReprocessResult}
                onRepairFormulas={handleRepairResultFormulas}
                onRunCompatibilityTest={() =>
                  void runCommand('Uji kompatibilitas 13 kategori rumus Excel')
                }
                onNotify={onNotify}
              />
            </div>
          </div>
        )}
      </div>

      {/* Persistent Memory Manager Drawer */}
      {memoryPanelOpen && (
        <AiMemoryPanel
          memory={persistentMemory}
          onClose={() => setMemoryPanelOpen(false)}
          onApplyFormat={(formatName) => void runCommand(`Gunakan ${formatName}`)}
          onRenameFormat={(id, newName) => {
            setPersistentMemory((prev) => ({
              ...prev,
              savedFormats: prev.savedFormats.map((f) =>
                f.id === id ? { ...f, name: newName, updatedAt: new Date().toISOString() } : f
              ),
            }));
            onNotify(`Nama format diperbarui menjadi "${newName}".`);
          }}
          onDeleteFormat={(id) => {
            setPersistentMemory((prev) => ({
              ...prev,
              savedFormats: prev.savedFormats.filter((f) => f.id !== id),
            }));
            onNotify('Format tersimpan dihapus dari Memori.');
          }}
          onSavePatternAsFormat={(pat: AiLearnedPattern, name: string) => {
            setPersistentMemory((prev) => upsertSavedFormat(prev, name, pat.steps).memory);
            onNotify(`Pola disimpan sebagai format "${name}".`);
          }}
          onDeletePattern={(id) => {
            setPersistentMemory((prev) => ({
              ...prev,
              learnedPatterns: prev.learnedPatterns.filter((p) => p.id !== id),
            }));
            onNotify('Pola otomatis dihapus.');
          }}
          onUpsertPreference={(rule: Omit<AiUserPreferenceRule, 'id' | 'createdAt'> & { id?: string }) => {
            setPersistentMemory((prev) => upsertPreferenceRule(prev, rule));
            onNotify(rule.id ? 'Aturan preferensi diperbarui.' : 'Aturan preferensi ditambahkan ke Memori.');
          }}
          onDeletePreference={(id) => {
            setPersistentMemory((prev) => ({
              ...prev,
              preferences: prev.preferences.filter((p) => p.id !== id),
            }));
            onNotify('Aturan preferensi dihapus.');
          }}
          onClearJobHistory={() => {
            setPersistentMemory((prev) => ({ ...prev, jobHistory: [] }));
            onNotify('Riwayat pekerjaan di Memori dibersihkan.');
          }}
        />
      )}
    </div>
  );
};
