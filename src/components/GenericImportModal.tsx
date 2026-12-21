import React, { useEffect, useMemo, useRef, useState } from 'react';
import { FileSpreadsheet, Trash2, Upload, X, Zap } from 'lucide-react';
import type { GenericColumnDef } from '../types/transfer';
import { parseDelimitedText } from '../utils/transferLogic';
import { tsvFromExcelHtml } from '../utils/excelNumberText';

interface GenericImportModalProps<T extends Record<string, unknown>> {
  open: boolean;
  title: string;
  description: string;
  placeholder: string;
  previewColumns: GenericColumnDef<T>[];
  mapRows: (parsedRows: string[][]) => Array<Omit<T, 'id'>>;
  onClose: () => void;
  onImport: (rows: Array<Omit<T, 'id'>>, mode: 'append' | 'replace') => Promise<number>;
}

const LARGE_TEXT_THRESHOLD = 40_000;
const AUTO_IMPORT_STORAGE_KEY = 'itr_import_auto_on_paste';

function extractSnippet(text: string, maxLines = 10, maxChars = 2800): string {
  if (text.length <= maxChars) return text;
  let pos = 0;
  let lines = 0;
  const limit = Math.min(text.length, maxChars);
  while (pos < limit && lines < maxLines) {
    const nextNl = text.indexOf('\n', pos);
    if (nextNl === -1 || nextNl >= limit) {
      pos = limit;
      break;
    }
    pos = nextNl + 1;
    lines += 1;
  }
  return text.slice(0, pos).trimEnd();
}

function formatByteSize(charCount: number): string {
  if (charCount < 1024) return `${charCount} B`;
  if (charCount < 1024 * 1024) return `${(charCount / 1024).toFixed(1)} KB`;
  return `${(charCount / (1024 * 1024)).toFixed(2)} MB`;
}

function readSavedAutoImport(): boolean {
  if (typeof window === 'undefined') return false;
  try {
    return window.localStorage.getItem(AUTO_IMPORT_STORAGE_KEY) === '1';
  } catch {
    return false;
  }
}

export function GenericImportModal<T extends Record<string, unknown>>({
  open,
  title,
  description,
  placeholder,
  previewColumns,
  mapRows,
  onClose,
  onImport,
}: GenericImportModalProps<T>) {
  const [tab, setTab] = useState<'paste' | 'file'>('paste');
  const [mode, setMode] = useState<'append' | 'replace'>('append');
  const [rawText, setRawText] = useState('');
  const [autoImportOnPaste, setAutoImportOnPaste] = useState<boolean>(readSavedAutoImport);
  const [deletedIndices, setDeletedIndices] = useState<Set<number>>(new Set());
  const [checkedIndices, setCheckedIndices] = useState<Set<number>>(new Set());
  const [importing, setImporting] = useState(false);
  const [importingCount, setImportingCount] = useState(0);
  const [error, setError] = useState('');

  const parsedCacheRef = useRef<{
    text: string;
    mapFn: typeof mapRows;
    rows: Array<Omit<T, 'id'>>;
    parseMs: number;
  } | null>(null);

  const isLargeBuffer = rawText.length > LARGE_TEXT_THRESHOLD;

  const displayText = useMemo(() => {
    if (!rawText) return '';
    if (!isLargeBuffer) return rawText;
    return extractSnippet(rawText);
  }, [rawText, isLargeBuffer]);

  const { mappedRows, parseMs } = useMemo(() => {
    if (!open || !rawText) {
      return { mappedRows: [] as Array<Omit<T, 'id'>>, parseMs: 0 };
    }
    const cached = parsedCacheRef.current;
    if (cached && cached.text === rawText && cached.mapFn === mapRows) {
      return { mappedRows: cached.rows, parseMs: cached.parseMs };
    }
    const t0 = typeof performance !== 'undefined' ? performance.now() : Date.now();
    const parsed = parseDelimitedText(rawText);
    const mapped = parsed.length === 0 ? ([] as Array<Omit<T, 'id'>>) : mapRows(parsed);
    const elapsed = Math.max(
      1,
      Math.round((typeof performance !== 'undefined' ? performance.now() : Date.now()) - t0)
    );
    parsedCacheRef.current = { text: rawText, mapFn: mapRows, rows: mapped, parseMs: elapsed };
    return { mappedRows: mapped, parseMs: elapsed };
  }, [open, rawText, mapRows]);

  useEffect(() => {
    setDeletedIndices(new Set());
    setCheckedIndices(new Set());
  }, [rawText]);

  const activeCount = Math.max(0, mappedRows.length - deletedIndices.size);

  // Build only the first 100 visible preview rows (O(100) instead of allocating 31,000+ wrapper objects!)
  const displayedPreview = useMemo(() => {
    if (!open || mappedRows.length === 0 || activeCount === 0) {
      return [] as Array<{ row: Omit<T, 'id'>; originalIdx: number }>;
    }
    const out: Array<{ row: Omit<T, 'id'>; originalIdx: number }> = [];
    const hasDeleted = deletedIndices.size > 0;
    for (let i = 0; i < mappedRows.length && out.length < 100; i += 1) {
      if (hasDeleted && deletedIndices.has(i)) continue;
      out.push({ row: mappedRows[i], originalIdx: i });
    }
    return out;
  }, [open, mappedRows, deletedIndices, activeCount]);

  const previewColsSlice = useMemo(() => {
    if (!open || mappedRows.length === 0) return previewColumns.slice(0, 7);
    const sampleLen = Math.min(mappedRows.length, 50);
    const populated: GenericColumnDef<T>[] = [];
    for (let c = 0; c < previewColumns.length && populated.length < 7; c += 1) {
      const col = previewColumns[c];
      for (let r = 0; r < sampleLen; r += 1) {
        const val = (mappedRows[r] as Record<string, unknown>)[col.key];
        const hasVal = typeof val === 'number' ? val !== 0 : String(val ?? '').trim().length > 0;
        if (hasVal) {
          populated.push(col);
          break;
        }
      }
    }
    return populated.length > 0 ? populated : previewColumns.slice(0, 7);
  }, [open, mappedRows, previewColumns]);

  if (!open) return null;

  const allDisplayedChecked =
    displayedPreview.length > 0 &&
    checkedIndices.size >= displayedPreview.length &&
    displayedPreview.every(({ originalIdx }) => checkedIndices.has(originalIdx));

  const toggleAutoImport = (checked: boolean) => {
    setAutoImportOnPaste(checked);
    try {
      window.localStorage.setItem(AUTO_IMPORT_STORAGE_KEY, checked ? '1' : '0');
    } catch {
      // Ignore storage errors
    }
  };

  const toggleCheckAll = () => {
    if (allDisplayedChecked) {
      setCheckedIndices(new Set());
    } else {
      setCheckedIndices(new Set(displayedPreview.map(({ originalIdx }) => originalIdx)));
    }
  };

  const toggleRowCheck = (originalIdx: number) => {
    setCheckedIndices((prev) => {
      const next = new Set(prev);
      if (next.has(originalIdx)) next.delete(originalIdx);
      else next.add(originalIdx);
      return next;
    });
  };

  const handleDeleteCheckedPreview = () => {
    if (checkedIndices.size === 0) return;
    setDeletedIndices((prev) => {
      const next = new Set(prev);
      for (const idx of checkedIndices) next.add(idx);
      return next;
    });
    setCheckedIndices(new Set());
  };

  const handleDeleteAllPreview = () => {
    setRawText('');
    setDeletedIndices(new Set());
    setCheckedIndices(new Set());
  };

  const handleClearRawText = () => {
    setRawText('');
    setDeletedIndices(new Set());
    setCheckedIndices(new Set());
    setError('');
  };

  const runDirectImport = async (rowsToImport: Array<Omit<T, 'id'>>, fallbackRawText?: string) => {
    setError('');
    if (rowsToImport.length === 0) {
      setError('Tidak ada baris data yang valid untuk diimpor.');
      return;
    }
    setImporting(true);
    setImportingCount(rowsToImport.length);
    try {
      // Yield 1 paint frame so the button updates cleanly before compact encoding/compression runs
      await new Promise<void>((resolve) => {
        if (typeof requestAnimationFrame === 'function') {
          requestAnimationFrame(() => resolve());
        } else {
          setTimeout(resolve, 0);
        }
      });
      await onImport(rowsToImport, mode);
      parsedCacheRef.current = null;
      setRawText('');
      setDeletedIndices(new Set());
      setCheckedIndices(new Set());
      onClose();
    } catch (err) {
      if (fallbackRawText) {
        setRawText(fallbackRawText);
      }
      setError(err instanceof Error ? err.message : 'Gagal mengimpor data.');
    } finally {
      setImporting(false);
      setImportingCount(0);
    }
  };

  // Intercept large clipboard payloads BEFORE the browser tries to lay out 31,000+ DOM lines in <textarea>
  const handleTextareaPaste = (e: React.ClipboardEvent<HTMLTextAreaElement>) => {
    const htmlTsv = tsvFromExcelHtml(e.clipboardData?.getData('text/html') ?? '');
    const pasted = htmlTsv || e.clipboardData?.getData('text/plain');
    if (!pasted) return;

    const shouldIntercept =
      Boolean(htmlTsv) ||
      pasted.length > LARGE_TEXT_THRESHOLD ||
      isLargeBuffer ||
      autoImportOnPaste;
    if (!shouldIntercept) return;

    e.preventDefault();
    setError('');

    if (autoImportOnPaste) {
      const t0 = typeof performance !== 'undefined' ? performance.now() : Date.now();
      const parsed = parseDelimitedText(pasted);
      const mapped = parsed.length === 0 ? ([] as Array<Omit<T, 'id'>>) : mapRows(parsed);
      const elapsed = Math.max(
        1,
        Math.round((typeof performance !== 'undefined' ? performance.now() : Date.now()) - t0)
      );
      parsedCacheRef.current = { text: pasted, mapFn: mapRows, rows: mapped, parseMs: elapsed };
      if (mapped.length > 0) {
        // Skip mounting the 100-row preview DOM when auto-importing immediately
        void runDirectImport(mapped, pasted);
      } else {
        setRawText(pasted);
        setError('Tidak ada baris data yang valid untuk diimpor.');
      }
      return;
    }

    setRawText(pasted);
  };

  const handleFileUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    const text = await file.text();
    setTab('paste');
    if (autoImportOnPaste) {
      const t0 = typeof performance !== 'undefined' ? performance.now() : Date.now();
      const parsed = parseDelimitedText(text);
      const mapped = parsed.length === 0 ? ([] as Array<Omit<T, 'id'>>) : mapRows(parsed);
      const elapsed = Math.max(
        1,
        Math.round((typeof performance !== 'undefined' ? performance.now() : Date.now()) - t0)
      );
      parsedCacheRef.current = { text, mapFn: mapRows, rows: mapped, parseMs: elapsed };
      if (mapped.length > 0) {
        void runDirectImport(mapped, text);
      } else {
        setRawText(text);
        setError('Tidak ada baris data yang valid untuk diimpor.');
      }
      return;
    }
    setRawText(text);
  };

  const handleSubmitImport = async () => {
    let finalRows: Array<Omit<T, 'id'>>;
    if (deletedIndices.size === 0) {
      finalRows = mappedRows;
    } else {
      finalRows = [];
      for (let i = 0; i < mappedRows.length; i += 1) {
        if (!deletedIndices.has(i)) finalRows.push(mappedRows[i]);
      }
    }
    await runDirectImport(finalRows);
  };

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-neutral-950/35 backdrop-blur-[2px] p-4"
      onClick={() => {
        if (!importing) onClose();
      }}
    >
      <div
        role="dialog"
        aria-modal="true"
        aria-labelledby="generic-import-title"
        onClick={(e) => e.stopPropagation()}
        className="bg-white rounded-xl border border-neutral-200/90 shadow-2xl w-full max-w-4xl overflow-hidden flex flex-col max-h-[90vh]"
      >
        <div className="px-6 py-4 border-b border-neutral-200/75 flex items-start justify-between gap-4 shrink-0">
          <div className="flex items-start gap-3 min-w-0">
            <div className="w-8 h-8 rounded-lg bg-neutral-100 border border-neutral-200/80 text-neutral-700 inline-flex items-center justify-center shrink-0 mt-0.5">
              <FileSpreadsheet className="w-4 h-4" />
            </div>
            <div className="min-w-0">
              <h2 id="generic-import-title" className="text-[15px] font-semibold text-neutral-900 tracking-tight truncate">
                {title}
              </h2>
              <p className="text-[12px] text-neutral-500 mt-0.5 leading-relaxed">
                {description}
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            disabled={importing}
            aria-label="Tutup modal Import / Paste"
            className="w-7 h-7 inline-flex items-center justify-center rounded-md text-neutral-400 hover:text-neutral-900 hover:bg-neutral-100 disabled:opacity-40 transition-colors shrink-0"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="p-6 space-y-4 overflow-y-auto text-[12.5px]">
          <div className="flex flex-wrap items-center justify-between gap-3">
            <div className="inline-flex rounded-md p-0.5 bg-neutral-100 border border-neutral-200/80">
              <button
                type="button"
                onClick={() => setTab('paste')}
                className={`px-3 py-1 rounded text-[12px] font-medium transition-all ${
                  tab === 'paste'
                    ? 'bg-white text-neutral-900 shadow-2xs'
                    : 'text-neutral-600 hover:text-neutral-900'
                }`}
              >
                Copy-Paste Excel / SAP
              </button>
              <button
                type="button"
                onClick={() => setTab('file')}
                className={`px-3 py-1 rounded text-[12px] font-medium transition-all ${
                  tab === 'file'
                    ? 'bg-white text-neutral-900 shadow-2xs'
                    : 'text-neutral-600 hover:text-neutral-900'
                }`}
              >
                Upload File (.csv / .tsv / .txt)
              </button>
            </div>

            <div className="flex items-center gap-2">
              <span className="text-[12px] font-medium text-neutral-600 whitespace-nowrap">Mode Import:</span>
              <select
                value={mode}
                onChange={(e) => setMode(e.target.value as 'append' | 'replace')}
                aria-label="Mode import data"
                className="saas-input h-8 px-2.5 rounded-md text-[12px]"
              >
                <option value="append">Tambahkan ke data yang ada (Append)</option>
                <option value="replace">Ganti seluruh isi tabel (Replace)</option>
              </select>
            </div>
          </div>

          {tab === 'file' ? (
            <label className="flex flex-col items-center justify-center border border-dashed border-neutral-300 hover:border-neutral-400 rounded-lg p-9 bg-[var(--surface-panel)] hover:bg-neutral-50 cursor-pointer transition-colors">
              <div className="w-9 h-9 rounded-lg bg-white border border-neutral-200 flex items-center justify-center text-neutral-700 mb-3 shadow-2xs">
                <Upload className="w-4 h-4" />
              </div>
              <span className="text-[13px] font-semibold text-neutral-800">
                Klik untuk memilih file .csv, .tsv, atau .txt
              </span>
              <span className="text-[12px] text-neutral-500 mt-1 text-center">
                Mendukung file besar (38.000+ baris) dengan pemisah Tab, Koma, atau Titik-Koma
              </span>
              <input
                type="file"
                accept=".csv,.tsv,.txt"
                onChange={handleFileUpload}
                className="sr-only"
              />
            </label>
          ) : (
            <div>
              <div className="flex flex-wrap items-center justify-between mb-1.5 gap-2">
                <label htmlFor="generic-paste-textarea" className="text-[12.5px] font-medium text-slate-700">
                  Tempel Baris Data (Ctrl+V dari Excel / Google Sheets / SAP)
                </label>
                <div className="flex items-center gap-3">
                  {rawText && (
                    <span
                      data-testid="import-parse-summary"
                      className="text-[12px] text-emerald-700 font-medium tabular-nums"
                    >
                      {mappedRows.length.toLocaleString('id-ID')} baris · {formatByteSize(rawText.length)} ({parseMs} ms)
                    </span>
                  )}
                  {rawText && (
                    <button
                      type="button"
                      onClick={handleClearRawText}
                      className="inline-flex items-center gap-1 text-[12px] text-rose-600 hover:text-rose-700 hover:underline font-medium"
                    >
                      <X className="w-3.5 h-3.5" />
                      Kosongkan Teks
                    </button>
                  )}
                </div>
              </div>
              <textarea
                id="generic-paste-textarea"
                rows={isLargeBuffer ? 5 : 6}
                value={displayText}
                readOnly={isLargeBuffer}
                onPaste={handleTextareaPaste}
                onChange={(e) => {
                  if (!isLargeBuffer) setRawText(e.target.value);
                }}
                placeholder={placeholder}
                className={`saas-input w-full p-3 rounded-xl font-mono text-[12px] leading-relaxed ${
                  isLargeBuffer ? '!bg-emerald-50/40 text-slate-700' : ''
                }`}
              />
              {isLargeBuffer ? (
                <p className="mt-1.5 text-[12px] text-slate-500">
                  Mode Cepat Aktif: menampilkan cuplikan awal agar browser tetap ringan. Seluruh{' '}
                  <span className="font-semibold text-slate-800">
                    {mappedRows.length.toLocaleString('id-ID')} baris
                  </span>{' '}
                  sudah siap diimpor (tekan Ctrl+V lagi untuk menimpa).
                </p>
              ) : (
                <p className="mt-1.5 text-[11.5px] text-slate-400">
                  Kolom kosong (Tab) dan baris kosong tetap dipertahankan sejajar dengan kolomnya.
                </p>
              )}
            </div>
          )}

          {error && (
            <div className="px-3.5 py-2.5 rounded-xl bg-rose-50 border border-rose-200 text-[12.5px] text-rose-700">
              {error}
            </div>
          )}

          {mappedRows.length > 0 && (
            <div className="border border-slate-200/90 rounded-xl overflow-hidden bg-white">
              <div className="px-4 py-2.5 bg-slate-50 border-b border-slate-200/80 flex flex-wrap items-center justify-between gap-2">
                <span className="text-[12.5px] font-semibold text-slate-800 tabular-nums">
                  Preview Data ({activeCount.toLocaleString('id-ID')} baris siap diimpor
                  {activeCount > 100 ? ', menampilkan 100 pertama' : ''})
                </span>
                <div className="flex items-center gap-2">
                  {checkedIndices.size > 0 && (
                    <button
                      type="button"
                      onClick={handleDeleteCheckedPreview}
                      className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-lg bg-rose-600 hover:bg-rose-700 text-white text-[12px] font-medium transition-colors"
                    >
                      <Trash2 className="w-3.5 h-3.5" />
                      Hapus Terpilih ({checkedIndices.size})
                    </button>
                  )}
                  <button
                    type="button"
                    onClick={handleDeleteAllPreview}
                    className="saas-btn-secondary inline-flex items-center gap-1 px-2.5 py-1 rounded-lg hover:!border-rose-200 hover:!text-rose-700 text-[12px] font-medium"
                  >
                    Hapus Semua
                  </button>
                </div>
              </div>

              <div className="max-h-52 overflow-auto">
                <table className="w-full text-[12px] border-collapse">
                  <thead className="sticky top-0 saas-thead-gradient border-b border-slate-200/90">
                    <tr className="text-slate-700">
                      <th className="px-2.5 py-2 text-center w-9 border-r border-slate-200/80">
                        <input
                          type="checkbox"
                          checked={allDisplayedChecked}
                          onChange={toggleCheckAll}
                          aria-label="Centang semua baris preview"
                          className="rounded border-slate-300 accent-indigo-600 cursor-pointer"
                        />
                      </th>
                      <th className="px-2.5 py-2 text-right w-10 font-medium border-r border-slate-200/80">#</th>
                      {previewColsSlice.map((col) => (
                        <th
                          key={col.key}
                          className="px-3 py-2 text-left font-medium whitespace-nowrap border-r border-slate-200/80 last:border-r-0"
                        >
                          {col.label}
                        </th>
                      ))}
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-200/75">
                    {displayedPreview.map(({ row, originalIdx }, idx) => {
                      const rowObj = row as Record<string, unknown>;
                      const rowHasData = previewColumns.some((col) => {
                        const val = rowObj[col.key];
                        return typeof val === 'number' ? val !== 0 : String(val ?? '').trim().length > 0;
                      });
                      return (
                        <tr
                          key={originalIdx}
                          className={
                            checkedIndices.has(originalIdx)
                              ? 'bg-rose-50/75'
                              : idx % 2 === 0
                                ? 'saas-row-odd'
                                : 'saas-row-even'
                          }
                        >
                          <td className="px-2.5 py-1.5 text-center bg-white border-r border-slate-200/75">
                            <input
                              type="checkbox"
                              checked={checkedIndices.has(originalIdx)}
                              onChange={() => toggleRowCheck(originalIdx)}
                              aria-label={`Pilih baris preview ${idx + 1}`}
                              className="rounded border-slate-300 accent-indigo-600 cursor-pointer"
                            />
                          </td>
                          <td className="px-2.5 py-1.5 text-right font-mono tabular-nums text-slate-500 bg-white border-r border-slate-200/85">
                            {idx + 1}
                          </td>
                          {previewColsSlice.map((col, colIdx) => {
                            const rawVal = rowObj[col.key];
                            const textVal =
                              typeof rawVal === 'number' && rawVal === 0
                                ? ''
                                : String(rawVal ?? '');
                            return (
                              <td
                                key={col.key}
                                className="px-3 py-1.5 truncate max-w-[180px] text-slate-700 border-r border-slate-200/75 last:border-r-0"
                              >
                                {!rowHasData && colIdx === 0 ? (
                                  <span className="italic text-slate-400">(baris kosong)</span>
                                ) : (
                                  textVal
                                )}
                              </td>
                            );
                          })}
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            </div>
          )}
        </div>

        <div className="px-6 py-3.5 border-t border-neutral-200/80 flex flex-wrap items-center justify-between gap-3 bg-[var(--surface-panel)] shrink-0">
          <label className="inline-flex items-center gap-2 text-[12px] font-medium text-neutral-700 cursor-pointer select-none">
            <input
              type="checkbox"
              checked={autoImportOnPaste}
              onChange={(e) => toggleAutoImport(e.target.checked)}
              className="rounded border-neutral-300 accent-neutral-900 cursor-pointer"
            />
            <Zap className="w-3.5 h-3.5 text-neutral-600 shrink-0" />
            <span>Langsung impor otomatis setelah Ctrl+V</span>
          </label>
          <div className="flex items-center gap-2">
            <button
              type="button"
              disabled={importing}
              onClick={onClose}
              className="saas-btn-secondary h-8 px-3.5 rounded-md text-[12.5px] font-medium disabled:opacity-40"
            >
              Batal
            </button>
            <button
              type="button"
              disabled={importing || activeCount === 0}
              onClick={handleSubmitImport}
              data-testid="import-submit-btn"
              className="saas-btn-primary h-8 px-4 rounded-md text-[12.5px] font-medium disabled:opacity-40"
            >
              {importing
                ? `Mengimpor ${importingCount.toLocaleString('id-ID')} Baris...`
                : `Impor ${activeCount.toLocaleString('id-ID')} Baris`}
            </button>
          </div>
        </div>
      </div>
    </div>
  );
}
