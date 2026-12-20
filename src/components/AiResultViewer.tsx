import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertCircle,
  AlertTriangle,
  BarChart3,
  BookmarkPlus,
  BookMarked,
  Check,
  CheckCircle2,
  ChevronLeft,
  ChevronRight,
  Download,
  FileSpreadsheet,
  FileText,
  FunctionSquare,
  GitCompareArrows,
  ListChecks,
  Lock,
  Maximize2,
  Minimize2,
  Pencil,
  RotateCcw,
  Search,
  ShieldCheck,
  Table2,
  Undo2,
  X,
} from 'lucide-react';
import {
  downloadAsPdf,
  downloadDatasetAsExcel,
  downloadDatasetAsXls,
  downloadWordDocumentAsDocx,
} from '../ai/downloadManager';
import { colIndexToLetter } from '../ai/formulaEngine';
import { convertDatasetToWordDocument } from '../ai/wordEngine';
import type {
  AiDataset,
  AiExecutionResult,
  AiPlanStep,
  AiWordDocument,
  CellScalar,
  ExcelConditionalRule,
  ExcelNumberFormat,
} from '../ai/types';
import { AiExcelChartPanel, AiFormulaInspectorPanel } from './AiExcelExtrasPanels';

interface AiResultViewerProps {
  result: AiExecutionResult;
  expanded: boolean;
  canUndo?: boolean;
  onUndo?: () => void;
  onToggleExpand: () => void;
  onClose?: () => void;
  onSaveAsTemplate: (name: string, dataset: AiDataset) => void;
  onSaveAsFormat?: (name: string, steps: AiPlanStep[]) => void;
  onEditCell?: (rowIndex: number, colName: string, rawInput: string) => void;
  onEditWordDocument?: (doc: AiWordDocument) => void;
  onReprocess?: (result: AiExecutionResult) => void;
  onRepairFormulas?: () => void;
  onRunCompatibilityTest?: () => void;
  onNotify: (message: string) => void;
}

const ROWS_PER_PAGE = 100;

type ResultViewMode = 'table' | 'document' | 'chart' | 'formulas' | 'steps' | 'audit';

function formatCellValue(
  val: CellScalar | undefined,
  isNum: boolean,
  fmt?: ExcelNumberFormat
): string {
  if (val === undefined || val === null) return '';
  if (typeof val === 'number') {
    if (fmt === 'currency') return `Rp ${Math.round(val).toLocaleString('id-ID')}`;
    if (fmt === 'percent') return `${(val * 100).toFixed(1)}%`;
    return val.toLocaleString('id-ID');
  }
  if (isNum) {
    const parsed = Number(val);
    if (Number.isFinite(parsed) && String(val).trim() !== '') {
      if (fmt === 'currency') return `Rp ${Math.round(parsed).toLocaleString('id-ID')}`;
      if (fmt === 'percent') return `${(parsed * 100).toFixed(1)}%`;
      return parsed.toLocaleString('id-ID');
    }
  }
  return String(val);
}

function getConditionalCellClass(
  val: CellScalar | undefined,
  col: string,
  rules?: ExcelConditionalRule[]
): string {
  if (!rules || rules.length === 0) return '';
  for (const rule of rules) {
    if (rule.column !== col) continue;
    let matched = false;
    const numVal = typeof val === 'number' ? val : Number(val);
    const numTarget = typeof rule.value === 'number' ? rule.value : Number(rule.value);
    const strVal = String(val ?? '').toLowerCase();
    const strTarget = String(rule.value ?? '').toLowerCase();

    if (rule.operator === 'gt' && Number.isFinite(numVal) && Number.isFinite(numTarget))
      matched = numVal > numTarget;
    else if (rule.operator === 'gte' && Number.isFinite(numVal) && Number.isFinite(numTarget))
      matched = numVal >= numTarget;
    else if (rule.operator === 'lt' && Number.isFinite(numVal) && Number.isFinite(numTarget))
      matched = numVal < numTarget;
    else if (rule.operator === 'lte' && Number.isFinite(numVal) && Number.isFinite(numTarget))
      matched = numVal <= numTarget;
    else if (rule.operator === 'eq') matched = strVal === strTarget;
    else if (rule.operator === 'contains') matched = strTarget !== '' && strVal.includes(strTarget);

    if (matched) {
      if (rule.style === 'positive') return 'bg-emerald-50/90 text-emerald-900 font-semibold';
      if (rule.style === 'warning') return 'bg-amber-50/90 text-amber-900 font-semibold';
      if (rule.style === 'danger') return 'bg-rose-50/90 text-rose-900 font-semibold';
      return 'bg-indigo-50/90 text-indigo-900 font-semibold';
    }
  }
  return '';
}

export const AiResultViewer: React.FC<AiResultViewerProps> = ({
  result,
  expanded,
  canUndo = false,
  onUndo,
  onToggleExpand,
  onClose,
  onSaveAsTemplate,
  onSaveAsFormat,
  onEditCell,
  onEditWordDocument,
  onReprocess,
  onRepairFormulas,
  onRunCompatibilityTest,
  onNotify,
}) => {
  const hasDataset = Boolean(result.dataset && result.dataset.columns.length > 0);
  const hasSecondaryDataset = Boolean(
    result.secondaryDataset && result.secondaryDataset.rows.length > 0
  );
  const hasDocument = Boolean(result.wordDocument);
  const hasChart = Boolean(result.dataset?.chart && result.dataset.chart.data.length > 0);
  const hasSelfCheck = Boolean(result.selfCheck && result.selfCheck.checks.length > 0);
  const hasCompatibility = Boolean(result.compatibilityReport);
  const formulaCount = result.dataset?.formulaAudit?.totalFormulas ?? 0;

  const preferredViewMode: ResultViewMode = useMemo(() => {
    if (hasCompatibility) return 'formulas';
    const outType = result.outputSpec?.outputType;
    if (
      hasDocument &&
      (outType === 'word_document' || outType === 'word_report' || outType === 'official_letter')
    ) {
      return 'document';
    }
    if (hasChart && outType === 'chart') {
      return 'chart';
    }
    if (hasDocument && !hasDataset) return 'document';
    if (hasDataset) return 'table';
    if (hasDocument) return 'document';
    return 'steps';
  }, [hasCompatibility, hasDocument, hasChart, hasDataset, result.outputSpec?.outputType]);

  const [viewMode, setViewMode] = useState<ResultViewMode>(preferredViewMode);
  const [tableScope, setTableScope] = useState<'primary' | 'secondary'>('primary');
  const [activeSheetIdx, setActiveSheetIdx] = useState<number>(0);
  const [tableSearch, setTableSearch] = useState('');
  const [page, setPage] = useState(1);

  useEffect(() => {
    setViewMode(preferredViewMode);
    setTableScope('primary');
    setActiveSheetIdx(0);
    setTableSearch('');
    setPage(1);
    setSelectedCell(null);
    setEditingWordDoc(false);
  }, [result.id, preferredViewMode]);

  // Interactive Formula Bar state (primary sheet only)
  const [selectedCell, setSelectedCell] = useState<{ rowIndex: number; colName: string } | null>(
    null
  );
  const [formulaBarInput, setFormulaBarInput] = useState('');
  const formulaBarInputRef = useRef<HTMLInputElement>(null);

  // Inline Word Document editor state
  const [editingWordDoc, setEditingWordDoc] = useState(false);
  const [draftDocTitle, setDraftDocTitle] = useState('');
  const [draftDocSections, setDraftDocSections] = useState<
    Array<{ heading: string; body: string }>
  >([]);

  const [savingMode, setSavingMode] = useState<'none' | 'template' | 'format'>('none');
  const [saveNameInput, setSaveNameInput] = useState('');
  const [downloadingFormat, setDownloadingFormat] = useState<'xlsx' | 'xls' | 'docx' | 'pdf' | null>(
    null
  );

  const effectiveView: ResultViewMode = useMemo(() => {
    if (viewMode === 'document' && !hasDocument && hasDataset) return 'table';
    if (viewMode === 'table' && !hasDataset && hasDocument) return 'document';
    if (viewMode === 'chart' && !hasChart) return hasDataset ? 'table' : 'steps';
    if (viewMode === 'audit' && !hasSelfCheck) return 'steps';
    return viewMode;
  }, [viewMode, hasDocument, hasDataset, hasChart, hasSelfCheck]);

  // All sheets in primary workbook (primary + extraSheets like Pivot / Data Sumber / multi-sheet upload)
  const workbookSheets: AiDataset[] = useMemo(() => {
    if (!result.dataset) return [];
    return [result.dataset, ...(result.dataset.extraSheets ?? [])];
  }, [result.dataset]);

  const activeTableDataset: AiDataset | undefined = useMemo(() => {
    if (tableScope === 'secondary' && result.secondaryDataset) {
      return result.secondaryDataset;
    }
    return workbookSheets[activeSheetIdx] ?? result.dataset;
  }, [tableScope, result.secondaryDataset, workbookSheets, activeSheetIdx, result.dataset]);

  const canEditFormulaBar = Boolean(
    onEditCell && tableScope === 'primary' && activeSheetIdx === 0 && activeTableDataset
  );

  // Keep formula bar synced when selected cell or active dataset updates
  useEffect(() => {
    if (!selectedCell || !activeTableDataset) return;
    const fKey = `${selectedCell.rowIndex}:${selectedCell.colName}`;
    const existingFormula = activeTableDataset.cellFormulas?.[fKey];
    if (existingFormula) {
      setFormulaBarInput(existingFormula);
    } else {
      const val = activeTableDataset.rows[selectedCell.rowIndex]?.[selectedCell.colName];
      setFormulaBarInput(val !== undefined && val !== null ? String(val) : '');
    }
  }, [selectedCell, activeTableDataset]);

  const filteredEntries = useMemo(() => {
    if (!activeTableDataset) return [];
    const q = tableSearch.trim().toLowerCase();
    const mapped = activeTableDataset.rows.map((row, origIdx) => ({ row, origIdx }));
    if (!q) return mapped;
    return mapped.filter(({ row }) =>
      activeTableDataset.columns.some((col) =>
        String(row[col] ?? '')
          .toLowerCase()
          .includes(q)
      )
    );
  }, [activeTableDataset, tableSearch]);

  const totalPages = Math.max(1, Math.ceil(filteredEntries.length / ROWS_PER_PAGE));
  const safePage = Math.min(page, totalPages);
  const pagedEntries = useMemo(() => {
    const start = (safePage - 1) * ROWS_PER_PAGE;
    return filteredEntries.slice(start, start + ROWS_PER_PAGE);
  }, [filteredEntries, safePage]);

  const numericColSet = useMemo(
    () => new Set(activeTableDataset?.numericColumns ?? []),
    [activeTableDataset]
  );

  const selectedCellAddress = useMemo(() => {
    if (!selectedCell || !activeTableDataset) return '';
    const cIdx = activeTableDataset.columns.indexOf(selectedCell.colName);
    if (cIdx < 0) return '';
    return `${colIndexToLetter(cIdx)}${selectedCell.rowIndex + 2}`;
  }, [selectedCell, activeTableDataset]);

  const handleApplyFormulaBar = (e: React.FormEvent) => {
    e.preventDefault();
    if (!selectedCell || !canEditFormulaBar || !onEditCell) return;
    onEditCell(selectedCell.rowIndex, selectedCell.colName, formulaBarInput);
  };

  const handleStartQuickEdit = () => {
    if (effectiveView === 'document' && result.wordDocument && onEditWordDocument) {
      setDraftDocTitle(result.wordDocument.title);
      setDraftDocSections(
        result.wordDocument.sections.map((sec) => ({
          heading: sec.heading ?? '',
          body: sec.paragraphs.join('\n\n'),
        }))
      );
      setEditingWordDoc(true);
      return;
    }

    if (hasDataset && onEditCell) {
      setViewMode('table');
      setTableScope('primary');
      setActiveSheetIdx(0);
      const targetDs = result.dataset;
      if (targetDs && targetDs.rows.length > 0 && targetDs.columns.length > 0) {
        if (!selectedCell) {
          setSelectedCell({ rowIndex: 0, colName: targetDs.columns[0] });
        }
        requestAnimationFrame(() => {
          formulaBarInputRef.current?.focus();
          formulaBarInputRef.current?.select();
        });
      }
    }
  };

  const handleSaveWordDocEdits = (e: React.FormEvent) => {
    e.preventDefault();
    if (!result.wordDocument || !onEditWordDocument) return;
    const updatedDoc: AiWordDocument = {
      ...result.wordDocument,
      title: draftDocTitle.trim() || result.wordDocument.title,
      sections: result.wordDocument.sections.map((sec, idx) => {
        const draft = draftDocSections[idx];
        if (!draft) return sec;
        const nextParagraphs = draft.body
          .split(/\n{2,}/)
          .map((p) => p.trim())
          .filter(Boolean);
        return {
          ...sec,
          heading: draft.heading.trim() || undefined,
          paragraphs: nextParagraphs.length > 0 ? nextParagraphs : [''],
        };
      }),
    };
    onEditWordDocument(updatedDoc);
    setEditingWordDoc(false);
  };

  const handleDownloadExcel = async () => {
    const target = tableScope === 'secondary' && result.secondaryDataset ? result.secondaryDataset : result.dataset;
    if (!target) return;
    setDownloadingFormat('xlsx');
    try {
      const filename = await downloadDatasetAsExcel(target);
      onNotify(`File Excel "${filename}" (dengan rumus & fitur workbook) berhasil diunduh.`);
    } catch (err) {
      onNotify(err instanceof Error ? err.message : 'Gagal membuat file Excel.');
    } finally {
      setDownloadingFormat(null);
    }
  };

  const handleDownloadXls = () => {
    const target = tableScope === 'secondary' && result.secondaryDataset ? result.secondaryDataset : result.dataset;
    if (!target) return;
    setDownloadingFormat('xls');
    try {
      const filename = downloadDatasetAsXls(target);
      onNotify(`File Excel 97–2003 "${filename}" berhasil diunduh.`);
    } catch (err) {
      onNotify(err instanceof Error ? err.message : 'Gagal membuat file .xls.');
    } finally {
      setDownloadingFormat(null);
    }
  };

  const handleDownloadWord = async () => {
    setDownloadingFormat('docx');
    try {
      const docModel =
        result.wordDocument ??
        (activeTableDataset
          ? convertDatasetToWordDocument(activeTableDataset, { isReport: true })
          : null);
      if (!docModel) return;
      const filename = await downloadWordDocumentAsDocx(docModel);
      onNotify(`Dokumen Word "${filename}" berhasil diunduh.`);
    } catch (err) {
      onNotify(err instanceof Error ? err.message : 'Gagal membuat dokumen Word.');
    } finally {
      setDownloadingFormat(null);
    }
  };

  const handleDownloadPdf = () => {
    setDownloadingFormat('pdf');
    try {
      const filename = downloadAsPdf({
        document: result.wordDocument,
        dataset: activeTableDataset,
      });
      onNotify(`Dokumen PDF "${filename}" berhasil diunduh.`);
    } catch (err) {
      onNotify(err instanceof Error ? err.message : 'Gagal membuat file PDF.');
    } finally {
      setDownloadingFormat(null);
    }
  };

  const handleConfirmSave = (e: React.FormEvent) => {
    e.preventDefault();
    if (savingMode === 'template' && activeTableDataset) {
      const finalName = saveNameInput.trim() || activeTableDataset.name;
      onSaveAsTemplate(finalName, activeTableDataset);
    } else if (savingMode === 'format' && onSaveAsFormat && result.executedSteps?.length) {
      const finalName = saveNameInput.trim() || 'Format Kerja Bulanan';
      onSaveAsFormat(finalName, result.executedSteps);
    }
    setSavingMode('none');
    setSaveNameInput('');
  };

  const statusMeta =
    result.status === 'error'
      ? { label: 'Gagal', dotCls: 'bg-rose-500', textCls: 'text-rose-700' }
      : result.status === 'partial' || result.mismatchCount > 0
        ? { label: 'Selesai · Ada Catatan', dotCls: 'bg-amber-500', textCls: 'text-amber-700' }
        : { label: 'Selesai', dotCls: 'bg-emerald-500', textCls: 'text-emerald-700' };

  const engineLabel =
    result.engineUsed === 'local'
      ? 'Mesin Lokal · HyperFormula'
      : result.engineUsed === 'gemini-4-hydrogen'
        ? 'Gemini 4 Hydrogen'
        : 'Gemini 3.5 Flash Lite';

  const nonExactMappings = useMemo(
    () => (result.columnMappings ?? []).filter((m) => m.confidence !== 'exact'),
    [result.columnMappings]
  );

  // Active professional Excel workbook features summary
  const excelFeatureNotes = useMemo(() => {
    const notes: string[] = [];
    const ds = activeTableDataset;
    if (!ds) return notes;
    if (ds.formulaAudit && ds.formulaAudit.totalFormulas > 0) {
      notes.push(`${ds.formulaAudit.totalFormulas} rumus Excel aktif`);
    }
    if (ds.namedRanges && ds.namedRanges.length > 0) {
      notes.push(`${ds.namedRanges.length} Named Range`);
    }
    if (ds.conditionalFormatting && ds.conditionalFormatting.length > 0) {
      notes.push(`${ds.conditionalFormatting.length} Conditional Format`);
    }
    if (ds.dataValidations && ds.dataValidations.length > 0) {
      notes.push(`${ds.dataValidations.length} Dropdown Validasi`);
    }
    if (ds.freezePanes && (ds.freezePanes.rows > 0 || ds.freezePanes.cols > 0)) {
      notes.push('Freeze Panes');
    }
    if (ds.sheetProtection?.enabled) {
      notes.push('Sheet Terproteksi');
    }
    return notes;
  }, [activeTableDataset]);

  return (
    <section
      aria-label="Area Hasil Pekerjaan AI"
      data-testid="ai-result-viewer"
      className="flex flex-col h-full bg-white min-w-0"
    >
      {/* Top Result Header */}
      <div className="px-4 py-3 border-b border-neutral-200/80 bg-[var(--surface-panel)] shrink-0">
        <div className="flex items-start justify-between gap-2">
          <div className="min-w-0">
            <div className="flex flex-wrap items-center gap-2 text-[11.5px] font-medium">
              <span className="inline-flex items-center gap-1.5">
                <span className={`w-2 h-2 rounded-full ${statusMeta.dotCls}`} />
                <span className={statusMeta.textCls}>{statusMeta.label}</span>
              </span>
              <span className="text-neutral-300">·</span>
              <span className="text-neutral-500">{engineLabel}</span>
              {result.selfCheck && (
                <>
                  <span className="text-neutral-300">·</span>
                  <button
                    type="button"
                    onClick={() => setViewMode('audit')}
                    className={`inline-flex items-center gap-1 text-[11px] font-medium hover:underline ${
                      result.selfCheck.overallStatus === 'pass'
                        ? 'text-emerald-700'
                        : 'text-amber-700'
                    }`}
                  >
                    <ShieldCheck className="w-3 h-3" />
                    <span>
                      {result.selfCheck.overallStatus === 'pass'
                        ? 'Self-Check Lolos'
                        : 'Self-Check · Ada Catatan'}
                    </span>
                  </button>
                </>
              )}
            </div>
            <h2 className="text-[13.5px] font-semibold text-neutral-900 truncate mt-0.5">
              {result.wordDocument?.title ||
                (workbookSheets.length > 1 && tableScope === 'primary'
                  ? result.dataset?.name
                  : activeTableDataset?.name) ||
                'Hasil Pekerjaan'}
            </h2>
            {result.summary && (
              <p
                data-testid="result-summary-text"
                className="text-[11.5px] text-neutral-500 mt-0.5 line-clamp-2 leading-snug"
              >
                {result.summary}
              </p>
            )}
          </div>

          <div className="flex items-center gap-1 shrink-0">
            {((hasDataset && onEditCell) || (hasDocument && onEditWordDocument)) && (
              <button
                type="button"
                data-testid="result-edit-btn"
                onClick={handleStartQuickEdit}
                title={
                  effectiveView === 'document'
                    ? 'Edit judul & isi dokumen Word langsung'
                    : 'Edit nilai sel atau rumus Excel langsung di tabel'
                }
                className="saas-btn-secondary h-7 px-2 rounded-md inline-flex items-center gap-1 text-[11.5px] font-medium"
              >
                <Pencil className="w-3.5 h-3.5 text-neutral-600" />
                <span>Edit</span>
              </button>
            )}
            {onReprocess && (
              <button
                type="button"
                data-testid="result-reprocess-btn"
                onClick={() => onReprocess(result)}
                title="Buka kembali preview instruksi untuk mengubah atau memproses ulang"
                className="saas-btn-secondary h-7 px-2 rounded-md inline-flex items-center gap-1 text-[11.5px] font-medium"
              >
                <RotateCcw className="w-3.5 h-3.5 text-indigo-600" />
                <span className="hidden sm:inline">Proses Ulang</span>
              </button>
            )}
            {canUndo && onUndo && (
              <button
                type="button"
                onClick={onUndo}
                title="Batalkan perubahan terakhir (Undo)"
                aria-label="Batalkan perubahan terakhir"
                className="saas-btn-secondary h-7 px-2 rounded-md inline-flex items-center gap-1 text-[11.5px] font-medium"
              >
                <Undo2 className="w-3.5 h-3.5 text-neutral-600" />
                <span className="hidden sm:inline">Undo</span>
              </button>
            )}
            <button
              type="button"
              onClick={onToggleExpand}
              title={expanded ? 'Kembali ke tampilan terbagi' : 'Perluas panel hasil'}
              aria-label={expanded ? 'Kembali ke tampilan terbagi' : 'Perluas panel hasil'}
              className="hidden lg:inline-flex saas-btn-ghost h-7 w-7 rounded-md items-center justify-center"
            >
              {expanded ? (
                <Minimize2 className="w-3.5 h-3.5" />
              ) : (
                <Maximize2 className="w-3.5 h-3.5" />
              )}
            </button>
            {onClose && (
              <button
                type="button"
                onClick={onClose}
                title="Tutup panel hasil"
                aria-label="Tutup panel hasil"
                className="saas-btn-ghost h-7 w-7 rounded-md inline-flex items-center justify-center"
              >
                <X className="w-3.5 h-3.5" />
              </button>
            )}
          </div>
        </div>

        {/* Summary Metrics Strip */}
        <div className="mt-2.5 grid grid-cols-2 sm:grid-cols-4 gap-2">
          <div className="px-2.5 py-1.5 rounded-md bg-white border border-neutral-200/80">
            <div className="text-[10.5px] text-neutral-500">Data Diproses</div>
            <div className="text-[13px] font-semibold font-mono tabular-nums text-neutral-900">
              {result.processedRowCount.toLocaleString('id-ID')}
            </div>
          </div>
          <div className="px-2.5 py-1.5 rounded-md bg-white border border-neutral-200/80">
            <div className="text-[10.5px] text-neutral-500">Baris Hasil</div>
            <div className="text-[13px] font-semibold font-mono tabular-nums text-neutral-900">
              {result.outputRowCount.toLocaleString('id-ID')}
            </div>
          </div>
          <div className="px-2.5 py-1.5 rounded-md bg-white border border-neutral-200/80">
            <div className="text-[10.5px] text-neutral-500">Rumus Aktif</div>
            <div className="text-[13px] font-semibold font-mono tabular-nums text-indigo-700">
              {formulaCount.toLocaleString('id-ID')}
            </div>
          </div>
          <div className="px-2.5 py-1.5 rounded-md bg-white border border-neutral-200/80">
            <div className="text-[10.5px] text-neutral-500">Selisih / Catatan</div>
            <div
              className={`text-[13px] font-semibold font-mono tabular-nums ${
                result.mismatchCount > 0 ? 'text-amber-600' : 'text-emerald-600'
              }`}
            >
              {result.mismatchCount.toLocaleString('id-ID')}
            </div>
          </div>
        </div>

        {/* View Switcher + Download Manager Toolbar */}
        <div className="mt-2.5 flex flex-wrap items-center justify-between gap-2">
          <div className="inline-flex flex-wrap items-center p-0.5 rounded-md bg-neutral-100 border border-neutral-200/70">
            {hasDataset && (
              <button
                type="button"
                onClick={() => setViewMode('table')}
                className={`px-2 py-1 rounded text-[11.5px] font-medium inline-flex items-center gap-1 transition-colors ${
                  effectiveView === 'table'
                    ? 'bg-white text-neutral-950 shadow-xs'
                    : 'text-neutral-500 hover:text-neutral-900'
                }`}
              >
                <Table2 className="w-3.5 h-3.5" />
                <span>Tabel</span>
              </button>
            )}
            {hasChart && (
              <button
                type="button"
                onClick={() => setViewMode('chart')}
                className={`px-2 py-1 rounded text-[11.5px] font-medium inline-flex items-center gap-1 transition-colors ${
                  effectiveView === 'chart'
                    ? 'bg-white text-neutral-950 shadow-xs'
                    : 'text-neutral-500 hover:text-neutral-900'
                }`}
              >
                <BarChart3 className="w-3.5 h-3.5" />
                <span>Grafik</span>
              </button>
            )}
            {hasDocument && (
              <button
                type="button"
                onClick={() => setViewMode('document')}
                className={`px-2 py-1 rounded text-[11.5px] font-medium inline-flex items-center gap-1 transition-colors ${
                  effectiveView === 'document'
                    ? 'bg-white text-neutral-950 shadow-xs'
                    : 'text-neutral-500 hover:text-neutral-900'
                }`}
              >
                <FileText className="w-3.5 h-3.5" />
                <span>Dokumen</span>
              </button>
            )}
            <button
              type="button"
              onClick={() => setViewMode('formulas')}
              className={`px-2 py-1 rounded text-[11.5px] font-medium inline-flex items-center gap-1 transition-colors ${
                effectiveView === 'formulas'
                  ? 'bg-white text-neutral-950 shadow-xs'
                  : 'text-neutral-500 hover:text-neutral-900'
              }`}
            >
              <FunctionSquare className="w-3.5 h-3.5" />
              <span>Rumus{formulaCount > 0 ? ` (${formulaCount})` : ''}</span>
            </button>
            <button
              type="button"
              onClick={() => setViewMode('steps')}
              className={`px-2 py-1 rounded text-[11.5px] font-medium inline-flex items-center gap-1 transition-colors ${
                effectiveView === 'steps'
                  ? 'bg-white text-neutral-950 shadow-xs'
                  : 'text-neutral-500 hover:text-neutral-900'
              }`}
            >
              <ListChecks className="w-3.5 h-3.5" />
              <span>Langkah ({result.stepLogs.length})</span>
            </button>
            {hasSelfCheck && (
              <button
                type="button"
                onClick={() => setViewMode('audit')}
                className={`px-2 py-1 rounded text-[11.5px] font-medium inline-flex items-center gap-1 transition-colors ${
                  effectiveView === 'audit'
                    ? 'bg-white text-neutral-950 shadow-xs'
                    : 'text-neutral-500 hover:text-neutral-900'
                }`}
              >
                <ShieldCheck className="w-3.5 h-3.5" />
                <span>Audit</span>
              </button>
            )}
          </div>

          {/* Download & Save Actions */}
          <div className="flex flex-wrap items-center gap-1">
            {hasDataset && (
              <>
                <button
                  type="button"
                  data-testid="download-xlsx-btn"
                  onClick={() => void handleDownloadExcel()}
                  disabled={downloadingFormat !== null}
                  title={
                    workbookSheets.length > 1 && tableScope === 'primary'
                      ? `Download 1 file Excel (.xlsx) berisi ${workbookSheets.length} sheet terpisah`
                      : 'Download workbook Microsoft Excel (.xlsx) beserta rumus aktif & multi-sheet'
                  }
                  className="saas-btn-secondary h-7 px-2 rounded-md inline-flex items-center gap-1 text-[11.5px] font-medium"
                >
                  <FileSpreadsheet className="w-3.5 h-3.5 text-emerald-600" />
                  <span>
                    .xlsx
                    {workbookSheets.length > 1 && tableScope === 'primary'
                      ? ` (${workbookSheets.length} Sheet)`
                      : ''}
                  </span>
                </button>
                <button
                  type="button"
                  data-testid="download-xls-btn"
                  onClick={handleDownloadXls}
                  disabled={downloadingFormat !== null}
                  title={
                    workbookSheets.length > 1 && tableScope === 'primary'
                      ? `Download 1 file Excel 97–2003 (.xls) berisi ${workbookSheets.length} sheet terpisah`
                      : 'Download format kompatibilitas Excel 97–2003 (.xls)'
                  }
                  className="saas-btn-secondary h-7 px-2 rounded-md inline-flex items-center gap-1 text-[11.5px] font-medium"
                >
                  <span>.xls</span>
                </button>
              </>
            )}
            {(hasDocument || hasDataset) && (
              <button
                type="button"
                onClick={() => void handleDownloadWord()}
                disabled={downloadingFormat !== null}
                className="saas-btn-secondary h-7 px-2 rounded-md inline-flex items-center gap-1 text-[11.5px] font-medium"
              >
                <FileText className="w-3.5 h-3.5 text-blue-600" />
                <span>Word</span>
              </button>
            )}
            {(hasDocument || hasDataset) && (
              <button
                type="button"
                onClick={handleDownloadPdf}
                disabled={downloadingFormat !== null}
                className="saas-btn-secondary h-7 px-2 rounded-md inline-flex items-center gap-1 text-[11.5px] font-medium"
              >
                <Download className="w-3.5 h-3.5 text-rose-600" />
                <span>PDF</span>
              </button>
            )}
            {onSaveAsFormat && result.executedSteps && result.executedSteps.length > 0 && (
              <button
                type="button"
                onClick={() => {
                  setSaveNameInput('Format Rekap Bulanan');
                  setSavingMode((m) => (m === 'format' ? 'none' : 'format'));
                }}
                className="saas-btn-secondary h-7 px-2 rounded-md inline-flex items-center gap-1 text-[11.5px] font-medium"
                title="Simpan langkah kerja ini ke Memori agar bisa dipakai ulang"
              >
                <BookMarked className="w-3.5 h-3.5 text-indigo-600" />
                <span>Format</span>
              </button>
            )}
            {hasDataset && (
              <button
                type="button"
                onClick={() => {
                  setSaveNameInput(activeTableDataset?.name || '');
                  setSavingMode((m) => (m === 'template' ? 'none' : 'template'));
                }}
                className="saas-btn-primary h-7 px-2 rounded-md inline-flex items-center gap-1 text-[11.5px] font-medium"
              >
                <BookmarkPlus className="w-3.5 h-3.5" />
                <span>Simpan</span>
              </button>
            )}
          </div>
        </div>

        {/* Inline Save-as-Template or Save-as-Format Form */}
        {savingMode !== 'none' && (
          <form
            onSubmit={handleConfirmSave}
            className="mt-2.5 p-2.5 rounded-lg bg-white border border-neutral-200 flex flex-wrap items-center gap-2"
          >
            <input
              type="text"
              value={saveNameInput}
              onChange={(e) => setSaveNameInput(e.target.value)}
              placeholder={
                savingMode === 'format'
                  ? 'Nama format kerja di Memori (mis. Format Rekap Bulanan)'
                  : 'Nama template baru (mis. Rekap Qty per Brand)'
              }
              aria-label={savingMode === 'format' ? 'Nama format kerja' : 'Nama template baru'}
              className="saas-input flex-1 min-w-[180px] h-8 px-2.5 rounded-md text-[12.5px]"
              autoFocus
            />
            <button
              type="submit"
              className="saas-btn-primary h-8 px-3 rounded-md text-[12px] font-medium inline-flex items-center gap-1"
            >
              <Check className="w-3.5 h-3.5" />
              <span>{savingMode === 'format' ? 'Simpan ke Memori' : 'Simpan Template'}</span>
            </button>
            <button
              type="button"
              onClick={() => setSavingMode('none')}
              className="saas-btn-ghost h-8 px-2 rounded-md text-[12px]"
            >
              Batal
            </button>
          </form>
        )}

        {/* Active Excel Features Notice */}
        {excelFeatureNotes.length > 0 && (
          <div className="mt-2 text-[11px] text-neutral-500 flex flex-wrap items-center gap-1.5">
            {activeTableDataset?.sheetProtection?.enabled && (
              <Lock className="w-3 h-3 text-amber-600 shrink-0" />
            )}
            <span className="font-medium text-neutral-700">Workbook Excel:</span>
            <span>{excelFeatureNotes.join(' · ')}</span>
          </div>
        )}

        {/* Active Uploaded Example Format Notice */}
        {result.dataset?.exampleStyleTemplate && (
          <div className="mt-2 px-3 py-1.5 rounded-md bg-emerald-50/75 border border-emerald-200/80 text-[11.5px] text-emerald-950 flex items-center gap-2 flex-wrap">
            <span className="inline-flex items-center gap-1 font-semibold text-emerald-800 shrink-0">
              <FileSpreadsheet className="w-3.5 h-3.5" />
              Format Contoh Diterapkan:
            </span>
            <span className="text-emerald-900">
              {result.dataset.exampleStyleTemplate.sourceFileName} ({result.dataset.columns.length} kolom
              {(result.dataset.exampleStyleTemplate.titleRows?.length ?? 0) > 0 ? ' · judul & sel gabungan' : ''}
              {result.dataset.exampleStyleTemplate.headerStyle?.fillColor ? ' · warna & gaya header' : ''})
            </span>
          </div>
        )}

        {/* Semantic Auto Column Mapping Notice */}
        {nonExactMappings.length > 0 && (
          <div className="mt-2 px-3 py-1.5 rounded-md bg-indigo-50/70 border border-indigo-200/70 text-[11.5px] text-indigo-950 flex items-center gap-2 flex-wrap">
            <span className="inline-flex items-center gap-1 font-semibold text-indigo-700 shrink-0">
              <GitCompareArrows className="w-3.5 h-3.5" />
              Penyelarasan Kolom Otomatis:
            </span>
            <span className="text-indigo-900">
              {nonExactMappings
                .slice(0, 6)
                .map((m) => `${m.originalColumn} → ${m.canonicalColumn}`)
                .join(' · ')}
            </span>
          </div>
        )}

        {/* Execution Error or Preview Variance Alert (Requirement #5 & #6) */}
        {(result.status === 'error' ||
          result.previewVarianceNote ||
          result.stepLogs.some((s) => s.status === 'error')) && (
          <div
            role="alert"
            data-testid="result-error-callout"
            className="mt-2 px-3 py-2 rounded-md bg-rose-50/90 border border-rose-200/90 text-[12px] text-rose-950 space-y-1"
          >
            <div className="flex items-center gap-1.5 font-semibold text-rose-800">
              <AlertCircle className="w-3.5 h-3.5 shrink-0" />
              <span>Informasi Kesalahan / Perbedaan Hasil</span>
            </div>
            {result.previewVarianceNote && (
              <p className="text-[11.5px] text-rose-900">{result.previewVarianceNote}</p>
            )}
            {result.stepLogs
              .filter((s) => s.status === 'error')
              .map((s) => (
                <p key={s.stepNumber} className="text-[11.5px] text-rose-900">
                  Langkah {s.stepNumber}: {s.detail}
                </p>
              ))}
          </div>
        )}

        {/* Mismatch Callout */}
        {result.mismatchCount > 0 && result.mismatchDetails.length > 0 && (
          <div className="mt-2 px-3 py-2 rounded-md bg-amber-50/80 border border-amber-200/80 text-[12px] text-amber-950">
            <div className="flex items-center gap-1.5 font-semibold text-amber-800">
              <AlertTriangle className="w-3.5 h-3.5 shrink-0" />
              <span>
                {result.mismatchCount.toLocaleString('id-ID')} data berbeda atau tidak cocok ditemukan
              </span>
            </div>
            <ul className="mt-1 space-y-0.5 text-[11.5px] text-amber-900/90 list-disc pl-4">
              {result.mismatchDetails.slice(0, 4).map((d, idx) => (
                <li key={idx} className="truncate">
                  {d}
                </li>
              ))}
            </ul>
          </div>
        )}
      </div>

      {/* Main Preview Body */}
      <div className="flex-1 min-h-0 flex flex-col overflow-hidden">
        {effectiveView === 'table' && activeTableDataset && (
          <>
            {/* Interactive Excel Formula Bar (fx) */}
            {canEditFormulaBar && (
              <form
                onSubmit={handleApplyFormulaBar}
                data-testid="ai-formula-bar"
                className="px-4 py-1.5 border-b border-neutral-200/75 bg-[var(--surface-subtle)] flex items-center gap-2 shrink-0"
              >
                <span className="px-2 py-0.5 rounded bg-white border border-neutral-200 text-[11px] font-mono font-semibold text-neutral-700 min-w-[44px] text-center">
                  {selectedCellAddress || 'fx'}
                </span>
                <span className="text-[11.5px] font-mono italic text-indigo-600 font-semibold select-none">
                  fx
                </span>
                <input
                  ref={formulaBarInputRef}
                  type="text"
                  value={formulaBarInput}
                  onChange={(e) => setFormulaBarInput(e.target.value)}
                  disabled={!selectedCell}
                  placeholder={
                    selectedCell
                      ? 'Ketik nilai atau rumus Excel (mis. =SUM(C2:C5) atau =B2*C2), lalu Enter...'
                      : 'Klik sel pada tabel di bawah (atau tombol Edit) untuk mengubah nilai/rumus Excel'
                  }
                  aria-label="Formula Bar Excel"
                  className="saas-input flex-1 h-7 px-2.5 rounded text-[12px] font-mono disabled:bg-neutral-50 disabled:text-neutral-400"
                />
                {selectedCell && (
                  <button
                    type="submit"
                    className="saas-btn-primary h-7 px-2.5 rounded text-[11.5px] font-medium shrink-0"
                  >
                    Terapkan
                  </button>
                )}
              </form>
            )}

            {/* Table Search, Multi-Sheet Switcher & Pagination Bar */}
            <div className="px-4 py-2 border-b border-neutral-200/75 bg-white flex flex-wrap items-center justify-between gap-2 shrink-0">
              <div className="flex flex-wrap items-center gap-2 flex-1 min-w-[200px]">
                {hasSecondaryDataset && result.secondaryDataset && (
                  <div className="inline-flex items-center p-0.5 rounded-md bg-neutral-100 border border-neutral-200/70 shrink-0">
                    <button
                      type="button"
                      onClick={() => {
                        setTableScope('primary');
                        setPage(1);
                      }}
                      className={`px-2 py-0.5 rounded text-[11.5px] font-medium transition-colors ${
                        tableScope === 'primary'
                          ? 'bg-white text-neutral-950 shadow-xs'
                          : 'text-neutral-500 hover:text-neutral-900'
                      }`}
                    >
                      Utama ({result.dataset?.rows.length ?? 0})
                    </button>
                    <button
                      type="button"
                      onClick={() => {
                        setTableScope('secondary');
                        setPage(1);
                      }}
                      className={`px-2 py-0.5 rounded text-[11.5px] font-medium transition-colors ${
                        tableScope === 'secondary'
                          ? 'bg-white text-neutral-950 shadow-xs'
                          : 'text-neutral-500 hover:text-neutral-900'
                      }`}
                    >
                      {result.secondaryDataset.name} ({result.secondaryDataset.rows.length})
                    </button>
                  </div>
                )}

                {tableScope === 'primary' && workbookSheets.length > 1 && (
                  <div
                    data-testid="ai-sheet-tabs"
                    className="inline-flex items-center gap-0.5 p-0.5 rounded-md bg-neutral-100 border border-neutral-200/80 max-w-full overflow-x-auto subtle-scroll shrink-0"
                  >
                    {workbookSheets.map((sh, sIdx) => {
                      const tabLabel = sh.primarySheetName || sh.name || `Sheet ${sIdx + 1}`;
                      return (
                        <button
                          key={`${sh.id}-${sIdx}`}
                          type="button"
                          data-testid={`ai-sheet-tab-${sIdx}`}
                          onClick={() => {
                            setActiveSheetIdx(sIdx);
                            setSelectedCell(null);
                            setPage(1);
                          }}
                          title={`Sheet ${sIdx + 1}: ${tabLabel} (${sh.rows.length.toLocaleString('id-ID')} baris, ${sh.columns.length} kolom)`}
                          className={`px-2 py-0.5 rounded text-[11.5px] font-medium whitespace-nowrap inline-flex items-center gap-1 transition-colors ${
                            activeSheetIdx === sIdx
                              ? 'bg-white text-neutral-950 shadow-xs'
                              : 'text-neutral-500 hover:text-neutral-900'
                          }`}
                        >
                          <span className="font-mono text-[10px] text-emerald-600">
                            S{sIdx + 1}
                          </span>
                          <span>{tabLabel}</span>
                          <span className="font-mono text-[10.5px] text-neutral-400">
                            ({sh.rows.length.toLocaleString('id-ID')})
                          </span>
                        </button>
                      );
                    })}
                  </div>
                )}

                <div className="relative flex-1 min-w-[150px] max-w-xs">
                  <Search className="w-3.5 h-3.5 text-neutral-400 absolute left-2.5 top-1/2 -translate-y-1/2 pointer-events-none" />
                  <input
                    type="text"
                    value={tableSearch}
                    onChange={(e) => {
                      setTableSearch(e.target.value);
                      setPage(1);
                    }}
                    placeholder="Cari di tabel hasil..."
                    aria-label="Cari di tabel hasil"
                    className="saas-input w-full h-7 pl-8 pr-2.5 rounded-md text-[12px]"
                  />
                </div>
              </div>

              <div className="flex items-center gap-2 text-[11.5px] text-neutral-500">
                <span className="font-mono tabular-nums">
                  {filteredEntries.length.toLocaleString('id-ID')} baris ·{' '}
                  {activeTableDataset.columns.length} kolom
                </span>
                {totalPages > 1 && (
                  <div className="inline-flex items-center gap-1">
                    <button
                      type="button"
                      disabled={safePage <= 1}
                      onClick={() => setPage((p) => Math.max(1, p - 1))}
                      aria-label="Halaman sebelumnya"
                      className="saas-btn-secondary h-6 w-6 rounded inline-flex items-center justify-center disabled:opacity-40"
                    >
                      <ChevronLeft className="w-3.5 h-3.5" />
                    </button>
                    <span className="font-mono tabular-nums px-1">
                      {safePage}/{totalPages}
                    </span>
                    <button
                      type="button"
                      disabled={safePage >= totalPages}
                      onClick={() => setPage((p) => Math.min(totalPages, p + 1))}
                      aria-label="Halaman berikutnya"
                      className="saas-btn-secondary h-6 w-6 rounded inline-flex items-center justify-center disabled:opacity-40"
                    >
                      <ChevronRight className="w-3.5 h-3.5" />
                    </button>
                  </div>
                )}
              </div>
            </div>

            {/* Interactive Spreadsheet-Style Preview Table */}
            <div className="flex-1 overflow-auto grid-scroll bg-white">
              {pagedEntries.length === 0 && activeTableDataset.columns.length === 0 ? (
                <div className="h-full flex items-center justify-center p-8 text-[13px] text-neutral-400">
                  Tidak ada baris data yang cocok.
                </div>
              ) : (
                <table className="w-full border-collapse text-left text-[12.5px]">
                  <thead className="sticky top-0 z-10 saas-thead-gradient border-b border-neutral-200/90">
                    <tr>
                      <th className="py-2 px-3 text-[11px] font-semibold text-neutral-500 border-r border-neutral-200/70 w-10 text-center">
                        #
                      </th>
                      {activeTableDataset.columns.map((col, cIdx) => (
                        <th
                          key={col}
                          className={`py-2 px-3 text-[11.5px] font-semibold text-neutral-700 border-r border-neutral-200/70 whitespace-nowrap ${
                            numericColSet.has(col) ? 'text-right' : 'text-left'
                          }`}
                        >
                          <span className="font-mono text-[10px] text-neutral-400 mr-1">
                            {colIndexToLetter(cIdx)}
                          </span>
                          <span>{col}</span>
                        </th>
                      ))}
                    </tr>
                  </thead>
                  <tbody>
                    {pagedEntries.map(({ row, origIdx }, idx) => {
                      const firstVal = String(row[activeTableDataset.columns[0]] ?? '')
                        .trim()
                        .toUpperCase();
                      const isTotal =
                        activeTableDataset.hasTotalRow &&
                        (firstVal === 'TOTAL' || firstVal === 'GRAND TOTAL');
                      const stripeCls = isTotal
                        ? 'bg-neutral-100 font-semibold text-neutral-950 border-t-2 border-neutral-300'
                        : idx % 2 === 0
                          ? 'saas-row-odd text-neutral-800'
                          : 'saas-row-even text-neutral-800';
                      return (
                        <tr
                          key={origIdx}
                          className={`border-b border-neutral-200/60 transition-colors ${stripeCls}`}
                        >
                          <td className="py-1.5 px-3 text-[11px] font-mono tabular-nums text-neutral-400 border-r border-neutral-200/60 text-center">
                            {isTotal ? 'Σ' : origIdx + 2}
                          </td>
                          {activeTableDataset.columns.map((col) => {
                            const val = row[col];
                            const isNum = numericColSet.has(col) && typeof val === 'number';
                            const cellFormula = activeTableDataset.cellFormulas?.[`${origIdx}:${col}`];
                            const colFmt = activeTableDataset.columnFormats?.[col];
                            const isSelected =
                              selectedCell?.rowIndex === origIdx && selectedCell?.colName === col;
                            const condCls = isTotal
                              ? ''
                              : getConditionalCellClass(val, col, activeTableDataset.conditionalFormatting);
                            const isFormulaError =
                              typeof val === 'string' && /^#(DIV\/0!|N\/A|NAME\?|VALUE!|REF!|NUM!|CYCLE!)/i.test(val);

                            return (
                              <td
                                key={col}
                                onClick={() => {
                                  if (canEditFormulaBar) {
                                    setSelectedCell({ rowIndex: origIdx, colName: col });
                                  }
                                }}
                                className={`py-1.5 px-3 border-r border-neutral-200/50 whitespace-nowrap max-w-[260px] truncate ${
                                  canEditFormulaBar ? 'cursor-pointer' : ''
                                } ${
                                  isNum || colFmt === 'currency' || colFmt === 'percent'
                                    ? 'text-right font-mono tabular-nums'
                                    : 'text-left'
                                } ${
                                  isFormulaError
                                    ? 'bg-rose-50 text-rose-700 font-semibold font-mono'
                                    : condCls
                                } ${
                                  isSelected
                                    ? 'ring-2 ring-inset ring-indigo-500 bg-indigo-50/40'
                                    : ''
                                }`}
                                title={
                                  cellFormula
                                    ? `Rumus: ${cellFormula} → ${String(val ?? '')}`
                                    : String(val ?? '')
                                }
                              >
                                {cellFormula && (
                                  <span
                                    className="inline-block w-1.5 h-1.5 rounded-full bg-indigo-500 mr-1.5 align-middle"
                                    aria-hidden="true"
                                  />
                                )}
                                {formatCellValue(val, isNum, colFmt)}
                              </td>
                            );
                          })}
                        </tr>
                      );
                    })}
                    {pagedEntries.length === 0 && (
                      <tr>
                        <td
                          colSpan={activeTableDataset.columns.length + 1}
                          className="py-10 px-4 text-left text-[12.5px] text-neutral-500"
                        >
                          <span className="sticky left-4 inline-block max-w-[90vw]">
                            {tableSearch.trim()
                              ? 'Tidak ada baris data yang cocok dengan pencarian.'
                              : `Sheet "${activeTableDataset.primarySheetName || activeTableDataset.name}" belum memiliki baris data (seluruh ${activeTableDataset.columns.length} kolom header tetap disertakan saat diunduh).`}
                          </span>
                        </td>
                      </tr>
                    )}
                  </tbody>
                </table>
              )}
            </div>
          </>
        )}

        {effectiveView === 'chart' && result.dataset?.chart && (
          <AiExcelChartPanel chart={result.dataset.chart} />
        )}

        {effectiveView === 'formulas' && (
          <AiFormulaInspectorPanel
            dataset={activeTableDataset}
            formulaAudit={activeTableDataset?.formulaAudit ?? result.dataset?.formulaAudit}
            compatibilityReport={result.compatibilityReport}
            onRepairFormulas={onRepairFormulas}
            onRunCompatibilityTest={onRunCompatibilityTest}
          />
        )}

        {effectiveView === 'document' && result.wordDocument && (
          <div className="flex-1 overflow-y-auto subtle-scroll bg-[var(--surface-canvas)] p-4 sm:p-6">
            <article className="max-w-2xl mx-auto bg-white rounded-lg border border-neutral-200/90 shadow-xs p-6 sm:p-8 text-neutral-900">
              <div className="pb-4 border-b-2 border-neutral-900/90 flex flex-wrap items-baseline justify-between gap-2">
                <div>
                  <div className="text-[15px] font-bold tracking-tight text-neutral-950">
                    {result.wordDocument.companyName}
                  </div>
                  {result.wordDocument.companyAddress && (
                    <div className="text-[11.5px] text-neutral-500 mt-0.5">
                      {result.wordDocument.companyAddress}
                    </div>
                  )}
                </div>
                <div className="text-[11.5px] text-neutral-500 font-mono">
                  {result.wordDocument.dateText}
                </div>
              </div>

              {editingWordDoc ? (
                <form
                  onSubmit={handleSaveWordDocEdits}
                  data-testid="word-doc-inline-editor"
                  className="mt-5 space-y-4"
                >
                  <div>
                    <label className="block text-[11px] font-semibold uppercase tracking-wide text-neutral-500 mb-1">
                      Judul Dokumen
                    </label>
                    <input
                      type="text"
                      value={draftDocTitle}
                      onChange={(e) => setDraftDocTitle(e.target.value)}
                      className="saas-input w-full h-9 px-3 rounded-md text-[14px] font-semibold"
                    />
                  </div>
                  {draftDocSections.map((sec, sIdx) => (
                    <div
                      key={sIdx}
                      className="p-3 rounded-lg border border-neutral-200 bg-[var(--surface-panel)] space-y-2"
                    >
                      <input
                        type="text"
                        value={sec.heading}
                        onChange={(e) =>
                          setDraftDocSections((prev) =>
                            prev.map((item, i) =>
                              i === sIdx ? { ...item, heading: e.target.value } : item
                            )
                          )
                        }
                        placeholder={`Judul Bagian ${sIdx + 1}`}
                        className="saas-input w-full h-8 px-2.5 rounded text-[13px] font-semibold"
                      />
                      <textarea
                        rows={4}
                        value={sec.body}
                        onChange={(e) =>
                          setDraftDocSections((prev) =>
                            prev.map((item, i) =>
                              i === sIdx ? { ...item, body: e.target.value } : item
                            )
                          )
                        }
                        className="saas-input w-full p-2.5 rounded text-[12.5px] leading-relaxed"
                      />
                    </div>
                  ))}
                  <div className="flex items-center gap-2 pt-1">
                    <button
                      type="submit"
                      className="saas-btn-primary h-8 px-3 rounded-md text-[12px] font-medium inline-flex items-center gap-1.5"
                    >
                      <Check className="w-3.5 h-3.5" />
                      <span>Simpan Perubahan</span>
                    </button>
                    <button
                      type="button"
                      onClick={() => setEditingWordDoc(false)}
                      className="saas-btn-ghost h-8 px-2.5 rounded-md text-[12px]"
                    >
                      Batal
                    </button>
                  </div>
                </form>
              ) : (
                <>
                  <div className="mt-5">
                    <h3 className="text-[16px] font-bold tracking-tight text-neutral-950">
                      {result.wordDocument.title}
                    </h3>
                    {result.wordDocument.subtitle && (
                      <p className="text-[12px] text-neutral-500 mt-0.5">
                        {result.wordDocument.subtitle}
                      </p>
                    )}

                    <dl className="mt-3 grid grid-cols-1 gap-1 text-[12.5px] text-neutral-700">
                      {result.wordDocument.docNumber && (
                        <div className="flex gap-2">
                          <dt className="w-20 text-neutral-500 shrink-0">Nomor</dt>
                          <dd className="font-mono text-neutral-900">
                            {result.wordDocument.docNumber}
                          </dd>
                        </div>
                      )}
                      {result.wordDocument.subject && (
                        <div className="flex gap-2">
                          <dt className="w-20 text-neutral-500 shrink-0">Perihal</dt>
                          <dd className="font-medium text-neutral-900">
                            {result.wordDocument.subject}
                          </dd>
                        </div>
                      )}
                      {result.wordDocument.recipient && (
                        <div className="flex gap-2">
                          <dt className="w-20 text-neutral-500 shrink-0">Kepada</dt>
                          <dd className="text-neutral-900">{result.wordDocument.recipient}</dd>
                        </div>
                      )}
                    </dl>
                  </div>

                  {result.wordDocument.summaryHighlights &&
                    result.wordDocument.summaryHighlights.length > 0 && (
                      <div className="mt-5 grid grid-cols-2 sm:grid-cols-4 gap-2">
                        {result.wordDocument.summaryHighlights.map((h) => (
                          <div
                            key={h.label}
                            className="p-2.5 rounded-md bg-[var(--surface-sidebar)] border border-neutral-200/80"
                          >
                            <div className="text-[10.5px] text-neutral-500 truncate">
                              {h.label}
                            </div>
                            <div className="text-[13.5px] font-semibold font-mono tabular-nums text-neutral-900 mt-0.5">
                              {h.value}
                            </div>
                          </div>
                        ))}
                      </div>
                    )}

                  <div className="mt-5 space-y-4 text-[13px] leading-relaxed text-neutral-800">
                    {result.wordDocument.sections.map((sec, sIdx) => (
                      <div key={sIdx} className="space-y-2">
                        {sec.heading && (
                          <h4 className="text-[13.5px] font-semibold text-neutral-950">
                            {sec.heading}
                          </h4>
                        )}
                        {sec.paragraphs.map((p, pIdx) => (
                          <p key={pIdx}>{p}</p>
                        ))}
                        {sec.bullets && sec.bullets.length > 0 && (
                          <ul className="list-disc pl-5 space-y-1 text-neutral-700">
                            {sec.bullets.map((b, bIdx) => (
                              <li key={bIdx}>{b}</li>
                            ))}
                          </ul>
                        )}
                      </div>
                    ))}
                  </div>
                </>
              )}

              {result.wordDocument.table &&
                result.wordDocument.table.columns.length > 0 &&
                result.wordDocument.table.rows.length > 0 && (
                  <div className="mt-5 overflow-x-auto border border-neutral-200/90 rounded-md">
                    <table className="w-full border-collapse text-left text-[11.5px]">
                      <thead className="saas-thead-gradient border-b border-neutral-200">
                        <tr>
                          {result.wordDocument.table.columns.map((col) => (
                            <th
                              key={col}
                              className="py-1.5 px-2.5 font-semibold text-neutral-700 border-r border-neutral-200/70 last:border-r-0 whitespace-nowrap"
                            >
                              {col}
                            </th>
                          ))}
                        </tr>
                      </thead>
                      <tbody>
                        {result.wordDocument.table.rows.slice(0, 30).map((row, rIdx) => {
                          const firstVal = String(
                            row[result.wordDocument!.table!.columns[0]] ?? ''
                          )
                            .trim()
                            .toUpperCase();
                          const isTotal =
                            result.wordDocument!.table!.hasTotalRow &&
                            (firstVal === 'TOTAL' || firstVal === 'GRAND TOTAL');
                          return (
                            <tr
                              key={rIdx}
                              className={`border-b border-neutral-200/60 last:border-b-0 ${
                                isTotal
                                  ? 'bg-neutral-100 font-semibold text-neutral-950'
                                  : rIdx % 2 === 0
                                    ? 'saas-row-odd'
                                    : 'saas-row-even'
                              }`}
                            >
                              {result.wordDocument!.table!.columns.map((col) => (
                                <td
                                  key={col}
                                  className="py-1.5 px-2.5 text-neutral-800 border-r border-neutral-200/50 last:border-r-0 whitespace-nowrap"
                                >
                                  {typeof row[col] === 'number'
                                    ? (row[col] as number).toLocaleString('id-ID')
                                    : String(row[col] ?? '')}
                                </td>
                              ))}
                            </tr>
                          );
                        })}
                      </tbody>
                    </table>
                    {result.wordDocument.table.rows.length > 30 && (
                      <div className="px-3 py-1.5 bg-neutral-50 border-t border-neutral-200 text-[11px] text-neutral-500">
                        Menampilkan 30 dari {result.wordDocument.table.rows.length} baris di pratinjau (semua baris ikut terunduh pada file Word & PDF).
                      </div>
                    )}
                  </div>
                )}

              {result.wordDocument.senderName && (
                <div className="mt-8 pt-4 text-[12.5px] text-neutral-700">
                  <div>Hormat kami,</div>
                  <div className="mt-12 font-semibold text-neutral-950">
                    {result.wordDocument.senderName}
                  </div>
                  {result.wordDocument.senderRole && (
                    <div className="text-[11.5px] text-neutral-500">
                      {result.wordDocument.senderRole}
                    </div>
                  )}
                </div>
              )}
            </article>
          </div>
        )}

        {effectiveView === 'steps' && (
          <div className="flex-1 overflow-y-auto subtle-scroll p-4 sm:p-5 bg-white">
            <h3 className="text-[12.5px] font-semibold text-neutral-900 mb-3">
              Rincian Langkah Eksekusi ({result.stepLogs.length} langkah)
            </h3>
            <ol className="space-y-2.5">
              {result.stepLogs.map((step) => (
                <li
                  key={step.stepNumber}
                  className="p-3 rounded-lg border border-neutral-200/80 bg-[var(--surface-panel)] flex items-start gap-3"
                >
                  <div
                    className={`w-6 h-6 rounded-full flex items-center justify-center shrink-0 mt-0.5 text-[11px] font-mono font-semibold ${
                      step.status === 'error'
                        ? 'bg-rose-100 text-rose-700'
                        : step.status === 'warning'
                          ? 'bg-amber-100 text-amber-700'
                          : 'bg-emerald-100 text-emerald-700'
                    }`}
                  >
                    {step.status === 'done' ? (
                      <CheckCircle2 className="w-3.5 h-3.5" />
                    ) : (
                      step.stepNumber
                    )}
                  </div>
                  <div className="min-w-0">
                    <div className="text-[13px] font-medium text-neutral-900">{step.label}</div>
                    <div className="text-[12px] text-neutral-600 mt-0.5">{step.detail}</div>
                  </div>
                </li>
              ))}
            </ol>
          </div>
        )}

        {effectiveView === 'audit' && result.selfCheck && (
          <div
            data-testid="ai-self-check-panel"
            className="flex-1 overflow-y-auto subtle-scroll p-4 sm:p-5 bg-white space-y-3"
          >
            <div
              className={`p-3 rounded-lg border ${
                result.selfCheck.overallStatus === 'pass'
                  ? 'bg-emerald-50/70 border-emerald-200/80 text-emerald-950'
                  : 'bg-amber-50/70 border-amber-200/80 text-amber-950'
              }`}
            >
              <div className="flex items-center gap-2 text-[13px] font-semibold">
                <ShieldCheck className="w-4 h-4 shrink-0" />
                <span>Hasil Pemeriksaan Otomatis (Self-Check)</span>
              </div>
              <p className="text-[12px] mt-1 opacity-90">{result.selfCheck.summary}</p>
            </div>

            <div className="space-y-2">
              {result.selfCheck.checks.map((chk) => (
                <div
                  key={chk.id}
                  className="p-3 rounded-lg border border-neutral-200/80 bg-[var(--surface-panel)] flex items-start gap-2.5"
                >
                  <span
                    className={`mt-0.5 px-1.5 py-0.5 rounded text-[10.5px] font-semibold shrink-0 ${
                      chk.status === 'pass'
                        ? 'bg-emerald-100 text-emerald-800'
                        : chk.status === 'repaired'
                          ? 'bg-indigo-100 text-indigo-800'
                          : 'bg-amber-100 text-amber-800'
                    }`}
                  >
                    {chk.status === 'pass'
                      ? 'OK'
                      : chk.status === 'repaired'
                        ? 'DIPERBAIKI'
                        : 'CATATAN'}
                  </span>
                  <div className="min-w-0">
                    <div className="text-[12.5px] font-semibold text-neutral-900">{chk.label}</div>
                    <div className="text-[12px] text-neutral-600 mt-0.5">{chk.detail}</div>
                  </div>
                </div>
              ))}
            </div>
          </div>
        )}
      </div>
    </section>
  );
};
