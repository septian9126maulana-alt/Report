import React from 'react';
import {
  AlertTriangle,
  Check,
  ClipboardList,
  Database,
  FileSpreadsheet,
  FileText,
  FunctionSquare,
  Layers,
  Pencil,
  Play,
  Table2,
  X,
} from 'lucide-react';
import type { AiInstructionPreview } from '../ai/types';

interface AiInstructionPreviewCardProps {
  preview: AiInstructionPreview;
  disabled?: boolean;
  onApprove: (preview: AiInstructionPreview) => void;
  onEdit: (preview: AiInstructionPreview) => void;
  onCancel: (preview: AiInstructionPreview) => void;
}

const STRUCTURE_KIND_LABEL: Record<AiInstructionPreview['outputStructure']['kind'], string> = {
  table: 'Struktur Tabel Hasil',
  multi_sheet: 'Struktur Multi-Sheet (1 File Excel)',
  pivot: 'Struktur Pivot Table',
  comparison: 'Struktur Tabel Perbandingan',
  example_excel: 'Struktur Mengikuti File Contoh Excel',
  word: 'Struktur Dokumen Word',
  chart: 'Struktur Grafik & Data',
};

export const AiInstructionPreviewCard: React.FC<AiInstructionPreviewCardProps> = ({
  preview,
  disabled = false,
  onApprove,
  onEdit,
  onCancel,
}) => {
  const isPending = preview.status === 'pending';

  const statusMeta =
    preview.status === 'approved'
      ? { label: 'Disetujui & Diproses', cls: 'bg-emerald-50 text-emerald-700 border-emerald-200/80' }
      : preview.status === 'cancelled'
        ? { label: 'Dibatalkan', cls: 'bg-rose-50 text-rose-700 border-rose-200/80' }
        : preview.status === 'superseded'
          ? { label: 'Diperbarui', cls: 'bg-neutral-100 text-neutral-500 border-neutral-200/80' }
          : { label: 'Menunggu Persetujuan', cls: 'bg-indigo-50 text-indigo-700 border-indigo-200/80' };

  const struct = preview.outputStructure;

  return (
    <div
      data-testid="ai-instruction-preview-card"
      data-preview-status={preview.status}
      data-preview-revision={preview.revision}
      className={`rounded-xl border transition-colors overflow-hidden ${
        isPending
          ? 'border-indigo-200/95 bg-white shadow-xs'
          : 'border-neutral-200/80 bg-[var(--surface-panel)] opacity-85'
      }`}
    >
      {/* Card Header */}
      <div
        className={`px-3.5 py-2.5 border-b flex flex-wrap items-center justify-between gap-2 ${
          isPending
            ? 'border-indigo-100 bg-indigo-50/35'
            : 'border-neutral-200/70 bg-neutral-50/70'
        }`}
      >
        <div className="flex items-center gap-2 min-w-0">
          <ClipboardList
            className={`w-4 h-4 shrink-0 ${isPending ? 'text-indigo-600' : 'text-neutral-500'}`}
          />
          <span className="text-[12.5px] font-semibold text-neutral-900">
            Preview Instruksi &amp; Hasil
          </span>
          <span className="px-1.5 py-0.5 rounded bg-white border border-neutral-200/90 text-[10.5px] font-mono font-medium text-neutral-600">
            Revisi {preview.revision}
          </span>
        </div>

        <span
          className={`px-2 py-0.5 rounded border text-[11px] font-medium ${statusMeta.cls}`}
        >
          {statusMeta.label}
        </span>
      </div>

      {/* Structured Preview Content */}
      <div className="p-3.5 space-y-3 text-[12.5px] text-neutral-800">
        {/* 1. Tujuan Pekerjaan */}
        <div>
          <div className="text-[11px] font-semibold uppercase tracking-wide text-neutral-400">
            Tujuan Pekerjaan
          </div>
          <p className="mt-0.5 text-[13px] font-medium text-neutral-950 leading-snug">
            {preview.objective}
          </p>
        </div>

        {/* 2. File atau Template yang Digunakan */}
        <div>
          <div className="text-[11px] font-semibold uppercase tracking-wide text-neutral-400">
            File / Template yang Digunakan
          </div>
          {preview.sources.length > 0 ? (
            <div className="mt-1 flex flex-wrap gap-1.5">
              {preview.sources.map((src) => (
                <span
                  key={src.id}
                  className="inline-flex items-center gap-1.5 px-2 py-1 rounded-md border border-neutral-200/90 bg-[var(--surface-subtle)] text-[11.5px] text-neutral-800"
                >
                  {src.kind === 'uploaded' ? (
                    <FileSpreadsheet className="w-3.5 h-3.5 text-emerald-600 shrink-0" />
                  ) : src.kind === 'active' ? (
                    <Database className="w-3.5 h-3.5 text-indigo-600 shrink-0" />
                  ) : (
                    <Layers className="w-3.5 h-3.5 text-neutral-500 shrink-0" />
                  )}
                  <span className="font-medium">{src.name}</span>
                  {src.rowCount !== undefined && (
                    <span className="font-mono text-[10.5px] text-neutral-400">
                      ({src.rowCount.toLocaleString('id-ID')} brs)
                    </span>
                  )}
                </span>
              ))}
            </div>
          ) : (
            <div className="mt-0.5 text-[12px] text-neutral-500">
              Menggunakan konteks data / dokumen aktif
            </div>
          )}
        </div>

        {/* 3. Langkah Pengolahan */}
        <div>
          <div className="text-[11px] font-semibold uppercase tracking-wide text-neutral-400">
            Langkah Pengolahan ({preview.processingSteps.length})
          </div>
          <ol className="mt-1 space-y-1 text-[12px] text-neutral-700">
            {preview.processingSteps.map((step, idx) => (
              <li key={`${idx}-${step}`} className="flex items-baseline gap-2">
                <span className="font-mono text-[11px] text-neutral-400 shrink-0">
                  {idx + 1}.
                </span>
                <span>{step}</span>
              </li>
            ))}
          </ol>
        </div>

        {/* 4. Struktur Kolom atau Dokumen Hasil */}
        <div className="p-2.5 rounded-lg bg-[var(--surface-subtle)] border border-neutral-200/80 space-y-2">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <div className="inline-flex items-center gap-1.5 text-[11.5px] font-semibold text-neutral-800">
              {struct.kind === 'word' ? (
                <FileText className="w-3.5 h-3.5 text-blue-600" />
              ) : (
                <Table2 className="w-3.5 h-3.5 text-indigo-600" />
              )}
              <span>{STRUCTURE_KIND_LABEL[struct.kind]}</span>
            </div>
            <div className="text-[11px] font-mono text-neutral-500">
              {struct.sheets && struct.sheets.length > 0 && `${struct.sheets.length} sheet`}
              {struct.columns && struct.columns.length > 0 && `${struct.columns.length} kolom`}
              {struct.estimatedRows !== undefined &&
                ` · ~${struct.estimatedRows.toLocaleString('id-ID')} baris`}
              {struct.hasTotalRow ? ' · + Grand Total' : ''}
            </div>
          </div>

          {struct.exampleFileName && (
            <div className="px-2 py-1.5 rounded bg-emerald-50/80 border border-emerald-200/80 text-[11.5px] text-emerald-900">
              <span className="font-semibold">Mengikuti File Contoh:</span> {struct.exampleFileName}
              {struct.exampleHighlights && struct.exampleHighlights.length > 0 && (
                <span className="text-emerald-800">
                  {' '}
                  ({struct.exampleHighlights.join(' · ')})
                </span>
              )}
            </div>
          )}

          {struct.wordSections && struct.wordSections.length > 0 && (
            <div>
              <div className="text-[11px] text-neutral-500 mb-1">
                Bagian Dokumen ({struct.title}):
              </div>
              <div className="flex flex-wrap gap-1.5">
                {struct.wordSections.map((sec, idx) => (
                  <span
                    key={`${idx}-${sec}`}
                    className="px-2 py-0.5 rounded bg-white border border-blue-200/80 text-[11.5px] font-medium text-blue-950"
                  >
                    {idx + 1}. {sec}
                  </span>
                ))}
              </div>
            </div>
          )}

          {struct.sheets && struct.sheets.length > 0 && (
            <div className="space-y-1.5" data-testid="preview-sheets-list">
              {struct.sheets.map((sh, sIdx) => (
                <div
                  key={`${sIdx}-${sh.name}`}
                  className="px-2.5 py-1.5 rounded bg-white border border-neutral-200/90 flex flex-col gap-0.5"
                >
                  <div className="flex items-center justify-between gap-2 text-[11.5px]">
                    <span className="inline-flex items-center gap-1.5 font-semibold text-neutral-900 min-w-0">
                      <FileSpreadsheet className="w-3.5 h-3.5 text-emerald-600 shrink-0" />
                      <span className="truncate">
                        Sheet {sIdx + 1}: {sh.name}
                      </span>
                    </span>
                    <span className="font-mono text-[10.5px] text-neutral-500 shrink-0">
                      {sh.rowCount.toLocaleString('id-ID')} brs · {sh.columnCount} kol
                    </span>
                  </div>
                  <div className="text-[10.5px] text-neutral-500 truncate pl-5">
                    {sh.columns.slice(0, 6).join(', ')}
                    {sh.columns.length > 6 ? `, +${sh.columns.length - 6} kolom` : ''}
                  </div>
                </div>
              ))}
            </div>
          )}

          {struct.columns && struct.columns.length > 0 && (
            <div>
              {struct.kind === 'word' && (
                <div className="text-[11px] text-neutral-500 mb-1">Kolom Tabel Lampiran:</div>
              )}
              <div className="flex flex-wrap gap-1.5" data-testid="preview-columns-list">
                {struct.columns.map((col, idx) => (
                  <span
                    key={`${idx}-${col}`}
                    className="inline-flex items-center gap-1 px-2 py-0.5 rounded bg-white border border-neutral-200/90 text-[11.5px] font-medium text-neutral-900"
                  >
                    <span className="font-mono text-[10px] text-neutral-400">{idx + 1}</span>
                    <span>{col}</span>
                  </span>
                ))}
              </div>
            </div>
          )}

          {struct.excludedColumns && struct.excludedColumns.length > 0 && (
            <div className="text-[11.5px] text-rose-700 flex flex-wrap items-center gap-1.5">
              <span className="font-medium">Kolom Dikecualikan:</span>
              {struct.excludedColumns.map((col) => (
                <span
                  key={col}
                  className="px-1.5 py-0.5 rounded bg-rose-50 border border-rose-200/80 line-through"
                >
                  {col}
                </span>
              ))}
            </div>
          )}
        </div>

        {/* 5 & 6. Rumus/Metode + Format File Hasil (2-column compact row) */}
        <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
          <div>
            <div className="inline-flex items-center gap-1 text-[11px] font-semibold uppercase tracking-wide text-neutral-400">
              <FunctionSquare className="w-3 h-3" />
              <span>Rumus / Metode</span>
            </div>
            <ul className="mt-1 space-y-0.5 text-[12px] text-neutral-700">
              {preview.formulasAndMethods.map((m, idx) => (
                <li key={idx} className="leading-snug">
                  • {m}
                </li>
              ))}
            </ul>
          </div>

          <div>
            <div className="text-[11px] font-semibold uppercase tracking-wide text-neutral-400">
              Format File Hasil
            </div>
            <div className="mt-1 text-[12.5px] font-medium text-neutral-900">
              {preview.outputFormat}
            </div>
          </div>
        </div>

        {/* 7. Ketentuan Khusus */}
        {preview.specialRules.length > 0 && (
          <div>
            <div className="text-[11px] font-semibold uppercase tracking-wide text-neutral-400">
              Ketentuan Khusus Pengguna
            </div>
            <ul className="mt-1 space-y-0.5 text-[12px] text-neutral-700">
              {preview.specialRules.map((rule, idx) => (
                <li key={idx} className="flex items-start gap-1.5">
                  <Check className="w-3.5 h-3.5 text-emerald-600 shrink-0 mt-0.5" />
                  <span>{rule}</span>
                </li>
              ))}
            </ul>
          </div>
        )}

        {/* Warnings if dry-run detected any issue */}
        {preview.warnings && preview.warnings.length > 0 && (
          <div className="p-2.5 rounded-lg bg-amber-50/90 border border-amber-200/90 text-[12px] text-amber-950 space-y-1">
            <div className="flex items-center gap-1.5 font-semibold text-amber-800">
              <AlertTriangle className="w-3.5 h-3.5 shrink-0" />
              <span>Catatan Pra-Proses</span>
            </div>
            <ul className="list-disc pl-4 space-y-0.5 text-[11.5px]">
              {preview.warnings.map((w, idx) => (
                <li key={idx}>{w}</li>
              ))}
            </ul>
          </div>
        )}
      </div>

      {/* Action Buttons (Requirement #2) */}
      {isPending && (
        <div className="px-3.5 py-2.5 border-t border-neutral-200/80 bg-[var(--surface-panel)] space-y-2">
          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              disabled={disabled}
              data-testid="preview-approve-btn"
              onClick={() => onApprove(preview)}
              className="saas-btn-primary h-8 px-3 rounded-md inline-flex items-center gap-1.5 text-[12px] font-medium disabled:opacity-50"
            >
              <Play className="w-3.5 h-3.5" />
              <span>Setujui dan Proses</span>
            </button>
            <button
              type="button"
              disabled={disabled}
              data-testid="preview-edit-btn"
              onClick={() => onEdit(preview)}
              className="saas-btn-secondary h-8 px-3 rounded-md inline-flex items-center gap-1.5 text-[12px] font-medium disabled:opacity-50"
            >
              <Pencil className="w-3.5 h-3.5 text-neutral-600" />
              <span>Ubah Instruksi</span>
            </button>
            <button
              type="button"
              disabled={disabled}
              data-testid="preview-cancel-btn"
              onClick={() => onCancel(preview)}
              className="saas-btn-ghost h-8 px-2.5 rounded-md inline-flex items-center gap-1 text-[12px] font-medium text-neutral-600 hover:text-rose-700 hover:bg-rose-50 disabled:opacity-50"
            >
              <X className="w-3.5 h-3.5" />
              <span>Batalkan</span>
            </button>
          </div>
          <div className="text-[11px] text-neutral-400">
            Atau ketik koreksi langsung di chat (mis. &ldquo;Jangan masukkan kolom ...&rdquo;, &ldquo;Tambahkan total di bawah&rdquo;) lalu ketik &ldquo;Setuju, proses&rdquo;.
          </div>
        </div>
      )}
    </div>
  );
};
