import { detectNumericColumns, toNumber } from './excelEngine';
import type { AiDataset, AiWordDocument, AiWordSection, WordExampleTemplate } from './types';

function formatIndonesianDate(date = new Date()): string {
  return date.toLocaleDateString('id-ID', {
    day: 'numeric',
    month: 'long',
    year: 'numeric',
  });
}

function generateDocumentNumber(prefix: string): string {
  const now = new Date();
  const y = now.getFullYear();
  const m = String(now.getMonth() + 1).padStart(2, '0');
  const seq = String(Math.floor(100 + (now.getTime() % 899)));
  return `${seq}/${prefix}/YUNA-OPS/${m}/${y}`;
}

function computeDatasetHighlights(dataset: AiDataset): Array<{ label: string; value: string }> {
  const numCols = detectNumericColumns(dataset);
  const dataRows = dataset.rows.filter((r) => {
    const first = String(r[dataset.columns[0]] ?? '').trim().toUpperCase();
    return first !== 'TOTAL' && first !== 'GRAND TOTAL';
  });

  const highlights: Array<{ label: string; value: string }> = [
    { label: 'Total Baris Data', value: dataRows.length.toLocaleString('id-ID') },
    { label: 'Jumlah Kolom', value: String(dataset.columns.length) },
  ];

  const nonPctNumCols = numCols.filter(
    (c) =>
      dataset.columnFormats?.[c] !== 'percent' &&
      !/\b(persentase|persen|kontribusi|proporsi|share|percentage|pct)\b|%/i.test(c)
  );

  for (const col of nonPctNumCols.slice(0, 2)) {
    const total = dataRows.reduce((acc, r) => acc + toNumber(r[col]), 0);
    const label = /^total\b/i.test(col) ? col : `Total ${col}`;
    highlights.push({
      label,
      value: (Math.round(total * 100) / 100).toLocaleString('id-ID'),
    });
  }

  return highlights;
}

/**
 * Converts an active Excel/table dataset into a structured Word document
 */
export function convertDatasetToWordDocument(
  dataset: AiDataset,
  options?: {
    title?: string;
    notes?: string;
    isReport?: boolean;
    includeConclusion?: boolean;
    wordExampleTemplate?: WordExampleTemplate;
  }
): AiWordDocument {
  const highlights = computeDatasetHighlights(dataset);
  const tpl = options?.wordExampleTemplate;
  const title =
    options?.title?.trim() ||
    tpl?.title ||
    (options?.isReport ? `Laporan Operasional — ${dataset.name}` : `Dokumen Data — ${dataset.name}`);

  const dataRows = dataset.rows.filter((r) => {
    const first = String(r[dataset.columns[0]] ?? '').trim().toUpperCase();
    return first !== 'TOTAL' && first !== 'GRAND TOTAL';
  });
  const dataRowCount = dataRows.length;

  const numCols = detectNumericColumns(dataset);
  const metricBullets = numCols.slice(0, 4).map((col) => {
    const total = dataRows.reduce((acc, r) => acc + toNumber(r[col]), 0);
    const isPct =
      dataset.columnFormats?.[col] === 'percent' ||
      /\b(persentase|persen|kontribusi|proporsi|share|percentage|pct)\b|%/i.test(col);
    if (isPct) {
      return `${col}: ${(Math.round(total * 1000) / 10).toFixed(1)}%`;
    }
    return `${col}: ${(Math.round(total * 100) / 100).toLocaleString('id-ID')}`;
  });

  // Build data-grounded conclusion points when requested or when generating a formal report
  const wantConclusion = Boolean(options?.includeConclusion || options?.isReport);
  const primaryDimCol = dataset.columns.find((c) => !numCols.includes(c)) ?? dataset.columns[0];
  const primaryMetricCol =
    numCols.find((c) => /qty|quantity|total|nilai|harga|amount|stok/i.test(c) && !/persen|%/i.test(c)) ??
    numCols[0];

  const conclusionBullets: string[] = [];
  if (wantConclusion && dataRows.length > 0 && primaryMetricCol) {
    const sorted = [...dataRows].sort(
      (a, b) => toNumber(b[primaryMetricCol]) - toNumber(a[primaryMetricCol])
    );
    const top = sorted[0];
    const bottom = sorted[sorted.length - 1];
    const grandTotal = dataRows.reduce((acc, r) => acc + toNumber(r[primaryMetricCol]), 0);
    const avgVal = grandTotal / dataRows.length;

    conclusionBullets.push(
      `Total keseluruhan ${primaryMetricCol} mencapai ${(Math.round(grandTotal * 100) / 100).toLocaleString('id-ID')} dari ${dataRowCount.toLocaleString('id-ID')} entri (rata-rata ${(Math.round(avgVal * 100) / 100).toLocaleString('id-ID')} per entri).`
    );
    if (top && primaryDimCol) {
      const topVal = toNumber(top[primaryMetricCol]);
      const share = grandTotal > 0 ? ((topVal / grandTotal) * 100).toFixed(1) : '0.0';
      conclusionBullets.push(
        `Nilai tertinggi berada pada "${String(top[primaryDimCol] ?? '-')}" dengan ${primaryMetricCol} sebesar ${topVal.toLocaleString('id-ID')} (${share}% dari total).`
      );
    }
    if (bottom && bottom !== top && primaryDimCol) {
      conclusionBullets.push(
        `Nilai terendah berada pada "${String(bottom[primaryDimCol] ?? '-')}" dengan ${primaryMetricCol} sebesar ${toNumber(bottom[primaryMetricCol]).toLocaleString('id-ID')}.`
      );
    }
  }

  const sections: AiWordSection[] = [];
  if (tpl && tpl.headings.length > 0) {
    tpl.headings.forEach((h, idx) => {
      sections.push({
        heading: h,
        paragraphs: [
          idx === 0
            ? `Disusun mengikuti struktur contoh "${tpl.sourceFileName}" berdasarkan data "${dataset.name}" (${dataRowCount.toLocaleString('id-ID')} baris, ${dataset.columns.length} kolom).`
            : `Bagian ini diselaraskan dengan format "${tpl.sourceFileName}" sesuai data aktif.`,
        ],
        bullets: idx === 0 && metricBullets.length > 0 ? metricBullets : undefined,
      });
    });
  } else {
    sections.push({
      heading: '1. Ringkasan Data',
      paragraphs: [
        `Dokumen ini disusun dari data "${dataset.name}" yang mencakup ${dataRowCount.toLocaleString('id-ID')} baris data dan ${dataset.columns.length} kolom (${dataset.columns.join(', ')}).`,
        ...(options?.notes ? [options.notes] : []),
      ],
      bullets: metricBullets.length > 0 ? metricBullets : undefined,
    });

    sections.push({
      heading: '2. Tabel Data',
      paragraphs: [
        'Berikut tabel data lengkap sesuai instruksi yang siap diunduh dalam format Microsoft Word (.docx) maupun PDF (.pdf).',
      ],
    });
  }

  if (wantConclusion) {
    sections.push({
      heading: tpl && tpl.headings.length > 0 ? 'Kesimpulan' : '3. Kesimpulan',
      paragraphs: [
        conclusionBullets.length > 0
          ? `Berdasarkan hasil pengolahan data "${dataset.name}", berikut poin kesimpulan utama yang dapat dijadikan dasar keputusan operasional:`
          : `Data "${dataset.name}" telah selesai diolah dan diverifikasi dengan total ${dataRowCount.toLocaleString('id-ID')} baris siap digunakan.`,
      ],
      bullets: conclusionBullets.length > 0 ? conclusionBullets : undefined,
    });
  }

  // Keep all exact requested columns (up to 12 for readability)
  const displayCols = dataset.columns.slice(0, 12);
  const displayRows = dataset.rows.slice(0, 200).map((r) => {
    const out: Record<string, string | number> = {};
    for (const c of displayCols) out[c] = r[c] ?? '';
    return out;
  });

  return {
    id: `doc-report-${Date.now()}`,
    kind: options?.isReport ? 'report' : 'converted-table',
    title,
    subtitle: `Sumber Data: ${dataset.name}`,
    docNumber: generateDocumentNumber(options?.isReport ? 'LAP' : 'DOK'),
    dateText: formatIndonesianDate(),
    companyName: 'PT. YUNA ASIA',
    companyAddress: 'Divisi Operasional Warehouse & Supply Chain · Jakarta, Indonesia',
    senderName: 'Tim Operasional Warehouse',
    senderRole: 'Warehouse & Inventory Control · PT. YUNA ASIA',
    summaryHighlights: highlights,
    sections,
    table: {
      columns: displayCols,
      rows: displayRows,
      hasTotalRow: dataset.hasTotalRow,
    },
    createdAt: new Date().toISOString(),
  };
}

/**
 * Generates an official formal letter (Surat Resmi) with optional attached summary table
 */
export function generateOfficialLetter(options: {
  title?: string;
  recipient?: string;
  subject?: string;
  senderName?: string;
  bodyNotes?: string;
  attachedDataset?: AiDataset;
}): AiWordDocument {
  const subject = options.subject?.trim() || options.title?.trim() || 'Pemberitahuan & Konfirmasi Data Operasional Transfer Barang';
  const recipient = options.recipient?.trim() || 'Yth. Pimpinan / Kepala Store & Tim Operasional';
  const attached = options.attachedDataset;

  const sections: AiWordSection[] = [
    {
      paragraphs: [
        'Dengan hormat,',
        options.bodyNotes?.trim() ||
          `Sehubungan dengan kegiatan operasional distribusi dan rekonsiliasi dokumen transfer stok (ITR / TOut / TIn / SO) di lingkungan PT. YUNA ASIA, bersama ini kami sampaikan informasi resmi terkait ${subject.toLowerCase()}.`,
      ],
    },
  ];

  if (attached && attached.rows.length > 0) {
    const highlights = computeDatasetHighlights(attached);
    sections.push({
      heading: 'Rincian Data Terlampir',
      paragraphs: [
        `Berdasarkan data "${attached.name}", berikut kami lampirkan rincian dokumen yang perlu menjadi perhatian bersama:`,
      ],
      bullets: highlights.map((h) => `${h.label}: ${h.value}`),
    });
  } else {
    sections.push({
      paragraphs: [
        'Mohon agar pihak terkait dapat melakukan pengecekan kesesuaian dokumen serta konfirmasi penerimaan barang sesuai prosedur operasional standar yang berlaku.',
      ],
    });
  }

  sections.push({
    paragraphs: [
      'Demikian surat resmi ini kami sampaikan. Atas perhatian dan kerja sama yang baik, kami ucapkan terima kasih.',
    ],
  });

  const displayCols = attached ? attached.columns.slice(0, 8) : [];
  const displayRows = attached
    ? attached.rows.slice(0, 100).map((r) => {
        const out: Record<string, string | number> = {};
        for (const c of displayCols) out[c] = r[c] ?? '';
        return out;
      })
    : [];

  return {
    id: `doc-letter-${Date.now()}`,
    kind: 'letter',
    title: options.title?.trim() || 'SURAT RESMI OPERASIONAL',
    docNumber: generateDocumentNumber('SRT'),
    dateText: `Jakarta, ${formatIndonesianDate()}`,
    companyName: 'PT. YUNA ASIA',
    companyAddress: 'Warehouse & Distribution Operations · Jakarta, Indonesia',
    recipient,
    subject,
    senderName: options.senderName?.trim() || 'Manajemen Operasional Warehouse',
    senderRole: 'PT. YUNA ASIA',
    summaryHighlights: attached ? computeDatasetHighlights(attached) : undefined,
    sections,
    table:
      attached && displayCols.length > 0
        ? {
            columns: displayCols,
            rows: displayRows,
            hasTotalRow: attached.hasTotalRow,
          }
        : undefined,
    createdAt: new Date().toISOString(),
  };
}

/**
 * Fills placeholders ({{key}} or [key]) inside an uploaded Word template text
 */
export function fillWordTemplateDocument(
  templateName: string,
  rawText: string,
  variables: Record<string, string>,
  attachedDataset?: AiDataset
): AiWordDocument {
  let filled = rawText;

  // Fill from explicit variables
  for (const [k, v] of Object.entries(variables)) {
    const escaped = k.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    filled = filled.replace(new RegExp(`\\{\\{\\s*${escaped}\\s*\\}\\}`, 'gi'), v);
    filled = filled.replace(new RegExp(`\\[\\s*${escaped}\\s*\\]`, 'gi'), v);
  }

  // Also fill from first row of attached dataset if placeholders remain
  if (attachedDataset && attachedDataset.rows.length > 0) {
    const firstRow = attachedDataset.rows[0];
    for (const [col, val] of Object.entries(firstRow)) {
      const escaped = col.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
      filled = filled.replace(new RegExp(`\\{\\{\\s*${escaped}\\s*\\}\\}`, 'gi'), String(val));
      filled = filled.replace(new RegExp(`\\[\\s*${escaped}\\s*\\]`, 'gi'), String(val));
    }
  }

  // Fill standard date variable
  filled = filled.replace(/\{\{\s*(tanggal|date)\s*\}\}/gi, formatIndonesianDate());

  const paragraphs = filled
    .split(/\r?\n+/)
    .map((p) => p.trim())
    .filter(Boolean);

  return {
    id: `doc-filled-${Date.now()}`,
    kind: 'filled-template',
    title: `Dokumen Terisi — ${templateName.replace(/\.docx$/i, '')}`,
    docNumber: generateDocumentNumber('DOC'),
    dateText: formatIndonesianDate(),
    companyName: 'PT. YUNA ASIA',
    companyAddress: 'Warehouse & Distribution Operations · Jakarta, Indonesia',
    sections: [
      {
        paragraphs: paragraphs.length > 0 ? paragraphs : ['Dokumen template berhasil diproses.'],
      },
    ],
    table:
      attachedDataset && attachedDataset.rows.length > 0
        ? {
            columns: attachedDataset.columns.slice(0, 8),
            rows: attachedDataset.rows.slice(0, 100),
            hasTotalRow: attachedDataset.hasTotalRow,
          }
        : undefined,
    createdAt: new Date().toISOString(),
  };
}

/**
 * Updates an existing Word document in-place (e.g. adding/refreshing a Grand Total table & highlights)
 */
export function updateExistingWordDocumentWithTotals(
  existingDoc: AiWordDocument,
  datasetWithTotal: AiDataset
): AiWordDocument {
  const highlights = computeDatasetHighlights(datasetWithTotal);
  const displayCols = datasetWithTotal.columns.slice(0, 10);
  const displayRows = datasetWithTotal.rows.slice(0, 200).map((r) => {
    const out: Record<string, string | number> = {};
    for (const c of displayCols) out[c] = r[c] ?? '';
    return out;
  });

  const hasTotalNote = existingDoc.sections.some((s) =>
    s.paragraphs.some((p) => /total keseluruhan/i.test(p))
  );

  const nextSections = hasTotalNote
    ? existingDoc.sections
    : [
        ...existingDoc.sections,
        {
          heading: 'Ringkasan Total Keseluruhan',
          paragraphs: [
            'Tabel lampiran pada dokumen ini telah diperbarui dengan baris TOTAL keseluruhan berdasarkan perhitungan terbaru.',
          ],
          bullets: highlights.map((h) => `${h.label}: ${h.value}`),
        },
      ];

  return {
    ...existingDoc,
    id: `doc-updated-${Date.now()}`,
    summaryHighlights: highlights,
    sections: nextSections,
    table: {
      columns: displayCols,
      rows: displayRows,
      hasTotalRow: true,
    },
    createdAt: new Date().toISOString(),
  };
}

