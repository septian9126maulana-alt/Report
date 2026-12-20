import {
  extractExcludedColumns,
  interpretCommandLocally,
  type InterpretContext,
} from './aiInterpreter';
import {
  describeDateFormatStyle,
  detectDateFormatStyleIntent,
  extractDateFiltersFromPrompt,
} from './dateParser';
import { executeCommandPlan, type ExecutionContext } from './taskPlanner';
import { resolveSourceDataset } from './templateRegistry';
import type {
  AiCommandPlan,
  AiDataset,
  AiExecutionResult,
  AiInstructionPreview,
  AiPlanStep,
  AiPreviewOutputStructure,
  AiPreviewSourceItem,
} from './types';

/**
 * Classifies a user's message while an instruction preview is pending approval:
 * - 'approve': "Setuju, proses.", "Setuju", "OK", "Jalankan", "Lanjut"
 * - 'cancel': "Batalkan", "Batal", "Cancel", "Tidak jadi"
 * - 'revise': Any correction, column exclusion, sort, total, format change, or additional rule
 */
export function detectPendingPreviewIntent(input: string): 'approve' | 'cancel' | 'revise' {
  const clean = input.trim().toLowerCase().replace(/[.,!?]+$/g, '').trim();
  if (!clean) return 'revise';

  if (
    /^(setuju|setujui|setuju\s*,?\s*(?:dan\s+)?(?:proses|jalankan|lanjut|lanjutkan|eksekusi)|setujui\s+dan\s+proses|proses|proses\s+sekarang|jalankan|jalankan\s+sekarang|eksekusi|ok|oke|okay|okey|siap|lanjut|lanjutkan|ya|iya|ya\s*,?\s*(?:proses|setuju|lanjut|jalankan)|gas|approve|proceed|confirm|run)$/i.test(
      clean
    )
  ) {
    return 'approve';
  }

  if (
    /^(batal|batalkan|batalkan\s+(?:pekerjaan|proses|ini|perintah)|cancel|tidak\s+jadi|ga\s+jadi|gak\s+jadi|enggak\s+jadi|stop|henti|hentikan)$/i.test(
      clean
    )
  ) {
    return 'cancel';
  }

  return 'revise';
}

/**
 * Requirement #6:
 * Simple read-only / inspection / save / direct-download-only commands do NOT alter data
 * and may execute directly without blocking behind a preview step.
 * Any data transformation, table build, merge, pivot, comparison, formula, or Word/PDF report
 * MUST show a real executable preview first.
 */
export function shouldRequirePreview(plan: AiCommandPlan): boolean {
  if (!plan.steps || plan.steps.length === 0) return false;
  if (plan.clarification) return false;

  const nonMutatingActions = new Set([
    'select_source',
    'inspect_templates',
    'verify_result',
    'formula_compatibility_test',
    'save_format',
    'save_template',
    'export_file',
  ]);

  const hasDataOrDocTransform = plan.steps.some((s) => !nonMutatingActions.has(s.action));
  return hasDataOrDocTransform;
}

function collectPreviewSources(
  plan: AiCommandPlan,
  ctx: ExecutionContext
): AiPreviewSourceItem[] {
  const seen = new Set<string>();
  const items: AiPreviewSourceItem[] = [];

  const addRef = (ref: string) => {
    if (seen.has(ref)) return;
    seen.add(ref);
    if (ref === '__ACTIVE__' && ctx.activeDataset) {
      items.push({
        id: '__ACTIVE__',
        name: `Hasil Aktif: ${ctx.activeDataset.name}`,
        kind: 'active',
        rowCount: ctx.activeDataset.rows.length,
        columnCount: ctx.activeDataset.columns.length,
      });
      return;
    }
    const uploaded = ctx.uploadedFiles.find((f) => f.id === ref || f.name === ref);
    if (uploaded) {
      items.push({
        id: uploaded.id,
        name: uploaded.name,
        kind: 'uploaded',
        rowCount: uploaded.dataset?.rows.length ?? 0,
        columnCount: uploaded.dataset?.columns.length ?? 0,
      });
      return;
    }
    const ds = resolveSourceDataset(ref, ctx.catalog, ctx.uploadedFiles, ctx.activeDataset);
    if (ds) {
      const desc = ctx.catalog.descriptors.find((d) => d.id === ds.id);
      items.push({
        id: ds.id,
        name: desc ? `Template ${desc.index} · ${desc.name}` : ds.name,
        kind: 'template',
        rowCount: ds.rows.length,
        columnCount: ds.columns.length,
      });
    }
  };

  for (const step of plan.steps) {
    if (step.sources) {
      for (const s of step.sources) addRef(s);
    }
    if (step.exampleFileId) {
      addRef(step.exampleFileId);
    }
  }

  if (items.length === 0 && ctx.activeDataset) {
    addRef('__ACTIVE__');
  }

  return items;
}

function describeFormulasAndMethods(plan: AiCommandPlan, dryRun?: AiExecutionResult): string[] {
  const methods: string[] = [];
  const pushUnique = (txt: string) => {
    if (!methods.includes(txt)) methods.push(txt);
  };

  for (const step of plan.steps) {
    switch (step.action) {
      case 'merge_append':
        pushUnique('Penggabungan baris (Append) dengan penyelarasan nama kolom semantik otomatis');
        break;
      case 'combine_sheets':
        pushUnique(
          'Penyatuan ke dalam 1 workbook Excel (.xlsx) dengan setiap sumber menempati worksheet (sheet) terpisah dan mempertahankan seluruh kolom aslinya'
        );
        break;
      case 'join_lookup':
        pushUnique(`Pencocokan tabel (${step.lookupMode ?? 'XLOOKUP'}) berdasarkan kunci ${step.keyColumn || 'otomatis'}`);
        break;
      case 'group_sum':
        pushUnique(
          `Agregasi ${step.aggregation ?? 'SUM'} berdasarkan ${step.groupBy?.join(', ') || 'kolom kategori utama'}`
        );
        break;
      case 'build_custom_table':
        pushUnique(
          step.requestedColumns?.some((c) => /persen|kontribusi|%/i.test(c))
            ? 'Penyusunan tabel kolom presisi + rumus Excel aktif =IFERROR(nilai/SUM(...),0)'
            : 'Penyusunan tabel kolom presisi sesuai urutan instruksi'
        );
        break;
      case 'add_percentage_column':
        pushUnique('Rumus Excel aktif =IFERROR(nilai/SUM(...),0) dengan format persentase (0.0%)');
        break;
      case 'pivot_table':
        pushUnique(
          `Pivot Table (${step.pivotAgg ?? 'SUM'}) + rumus =SUM() Grand Total & sheet Data Sumber`
        );
        break;
      case 'compare_diff':
        pushUnique('Perbandingan kunci & perhitungan selisih numerik (Sumber 1 − Sumber 2)');
        break;
      case 'apply_formula_column':
        pushUnique(`Rumus Excel per baris: ${step.formulaTemplate || 'rumus kustom'}`);
        break;
      case 'workdays_calc':
        pushUnique('Rumus Excel =NETWORKDAYS(tanggal_mulai, tanggal_selesai)');
        break;
      case 'find_extreme':
        pushUnique(`Pemeringkatan nilai ${step.extremeMode === 'min' ? 'terendah' : 'tertinggi'} (=RANK)`);
        break;
      case 'conditional_column':
        pushUnique('Rumus logika bersyarat =IF / =IFS');
        break;
      case 'add_total_row':
        pushUnique('Baris Grand Total di bagian bawah dengan rumus =SUM(...)');
        break;
      case 'format_dates':
        pushUnique(
          `Konversi tanggal DD.MM.YY (tanggal kiri · bulan tengah · tahun kanan) → ${describeDateFormatStyle(step.dateFormatStyle ?? 'long_id')}`
        );
        break;
      case 'filter_rows':
        if (step.filters?.some((f) => /tanggal|date|tgl|bulan|tahun/i.test(f.column))) {
          pushUnique(
            `Filter tanggal pintar DD.MM.YY (tanggal kiri · bulan tengah · tahun kanan): ${step.filters
              .map((f) => `${f.column} ${f.operator} ${f.value}`)
              .join(', ')}`
          );
        }
        break;
      case 'sort_rows':
        pushUnique(
          `Pengurutan ${step.sortBy ? `kolom ${step.sortBy} ` : ''}(${
            step.sortDirection === 'asc' ? 'terkecil ke terbesar / A–Z' : 'terbesar ke terkecil'
          })`
        );
        break;
      case 'apply_example_format':
        pushUnique('Replikasi struktur kolom, header, warna, font, lebar kolom & format angka file contoh');
        break;
      case 'excel_to_word':
      case 'generate_report':
        pushUnique('Konversi tabel ke dokumen Word terstruktur (kop, ringkasan, tabel & kesimpulan)');
        break;
      case 'generate_letter':
        pushUnique('Penyusunan surat resmi PT. YUNA ASIA siap unduh (.docx / .pdf)');
        break;
      case 'generate_chart':
        pushUnique(`Visualisasi grafik ${(step.chartType ?? 'bar').toUpperCase()}`);
        break;
      default:
        break;
    }
  }

  const liveFormulaCount = dryRun?.dataset?.formulaAudit?.totalFormulas ?? 0;
  if (liveFormulaCount > 0) {
    pushUnique(`${liveFormulaCount} sel rumus Excel aktif siap dievaluasi & diekspor ke .xlsx`);
  }

  if (methods.length === 0) {
    pushUnique('Pemrosesan data langsung tanpa asumsi tambahan');
  }

  return methods;
}

function describeOutputFormat(plan: AiCommandPlan, dryRun?: AiExecutionResult): string {
  const spec = plan.outputSpec;
  const exportStep = plan.steps.find((s) => s.action === 'export_file');
  const reqFmt = exportStep?.exportFormat ?? spec?.requestedFileFormat;
  const hasWord =
    Boolean(dryRun?.wordDocument) ||
    plan.steps.some(
      (s) =>
        s.action === 'excel_to_word' ||
        s.action === 'generate_report' ||
        s.action === 'generate_letter' ||
        s.action === 'fill_word_template' ||
        s.action === 'update_word_doc'
    );
  const hasExcel = Boolean(dryRun?.dataset) && spec?.outputType !== 'official_letter';

  const sheetCount = dryRun?.dataset
    ? 1 + (dryRun.dataset.extraSheets?.length ?? 0)
    : 1;
  if (spec?.outputType === 'multi_sheet_excel') {
    return reqFmt === 'xls'
      ? `1 File Excel 97–2003 (.xls) · ${sheetCount} Sheet Terpisah`
      : `1 File Microsoft Excel (.xlsx) · ${sheetCount} Sheet Terpisah`;
  }
  if (reqFmt === 'pdf') return 'Dokumen PDF (.pdf)';
  if (reqFmt === 'xls') return 'Excel 97–2003 (.xls)';
  if (reqFmt === 'docx' || spec?.outputType === 'word_document' || spec?.outputType === 'official_letter') {
    return 'Dokumen Microsoft Word (.docx) & PDF (.pdf)';
  }
  if (spec?.outputType === 'word_report') {
    return hasExcel
      ? 'Laporan Microsoft Word (.docx / .pdf) & Tabel Excel (.xlsx)'
      : 'Laporan Microsoft Word (.docx) & PDF (.pdf)';
  }
  if (hasWord && hasExcel) return 'Laporan Word (.docx / .pdf) & File Excel (.xlsx)';
  if (hasWord) return 'Dokumen Microsoft Word (.docx)';
  return 'File Microsoft Excel (.xlsx)';
}

function collectSpecialRules(
  plan: AiCommandPlan,
  revisionHistory: string[]
): string[] {
  const rules: string[] = [];
  const spec = plan.outputSpec;

  if (spec?.strictColumnMode && spec.requestedColumns?.length) {
    rules.push(
      `Hanya menampilkan tepat ${spec.requestedColumns.length} kolom sesuai urutan perintah (${spec.requestedColumns.join(', ')})`
    );
  }
  const excludedCols = plan.steps
    .filter((s) => s.action === 'exclude_columns')
    .flatMap((s) => s.excludedColumns ?? []);
  if (excludedCols.length > 0) {
    rules.push(`Tidak memasukkan kolom: ${excludedCols.join(', ')}`);
  }
  if (plan.steps.some((s) => s.action === 'exclude_inactive')) {
    rules.push('Mengeluarkan barang berstatus tidak aktif / nonaktif');
  }
  const splitStep = plan.steps.find((s) => s.action === 'split_rows');
  if (splitStep) {
    rules.push(`Memisahkan data tambahan ke tabel "${splitStep.splitSecondaryLabel || 'Data Terpisah'}"`);
  }
  if (plan.steps.some((s) => s.action === 'compare_diff' && s.onlyDifferences)) {
    rules.push('Hanya menampilkan baris yang memiliki perbedaan / selisih');
  }
  if (spec?.outputType === 'multi_sheet_excel') {
    rules.push('Setiap sumber/template ditempatkan pada sheet terpisah dalam 1 file Excel (tanpa menggabungkan baris)');
  }
  if (spec && !spec.includeChart) {
    rules.push('Tanpa grafik tambahan (tidak diminta)');
  }
  if (
    spec &&
    !spec.includeTotalRow &&
    spec.outputType !== 'pivot_table' &&
    spec.outputType !== 'recap' &&
    spec.outputType !== 'multi_sheet_excel'
  ) {
    rules.push('Tanpa baris TOTAL tambahan (tidak diminta)');
  }
  if (spec?.includeConclusion) {
    rules.push('Menyertakan bagian Kesimpulan berbasis data aktual');
  }
  for (const rev of revisionHistory) {
    rules.push(`Koreksi pengguna: "${rev}"`);
  }
  return rules;
}

/**
 * Compiles a REAL, executable AiInstructionPreview directly from `plan` using a pure
 * non-mutating dry-run inspection so the previewed columns, document sections, formulas,
 * and warnings match the actual execution 100%.
 */
export function buildInstructionPreview(params: {
  plan: AiCommandPlan;
  originalPrompt: string;
  selectedTemplateIds: string[];
  execCtx: ExecutionContext;
  revision?: number;
  revisionHistory?: string[];
}): AiInstructionPreview {
  const { plan, originalPrompt, selectedTemplateIds, execCtx } = params;
  const revision = params.revision ?? 1;
  const revisionHistory = params.revisionHistory ?? [];

  // Pure dry-run on working copies (never mutates sources, never writes memory, never downloads)
  const dryRun = executeCommandPlan(plan, execCtx);

  const sources = collectPreviewSources(plan, execCtx);
  const spec = plan.outputSpec;
  const exampleFile = spec?.exampleFileId
    ? execCtx.uploadedFiles.find((f) => f.id === spec.exampleFileId)
    : undefined;

  const excludedCols = plan.steps
    .filter((s) => s.action === 'exclude_columns')
    .flatMap((s) => s.excludedColumns ?? []);

  let structureKind: AiPreviewOutputStructure['kind'] = 'table';
  if (spec?.outputType === 'example_format') structureKind = 'example_excel';
  else if (spec?.outputType === 'multi_sheet_excel') structureKind = 'multi_sheet';
  else if (
    spec?.outputType === 'word_document' ||
    spec?.outputType === 'word_report' ||
    spec?.outputType === 'official_letter'
  ) {
    structureKind = 'word';
  } else if (spec?.outputType === 'pivot_table') structureKind = 'pivot';
  else if (spec?.outputType === 'comparison') structureKind = 'comparison';
  else if (spec?.outputType === 'chart') structureKind = 'chart';

  const exampleHighlights: string[] = [];
  if (exampleFile?.excelStyleTemplate) {
    const tpl = exampleFile.excelStyleTemplate;
    if (tpl.titleRows && tpl.titleRows.length > 0) exampleHighlights.push('Judul & sel gabungan');
    if (tpl.headerStyle?.fillColor) exampleHighlights.push('Warna & gaya header');
    if (tpl.headerStyle?.fontName) exampleHighlights.push(`Font ${tpl.headerStyle.fontName}`);
    if (tpl.columnWidths && Object.keys(tpl.columnWidths).length > 0) exampleHighlights.push('Lebar kolom contoh');
    if (tpl.columnNumFmts && Object.keys(tpl.columnNumFmts).length > 0) exampleHighlights.push('Format angka/tanggal');
  }

  const allDryRunSheets = dryRun.dataset
    ? [dryRun.dataset, ...(dryRun.dataset.extraSheets ?? [])]
    : [];
  const multiSheetsMeta =
    structureKind === 'multi_sheet' && allDryRunSheets.length > 0
      ? allDryRunSheets.map((sh) => ({
          name: sh.primarySheetName || sh.name,
          rowCount: sh.rows.length,
          columnCount: sh.columns.length,
          columns: sh.columns,
        }))
      : undefined;

  const outputStructure: AiPreviewOutputStructure = {
    kind: structureKind,
    title:
      dryRun.wordDocument?.title ||
      dryRun.dataset?.name ||
      plan.intentSummary,
    columns:
      structureKind === 'multi_sheet'
        ? undefined
        : (dryRun.dataset?.columns ?? dryRun.wordDocument?.table?.columns),
    excludedColumns: excludedCols.length > 0 ? excludedCols : undefined,
    estimatedRows:
      structureKind === 'multi_sheet'
        ? allDryRunSheets.reduce((acc, s) => acc + s.rows.length, 0)
        : (dryRun.dataset?.rows.length ?? dryRun.wordDocument?.table?.rows.length),
    hasTotalRow: Boolean(dryRun.dataset?.hasTotalRow ?? dryRun.wordDocument?.table?.hasTotalRow),
    sheets: multiSheetsMeta,
    wordSections: dryRun.wordDocument?.sections
      .map((s) => s.heading)
      .filter((h): h is string => Boolean(h)),
    exampleFileName: exampleFile?.name,
    exampleHighlights: exampleHighlights.length > 0 ? exampleHighlights : undefined,
  };

  const warnings: string[] = [];
  if (dryRun.status === 'error') {
    warnings.push(dryRun.summary);
  } else {
    for (const log of dryRun.stepLogs) {
      if (log.status === 'error' || log.status === 'warning') {
        warnings.push(log.detail);
      }
    }
    if (dryRun.selfCheck) {
      for (const chk of dryRun.selfCheck.checks) {
        if (chk.status === 'warning') warnings.push(chk.detail);
      }
    }
  }

  const processingSteps = plan.steps
    .filter((s) => s.action !== 'export_file')
    .map((s) => s.label);
  if (processingSteps.length === 0) {
    processingSteps.push(plan.intentSummary);
  }

  return {
    id: `prev-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
    revision,
    status: 'pending',
    originalPrompt,
    revisionHistory,
    plan,
    selectedTemplateIds,
    objective: plan.intentSummary,
    sources,
    processingSteps,
    outputStructure,
    formulasAndMethods: describeFormulasAndMethods(plan, dryRun),
    outputFormat: describeOutputFormat(plan, dryRun),
    specialRules: collectSpecialRules(plan, revisionHistory),
    warnings: warnings.length > 0 ? Array.from(new Set(warnings)).slice(0, 4) : undefined,
    createdAt: new Date().toISOString(),
  };
}

/**
 * Interactively revises a pending AiInstructionPreview when the user sends a correction
 * BEFORE approving (e.g., "Jangan masukkan kolom nama supplier.", "Tambahkan persentase",
 * "Urutkan dari Qty terbesar", "Tambahkan total di bawah", "Ubah jadi laporan Word").
 */
export function reviseInstructionPreview(params: {
  currentPreview: AiInstructionPreview;
  correctionPrompt: string;
  interpretCtx: Omit<InterpretContext, 'prompt' | 'selectedTemplateIds'>;
  execCtx: ExecutionContext;
}): AiInstructionPreview {
  const { currentPreview, correctionPrompt, interpretCtx, execCtx } = params;
  const trimmed = correctionPrompt.trim();
  const lower = trimmed.toLowerCase();

  let nextSteps: AiPlanStep[] = currentPreview.plan.steps.map((s) => ({ ...s }));
  let nextSpec = currentPreview.plan.outputSpec
    ? { ...currentPreview.plan.outputSpec }
    : undefined;
  let patchedIncrementally = false;

  // 1. Column exclusion correction: "Jangan masukkan kolom nama supplier" / "Hapus kolom Status"
  const excludedCols = extractExcludedColumns(trimmed);
  if (excludedCols.length > 0) {
    patchedIncrementally = true;
    const existingExcl = nextSteps.find((s) => s.action === 'exclude_columns');
    if (existingExcl) {
      const merged = Array.from(new Set([...(existingExcl.excludedColumns ?? []), ...excludedCols]));
      existingExcl.excludedColumns = merged;
      existingExcl.label = `Mengecualikan kolom ${merged.join(', ')}`;
    } else {
      // Insert before word/export steps so Word & Excel both exclude the column!
      const insertIdx = nextSteps.findIndex(
        (s) =>
          s.action === 'excel_to_word' ||
          s.action === 'generate_report' ||
          s.action === 'export_file'
      );
      const step: AiPlanStep = {
        action: 'exclude_columns',
        label: `Mengecualikan kolom ${excludedCols.join(', ')}`,
        excludedColumns: excludedCols,
      };
      if (insertIdx >= 0) nextSteps.splice(insertIdx, 0, step);
      else nextSteps.push(step);
    }

    // If strictColumnMode was active, also strip excluded column(s) from requestedColumns
    if (nextSpec?.requestedColumns) {
      const norm = (s: string) => s.toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim();
      nextSpec.requestedColumns = nextSpec.requestedColumns.filter(
        (rc) => !excludedCols.some((ec) => norm(rc).includes(norm(ec)) || norm(ec).includes(norm(rc)))
      );
      for (const st of nextSteps) {
        if (st.requestedColumns) {
          st.requestedColumns = [...nextSpec.requestedColumns];
        }
      }
    }
  }

  // 2. Add percentage column correction: "Tambahkan persentase"
  if (/\b(tambahkan|tambah|sertakan|hitung)\s+(?:kolom\s+)?(persentase|persen|kontribusi)/i.test(lower)) {
    patchedIncrementally = true;
    const pctCol = /kontribusi/i.test(lower) ? 'Kontribusi (%)' : 'Persentase';
    const pivotStep = nextSteps.find((s) => s.action === 'pivot_table');
    if (pivotStep) {
      pivotStep.includePercentage = true;
    } else if (!nextSteps.some((s) => s.action === 'add_percentage_column')) {
      const insertIdx = nextSteps.findIndex(
        (s) =>
          s.action === 'add_total_row' ||
          s.action === 'excel_to_word' ||
          s.action === 'generate_report' ||
          s.action === 'export_file'
      );
      const step: AiPlanStep = {
        action: 'add_percentage_column',
        label: `Menambahkan kolom "${pctCol}"`,
        outputColumn: pctCol,
      };
      if (insertIdx >= 0) nextSteps.splice(insertIdx, 0, step);
      else nextSteps.push(step);
    }
    if (nextSpec) {
      nextSpec.includePercentage = true;
      if (nextSpec.strictColumnMode && nextSpec.requestedColumns && !nextSpec.requestedColumns.includes(pctCol)) {
        nextSpec.requestedColumns = [...nextSpec.requestedColumns, pctCol];
      }
    }
  }

  // 3. Add / remove total row correction
  if (/\b(tambahkan|tambah|sertakan)\s+(?:baris\s+)?(?:grand\s+)?total\b/i.test(lower)) {
    patchedIncrementally = true;
    if (!nextSteps.some((s) => s.action === 'add_total_row')) {
      const insertIdx = nextSteps.findIndex(
        (s) =>
          s.action === 'excel_to_word' ||
          s.action === 'generate_report' ||
          s.action === 'export_file'
      );
      const step: AiPlanStep = {
        action: 'add_total_row',
        label: 'Menambahkan baris Grand Total di bagian bawah',
      };
      if (insertIdx >= 0) nextSteps.splice(insertIdx, 0, step);
      else nextSteps.push(step);
    }
    if (nextSpec) nextSpec.includeTotalRow = true;
  } else if (/\b(tanpa|jangan|hapus|hilangkan)\s+(?:baris\s+)?(?:grand\s+)?total\b/i.test(lower)) {
    patchedIncrementally = true;
    nextSteps = nextSteps.filter((s) => s.action !== 'add_total_row');
    for (const s of nextSteps) {
      if (s.action === 'build_custom_table') s.includeTotalRow = false;
    }
    if (nextSpec) nextSpec.includeTotalRow = false;
  }

  // 4. Sort correction: "Urutkan dari terbesar" / "Urutkan A-Z"
  if (/\b(urutkan|sort|sorting)\b/i.test(lower)) {
    patchedIncrementally = true;
    const isAsc = /\b(terkecil|naik|asc|a\s*-\s*z|abjad)\b/i.test(lower);
    const sortMatch = trimmed.match(
      /\b(?:urutkan|sort|sorting)\s+(?:berdasarkan|by|kolom|dari)?\s*([a-zA-Z0-9\s/_-]{2,32}?)(?=\s*(?:dari|terbesar|terkecil|naik|turun|asc|desc|[.,]|$))/i
    );
    const sortBy = sortMatch?.[1]?.replace(/\b(dari|yang|paling|nilai|data)\b/gi, '').trim() || undefined;
    const existingSort = nextSteps.find((s) => s.action === 'sort_rows');
    const dir: 'asc' | 'desc' = isAsc ? 'asc' : 'desc';
    if (existingSort) {
      existingSort.sortDirection = dir;
      if (sortBy && sortBy.length >= 2) existingSort.sortBy = sortBy;
      existingSort.label = `Mengurutkan data ${existingSort.sortBy ? `berdasarkan ${existingSort.sortBy} ` : ''}(${
        dir === 'asc' ? 'terkecil ke terbesar / A-Z' : 'terbesar ke terkecil'
      })`;
    } else {
      const insertIdx = nextSteps.findIndex(
        (s) =>
          s.action === 'add_total_row' ||
          s.action === 'excel_to_word' ||
          s.action === 'generate_report' ||
          s.action === 'export_file'
      );
      const step: AiPlanStep = {
        action: 'sort_rows',
        label: `Mengurutkan data ${sortBy ? `berdasarkan ${sortBy} ` : ''}(${
          dir === 'asc' ? 'terkecil ke terbesar / A-Z' : 'terbesar ke terkecil'
        })`,
        sortBy: sortBy && sortBy.length >= 2 ? sortBy : undefined,
        sortDirection: dir,
      };
      if (insertIdx >= 0) nextSteps.splice(insertIdx, 0, step);
      else nextSteps.push(step);
    }
  }

  // 5. Add Word report / change output format correction
  if (/\b(ubah|jadikan|buat|ganti).*\b(word|docx|laporan\s+word)\b/i.test(lower)) {
    patchedIncrementally = true;
    const wantsConc = /\b(kesimpulan|ringkasan|analisis)\b/i.test(lower);
    if (!nextSteps.some((s) => s.action === 'generate_report' || s.action === 'excel_to_word')) {
      nextSteps.push({
        action: wantsConc ? 'generate_report' : 'excel_to_word',
        label: wantsConc
          ? 'Menyusun laporan Word lengkap dengan tabel & kesimpulan'
          : 'Mengonversi hasil ke dokumen Word (.docx)',
        includeConclusion: wantsConc,
      });
    }
    if (nextSpec) {
      nextSpec.outputType = wantsConc ? 'word_report' : 'word_document';
      nextSpec.includeConclusion = wantsConc;
    }
  } else if (/\b(ubah|jadikan|ganti|format).*\bpdf\b/i.test(lower)) {
    patchedIncrementally = true;
    if (nextSpec) nextSpec.requestedFileFormat = 'pdf';
  }

  // 6. Add chart correction
  if (/\b(tambahkan|tambah|buatkan|sertakan)\s+(?:grafik|chart|diagram)\b/i.test(lower)) {
    patchedIncrementally = true;
    const chartType: 'bar' | 'line' | 'pie' = /\b(pie|lingkaran)\b/i.test(lower)
      ? 'pie'
      : /\b(garis|line|tren)\b/i.test(lower)
        ? 'line'
        : 'bar';
    const pivotStep = nextSteps.find((s) => s.action === 'pivot_table');
    if (pivotStep) {
      pivotStep.includeChart = true;
    } else if (!nextSteps.some((s) => s.action === 'generate_chart')) {
      nextSteps.push({
        action: 'generate_chart',
        label: `Membuat visualisasi grafik (${chartType.toUpperCase()})`,
        chartType,
      });
    }
    if (nextSpec) nextSpec.includeChart = true;
  }

  // 7. Convert dates to Indonesian words ("Ubah tanggal menjadi tulisan huruf")
  const revDateStyle = detectDateFormatStyleIntent(trimmed);
  if (revDateStyle) {
    patchedIncrementally = true;
    const existingFmt = nextSteps.find((s) => s.action === 'format_dates');
    if (existingFmt) {
      existingFmt.dateFormatStyle = revDateStyle;
      existingFmt.label = `Mengubah format tanggal (DD.MM.YY) menjadi ${describeDateFormatStyle(revDateStyle)}`;
    } else {
      const insertIdx = nextSteps.findIndex(
        (s) =>
          s.action === 'excel_to_word' ||
          s.action === 'generate_report' ||
          s.action === 'export_file'
      );
      const step: AiPlanStep = {
        action: 'format_dates',
        label: `Mengubah format tanggal (DD.MM.YY) menjadi ${describeDateFormatStyle(revDateStyle)}`,
        dateFormatStyle: revDateStyle,
      };
      if (insertIdx >= 0) nextSteps.splice(insertIdx, 0, step);
      else nextSteps.push(step);
    }
  }

  // 8. Date filter revision ("Filter bulan April 2019 saja", "Hanya tanggal 10 April 2019")
  const revDateFilters = extractDateFiltersFromPrompt(trimmed);
  if (revDateFilters.length > 0 && !revDateStyle) {
    patchedIncrementally = true;
    const existingFilter = nextSteps.find((s) => s.action === 'filter_rows');
    if (existingFilter) {
      existingFilter.filters = [...(existingFilter.filters ?? []), ...revDateFilters];
      existingFilter.label = `Menyaring data (${existingFilter.filters.map((f) => `${f.column} ${f.operator} ${f.value}`).join(', ')})`;
    } else {
      const insertIdx = nextSteps.findIndex(
        (s) =>
          s.action === 'group_sum' ||
          s.action === 'build_custom_table' ||
          s.action === 'pivot_table' ||
          s.action === 'sort_rows' ||
          s.action === 'add_total_row' ||
          s.action === 'format_dates' ||
          s.action === 'excel_to_word' ||
          s.action === 'generate_report' ||
          s.action === 'export_file'
      );
      const step: AiPlanStep = {
        action: 'filter_rows',
        label: `Menyaring data berdasarkan tanggal (${revDateFilters.map((f) => f.value).join(' – ')})`,
        filters: revDateFilters,
      };
      if (insertIdx >= 0) nextSteps.splice(insertIdx, 0, step);
      else nextSteps.push(step);
    }
  }

  let nextPlan: AiCommandPlan;
  if (patchedIncrementally) {
    nextPlan = {
      ...currentPreview.plan,
      intentSummary: nextSteps.map((s) => s.label).join(' → '),
      steps: nextSteps,
      outputSpec: nextSpec
        ? {
            ...nextSpec,
            originalPrompt: `${currentPreview.originalPrompt}. ${trimmed}`,
          }
        : undefined,
    };
  } else {
    // Full re-interpretation combining original prompt + new correction
    const combinedPrompt = `${currentPreview.originalPrompt}. ${trimmed}`;
    nextPlan = interpretCommandLocally({
      ...interpretCtx,
      prompt: combinedPrompt,
      selectedTemplateIds: currentPreview.selectedTemplateIds,
    });
  }

  return buildInstructionPreview({
    plan: nextPlan,
    originalPrompt: currentPreview.originalPrompt,
    selectedTemplateIds: currentPreview.selectedTemplateIds,
    execCtx,
    revision: currentPreview.revision + 1,
    revisionHistory: [...currentPreview.revisionHistory, trimmed],
  });
}

/**
 * Compares the actual execution result against the approved preview so any unexpected
 * deviation or error is transparently reported to the user (Requirement #6).
 */
export function compareExecutionWithPreview(
  preview: AiInstructionPreview,
  result: AiExecutionResult
): string | undefined {
  const notices: string[] = [];

  if (result.status === 'error') {
    notices.push(`Eksekusi mengalami kendala: ${result.summary}`);
  } else if (result.status === 'partial') {
    const failedSteps = result.stepLogs.filter((l) => l.status === 'error');
    if (failedSteps.length > 0) {
      notices.push(
        `Sebagian langkah mengalami kendala (${failedSteps.map((f) => f.detail).join('; ')}).`
      );
    }
  }

  const expectedCols = preview.outputStructure.columns;
  const actualCols = result.dataset?.columns ?? result.wordDocument?.table?.columns;
  if (expectedCols && expectedCols.length > 0 && actualCols && actualCols.length > 0) {
    const matches =
      expectedCols.length === actualCols.length &&
      expectedCols.every((c, i) => c.toLowerCase() === actualCols[i].toLowerCase());
    if (!matches) {
      notices.push(
        `Struktur kolom aktual (${actualCols.join(', ')}) berbeda dari preview (${expectedCols.join(', ')}).`
      );
    }
  }

  if (preview.outputStructure.kind === 'word' && !result.wordDocument) {
    notices.push('Dokumen Word yang direncanakan pada preview belum terbentuk sepenuhnya.');
  }

  return notices.length > 0 ? notices.join(' ') : undefined;
}

/**
 * Helper to verify that a preview's planned dataset columns match a given dataset.
 */
export function doesDatasetMatchPreview(
  preview: AiInstructionPreview,
  dataset?: AiDataset
): boolean {
  if (!preview.outputStructure.columns || !dataset) return true;
  if (preview.outputStructure.columns.length !== dataset.columns.length) return false;
  return preview.outputStructure.columns.every(
    (c, idx) => c.toLowerCase() === dataset.columns[idx].toLowerCase()
  );
}
