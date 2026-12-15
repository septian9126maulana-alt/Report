import {
  addTotalRow,
  applyConditionalColumn,
  buildMultiSheetWorkbook,
  buildRecapSummary,
  compareTables,
  deduplicateTable,
  detectNumericColumns,
  excludeInactiveRows,
  filterTable,
  formatDateColumns,
  groupAggregateTable,
  joinLookupTables,
  mergeAppendTables,
  resolveColumnName,
  sortTable,
  splitRowsByCondition,
  stripDerivedDatasetSuffix,
  toNumber,
} from './excelEngine';
import {
  addPercentageColumnInPlace,
  applyUploadedExampleFormat,
  buildCustomTableExact,
  excludeColumnsExact,
  projectExactColumns,
} from './exactOutputEngine';
import {
  createEmptyMemory,
  findSavedFormatByName,
  getPreferredLearnedPattern,
} from './memoryStore';
import { runSelfCheck } from './selfChecker';
import { resolveSourceDataset } from './templateRegistry';
import {
  convertDatasetToWordDocument,
  fillWordTemplateDocument,
  generateOfficialLetter,
  updateExistingWordDocumentWithTotals,
} from './wordEngine';
import {
  applyFlashFill,
  applyTextToColumns,
  buildChartSpec,
  buildPivotTable,
  calculateWorkingDaysColumn,
  configureExcelFeatures,
  findExtremeRows,
} from './advancedExcelOps';
import {
  applyFormulaColumn,
  auditAndRepairDatasetFormulas,
  runFormulaCompatibilitySuite,
} from './formulaEngine';
import type {
  AiCommandPlan,
  AiDataset,
  AiExecutionResult,
  AiPersistentMemory,
  AiPlanStep,
  AiStepLog,
  AiTemplateDescriptor,
  AiUploadedFile,
  AiWordDocument,
  ColumnMatchReportItem,
  FormulaCompatibilityReport,
} from './types';

export interface ExecutionContext {
  catalog: {
    descriptors: AiTemplateDescriptor[];
    datasetsById: Map<string, AiDataset>;
  };
  uploadedFiles: AiUploadedFile[];
  activeDataset?: AiDataset;
  activeDocument?: AiWordDocument;
  memory?: AiPersistentMemory;
}

function estimatePrimaryQtyTotal(datasets: AiDataset[]): number | undefined {
  let sum = 0;
  let foundAny = false;
  for (const ds of datasets) {
    const nums = detectNumericColumns(ds);
    const qtyCol =
      nums.find((c) => /itr qty|total .*qty|^qty$|quantity/i.test(c)) ??
      nums.find((c) => /qty|jumlah/i.test(c) && !/jumlah baris|count/i.test(c));
    if (!qtyCol) continue;
    foundAny = true;
    const firstCol = ds.columns[0];
    for (const r of ds.rows) {
      const k = String(r[firstCol] ?? '').trim().toUpperCase();
      if (k === 'TOTAL' || k === 'GRAND TOTAL') continue;
      sum += toNumber(r[qtyCol]);
    }
  }
  return foundAny ? Math.round(sum * 100) / 100 : undefined;
}

function buildSmartFollowUps(
  dataset?: AiDataset,
  wordDocument?: AiWordDocument,
  mismatchCount = 0
): string[] {
  if (wordDocument) {
    return [
      'Tambahkan tabel total keseluruhan',
      'Periksa kembali apakah hasil perhitungan sudah benar',
      'Download dalam format Word (.docx)',
      'Download dalam format PDF',
    ];
  }
  const suggestions: string[] = [];
  const hasStatusColumn = Boolean(
    dataset &&
      [dataset, ...(dataset.extraSheets ?? [])].some((sh) =>
        Boolean(resolveColumnName('Status', sh.columns))
      )
  );
  if (dataset?.extraSheets && dataset.extraSheets.length > 0) {
    if (hasStatusColumn) {
      suggestions.push('Status: Open saja');
    }
    suggestions.push('Download dalam format Excel (.xlsx)');
    suggestions.push('Download dalam format Excel (.xls)');
    suggestions.push('Ubah format tanggal menjadi tulisan huruf');
    suggestions.push('Periksa kembali apakah hasil sudah benar');
    return suggestions.slice(0, 5);
  }
  if (hasStatusColumn) {
    suggestions.push('Status: Open saja');
  }
  if (dataset && !dataset.hasTotalRow) {
    suggestions.push('Tambahkan total di bagian bawah');
  }
  if (dataset) {
    suggestions.push('Urutkan dari terbesar ke terkecil');
    if (mismatchCount > 0) {
      suggestions.push('Filter hanya Status Perbandingan = Nilai Berbeda');
    } else {
      suggestions.push('Periksa kembali apakah hasil perhitungan sudah benar');
    }
    suggestions.push('Ubah hasil ini menjadi laporan Word');
    suggestions.push('Simpan format ini sebagai format rekap bulanan');
  }
  return suggestions.slice(0, 5);
}

/**
 * Task Planner & Real Execution Engine:
 * - Executes multi-step plans on working copies (never mutating original sources)
 * - Supports semantic column matching, saved memory formats, split datasets, and in-place Word updates
 * - Preserves completed stages if a late step fails
 * - Automatically runs Self-Checking verification on every output
 */
export function executeCommandPlan(
  plan: AiCommandPlan,
  ctx: ExecutionContext
): AiExecutionResult {
  const memory = ctx.memory ?? createEmptyMemory();
  let currentDataset: AiDataset | undefined = ctx.activeDataset
    ? { ...ctx.activeDataset, rows: [...ctx.activeDataset.rows] }
    : undefined;
  let secondaryDataset: AiDataset | undefined = undefined;
  let currentDocument: AiWordDocument | undefined = ctx.activeDocument;
  let generatedNewDocument = false;

  let processedRowCount = 0;
  let inputTotalQty: number | undefined = undefined;
  let hadFilterOrDedup = false;
  let mismatchCount = 0;
  const mismatchDetails: string[] = [];
  let duplicateRemovedCount = 0;
  const columnMappings: ColumnMatchReportItem[] = [];

  let requestedExport: 'xlsx' | 'xls' | 'docx' | 'pdf' | undefined;
  let requestedSaveTemplateName: string | undefined;
  let requestedSaveFormatName: string | undefined;
  let compatibilityReport: FormulaCompatibilityReport | undefined;

  const stepLogs: AiStepLog[] = [];
  const executedSteps: AiPlanStep[] = [];

  const resolveList = (refs?: string[]): AiDataset[] => {
    if (!refs || refs.length === 0) return currentDataset ? [currentDataset] : [];
    const out: AiDataset[] = [];
    for (const r of refs) {
      const ds = resolveSourceDataset(r, ctx.catalog, ctx.uploadedFiles, currentDataset);
      if (ds) out.push(ds);
    }
    return out;
  };

  const resolveOriginDataset = (ds: AiDataset | undefined): AiDataset | undefined => {
    if (!ds || ds.sourceType !== 'computed-result') return undefined;
    if (ds.originSourceId) {
      const byId = resolveSourceDataset(ds.originSourceId, ctx.catalog, ctx.uploadedFiles);
      if (byId) return byId;
    }
    const baseName = stripDerivedDatasetSuffix(ds.name).toLowerCase();
    if (!baseName) return undefined;
    const matchedDesc = ctx.catalog.descriptors.find(
      (d) => d.name.toLowerCase() === baseName || d.shortName.toLowerCase() === baseName
    );
    if (matchedDesc) {
      return ctx.catalog.datasetsById.get(matchedDesc.id);
    }
    const matchedUpload = ctx.uploadedFiles.find(
      (f) => f.dataset && stripDerivedDatasetSuffix(f.dataset.name).toLowerCase() === baseName
    );
    return matchedUpload?.dataset;
  };

  /**
   * When a user switches to requesting columns that exist in the original source file
   * (e.g., after an earlier grouped/projected view collapsed those columns),
   * seamlessly fall back to the intact origin dataset instead of emitting empty columns.
   */
  const pickDatasetWithColumns = (ds: AiDataset, requestedHints: string[]): AiDataset => {
    const hints = requestedHints
      .map((h) => h.trim())
      .filter(
        (h) =>
          h.length > 0 &&
          !/^(persentase|persen|kontribusi|proporsi|share|pct|%|jumlah\s+baris|jumlah\s+data|count|bulan|tahun|month|year)$/i.test(
            h
          )
      );
    if (hints.length === 0) return ds;
    const stripAggPrefix = (h: string) =>
      h.replace(/^(?:total|jumlah|sum|rata-rata|rata\s*rata|avg|average|maksimum|maks|max|minimum|min)\s+/i, '').trim() || h;

    const missingInCurrent = hints.filter(
      (h) => !resolveColumnName(h, ds.columns) && !resolveColumnName(stripAggPrefix(h), ds.columns)
    );
    if (missingInCurrent.length === 0) return ds;

    const origin = resolveOriginDataset(ds);
    if (!origin || origin === ds) return ds;

    const resolvedInOrigin = missingInCurrent.filter(
      (h) => Boolean(resolveColumnName(h, origin.columns) || resolveColumnName(stripAggPrefix(h), origin.columns))
    );
    return resolvedInOrigin.length > 0 ? origin : ds;
  };

  // Expand apply_saved_format step inline before executing
  const expandedSteps: AiPlanStep[] = [];
  for (const step of plan.steps) {
    if (step.action === 'apply_saved_format') {
      const savedFmt = step.formatName
        ? findSavedFormatByName(memory, step.formatName)
        : null;
      const learned = !savedFmt ? getPreferredLearnedPattern(memory) : null;
      const templateSteps = savedFmt?.steps ?? learned?.steps;
      if (templateSteps && templateSteps.length > 0) {
        const formatSourceLabel = savedFmt
          ? `format tersimpan "${savedFmt.name}"`
          : `pola pekerjaan favorit "${learned!.label}"`;
        stepLogs.push({
          stepNumber: stepLogs.length + 1,
          action: 'apply_saved_format',
          label: `Memuat ${formatSourceLabel}`,
          detail: `Menerapkan ${templateSteps.length} langkah dari ${formatSourceLabel}.`,
          status: 'done',
        });
        templateSteps.forEach((ts, idx) => {
          expandedSteps.push(
            idx === 0 && step.sources && step.sources.length > 0
              ? { ...ts, sources: step.sources }
              : { ...ts }
          );
        });
      } else {
        expandedSteps.push(step);
      }
    } else {
      expandedSteps.push(step);
    }
  }

  let failedStepError: string | null = null;

  for (let i = 0; i < expandedSteps.length; i += 1) {
    const step = expandedSteps[i];
    const stepNumber = stepLogs.length + 1;
    const prevOriginSourceId = currentDataset?.originSourceId ?? currentDataset?.id;
    const prevAppliedFilterCols = currentDataset?.appliedFilterColumns;

    try {
      switch (step.action) {
        case 'apply_saved_format': {
          throw new Error(
            step.formatName
              ? `Format "${step.formatName}" belum ditemukan di Memori. Simpan terlebih dahulu dengan perintah "Simpan format ini sebagai ${step.formatName}".`
              : 'Belum ada pola pekerjaan atau format tersimpan di Memori.'
          );
        }

        case 'inspect_templates': {
          const rows = ctx.catalog.descriptors.map((d) => ({
            'No Template': `Template ${d.index}`,
            'Nama Template': d.name,
            Jenis: d.sourceType === 'app-template' ? 'Template Aplikasi' : 'Template Tersimpan',
            'Jumlah Baris': d.rowCount,
            'Jumlah Kolom': d.columns.length,
            'Contoh Kolom Utama': d.columns.slice(0, 6).join(', '),
          }));
          currentDataset = {
            id: `res-catalog-${Date.now()}`,
            name: 'Daftar Template Tersimpan',
            columns: [
              'No Template',
              'Nama Template',
              'Jenis',
              'Jumlah Baris',
              'Jumlah Kolom',
              'Contoh Kolom Utama',
            ],
            rows,
            numericColumns: ['Jumlah Baris', 'Jumlah Kolom'],
            sourceType: 'computed-result',
          };
          processedRowCount = rows.length;
          stepLogs.push({
            stepNumber,
            action: step.action,
            label: step.label,
            detail: `Ditemukan ${rows.length} template aktif yang siap diolah oleh Asisten AI.`,
            status: 'done',
          });
          break;
        }

        case 'select_source': {
          const sources = resolveList(step.sources);
          if (sources.length === 0) {
            throw new Error('Sumber template atau file yang diminta tidak ditemukan.');
          }
          currentDataset = {
            ...sources[0],
            rows: [...sources[0].rows],
            originSourceId: sources[0].originSourceId ?? sources[0].id,
          };
          processedRowCount = Math.max(processedRowCount, currentDataset.rows.length);
          if (inputTotalQty === undefined) {
            inputTotalQty = estimatePrimaryQtyTotal([currentDataset]);
          }
          stepLogs.push({
            stepNumber,
            action: step.action,
            label: step.label,
            detail: `Memuat "${currentDataset.name}" (${currentDataset.rows.length} baris, ${currentDataset.columns.length} kolom).`,
            status: 'done',
          });
          break;
        }

        case 'merge_append': {
          const sources = resolveList(step.sources);
          if (sources.length < 2) {
            throw new Error('Dibutuhkan minimal 2 template atau file untuk digabungkan.');
          }
          processedRowCount += sources.reduce((acc, s) => acc + s.rows.length, 0);
          inputTotalQty = estimatePrimaryQtyTotal(sources);
          const merged = mergeAppendTables(
            sources,
            Boolean(step.includeSourceColumn),
            memory.learnedColumnAliases
          );
          currentDataset = merged.dataset;
          columnMappings.push(...merged.columnMappings);
          if (merged.ambiguousNote) {
            mismatchDetails.push(merged.ambiguousNote);
          }
          stepLogs.push({
            stepNumber,
            action: step.action,
            label: step.label,
            detail: merged.detail,
            status: merged.ambiguousNote ? 'warning' : 'done',
          });
          break;
        }

        case 'combine_sheets': {
          const sources = resolveList(step.sources);
          if (sources.length === 0) {
            throw new Error(
              'Belum ada template yang dicentang atau file yang dipilih untuk dijadikan file multi-sheet.'
            );
          }
          const combined = buildMultiSheetWorkbook(sources);
          processedRowCount += combined.totalRowCount;
          currentDataset = combined.dataset;
          stepLogs.push({
            stepNumber,
            action: step.action,
            label: step.label,
            detail: combined.detail,
            status: 'done',
          });
          break;
        }

        case 'join_lookup': {
          const sources = resolveList(step.sources);
          if (sources.length < 2) {
            throw new Error('VLOOKUP / XLOOKUP membutuhkan 2 tabel (sumber utama dan referensi).');
          }
          processedRowCount += sources[0].rows.length + sources[1].rows.length;
          if (inputTotalQty === undefined) inputTotalQty = estimatePrimaryQtyTotal([sources[0]]);
          const joined = joinLookupTables(sources[0], sources[1], {
            keyColumn: step.keyColumn,
            rightKeyColumn: step.rightKeyColumn,
            lookupColumns: step.valueColumns,
            mode: step.lookupMode ?? 'XLOOKUP',
          });
          currentDataset = joined.dataset;
          mismatchCount += joined.unmatchedCount;
          mismatchDetails.push(...joined.unmatchedDetails);
          stepLogs.push({
            stepNumber,
            action: step.action,
            label: step.label,
            detail: joined.detail,
            status: joined.unmatchedCount > 0 ? 'warning' : 'done',
          });
          break;
        }

        case 'compare_diff': {
          const sources = resolveList(step.sources);
          if (sources.length < 2) {
            throw new Error('Perbandingan membutuhkan 2 template atau 2 file Excel.');
          }
          processedRowCount += sources[0].rows.length + sources[1].rows.length;
          const compared = compareTables(sources[0], sources[1], {
            keyColumn: step.keyColumn,
            onlyDifferences: Boolean(step.onlyDifferences),
          });
          currentDataset = compared.dataset;
          mismatchCount += compared.mismatchCount;
          mismatchDetails.push(...compared.mismatchDetails);
          stepLogs.push({
            stepNumber,
            action: step.action,
            label: step.label,
            detail: compared.detail,
            status: compared.mismatchCount > 0 ? 'warning' : 'done',
          });
          break;
        }

        case 'exclude_inactive': {
          if (!currentDataset) {
            const fallback = resolveList(step.sources);
            currentDataset = fallback[0];
          }
          if (!currentDataset) throw new Error('Tidak ada data tabel untuk menyaring barang tidak aktif.');
          processedRowCount = Math.max(processedRowCount, currentDataset.rows.length);
          hadFilterOrDedup = true;
          const activeOnly = excludeInactiveRows(currentDataset);
          currentDataset = activeOnly.dataset;
          if (activeOnly.secondaryDataset) {
            secondaryDataset = activeOnly.secondaryDataset;
          }
          stepLogs.push({
            stepNumber,
            action: step.action,
            label: step.label,
            detail: activeOnly.detail,
            status: 'done',
          });
          break;
        }

        case 'split_rows': {
          if (!currentDataset) {
            const fallback = resolveList(step.sources);
            currentDataset = fallback[0];
          }
          if (!currentDataset) throw new Error('Tidak ada data tabel untuk dipisahkan.');
          processedRowCount = Math.max(processedRowCount, currentDataset.rows.length);
          hadFilterOrDedup = true;
          const split = splitRowsByCondition(
            currentDataset,
            step.filters ?? [],
            step.splitSecondaryLabel || 'Data Terpisah'
          );
          currentDataset = split.primaryDataset;
          if (split.secondaryDataset) {
            secondaryDataset = split.secondaryDataset;
          }
          stepLogs.push({
            stepNumber,
            action: step.action,
            label: step.label,
            detail: split.detail,
            status: 'done',
          });
          break;
        }

        case 'group_sum': {
          if (!currentDataset) {
            const fallback = resolveList(step.sources);
            currentDataset = fallback[0];
          }
          if (!currentDataset) throw new Error('Tidak ada data tabel yang tersedia untuk dijumlahkan.');
          const neededHints = [
            ...(step.groupBy ?? []),
            ...(step.valueColumns ?? []),
            ...(step.filters?.map((f) => f.column) ?? []),
          ];
          const groupInput = pickDatasetWithColumns(currentDataset, neededHints);
          processedRowCount = Math.max(processedRowCount, groupInput.rows.length);
          if (inputTotalQty === undefined) inputTotalQty = estimatePrimaryQtyTotal([groupInput]);
          if (step.filters && step.filters.length > 0) hadFilterOrDedup = true;
          const grouped = groupAggregateTable(groupInput, {
            groupBy: step.groupBy,
            valueColumns: step.valueColumns,
            aggregation: step.aggregation ?? 'SUM',
            filters: step.filters,
            includeRowCount: Boolean(step.includeRowCount),
          });
          currentDataset = grouped.dataset;
          stepLogs.push({
            stepNumber,
            action: step.action,
            label: step.label,
            detail: grouped.detail,
            status: 'done',
          });
          break;
        }

        case 'deduplicate': {
          if (!currentDataset) {
            const fallback = resolveList(step.sources);
            currentDataset = fallback[0];
          }
          if (!currentDataset) throw new Error('Tidak ada data tabel untuk penghapusan duplikat.');
          processedRowCount = Math.max(processedRowCount, currentDataset.rows.length);
          hadFilterOrDedup = true;
          const deduped = deduplicateTable(currentDataset, step.groupBy);
          currentDataset = deduped.dataset;
          duplicateRemovedCount += deduped.removedCount;
          stepLogs.push({
            stepNumber,
            action: step.action,
            label: step.label,
            detail: deduped.detail,
            status: 'done',
          });
          break;
        }

        case 'filter_rows': {
          if (!currentDataset) {
            const fallback = resolveList(step.sources);
            currentDataset = fallback[0];
          }
          if (!currentDataset) throw new Error('Tidak ada data tabel untuk difilter.');
          const filters = step.filters ?? [];

          const filterSingleSheet = (sheet: AiDataset): { dataset: AiDataset; detail: string; scannedRows: number } => {
            const originSheet = resolveOriginDataset(sheet);
            const resolvedFilterCols = filters
              .map((f) => resolveColumnName(f.column, sheet.columns))
              .filter((c): c is string => Boolean(c));
            const prevFilterCols = (sheet.appliedFilterColumns ?? []).map((c) => c.toLowerCase());
            const isReFilteringSameColumn =
              Boolean(originSheet) &&
              resolvedFilterCols.length > 0 &&
              resolvedFilterCols.some((c) => prevFilterCols.includes(c.toLowerCase()));

            if (isReFilteringSameColumn && originSheet) {
              const res = filterTable(originSheet, filters);
              return {
                dataset: {
                  ...res.dataset,
                  primarySheetName: sheet.primarySheetName || stripDerivedDatasetSuffix(originSheet.name),
                  originSourceId: originSheet.originSourceId ?? originSheet.id,
                  appliedFilterColumns: resolvedFilterCols,
                },
                detail: res.detail,
                scannedRows: originSheet.rows.length,
              };
            }

            let res = filterTable(sheet, filters);
            let scannedRows = sheet.rows.length;
            if (
              res.dataset.rows.length === 0 &&
              originSheet &&
              originSheet.rows.length > sheet.rows.length
            ) {
              const fromOrigin = filterTable(originSheet, filters);
              if (fromOrigin.dataset.rows.length > 0) {
                scannedRows = originSheet.rows.length;
                res = {
                  dataset: {
                    ...fromOrigin.dataset,
                    primarySheetName: sheet.primarySheetName || stripDerivedDatasetSuffix(originSheet.name),
                    originSourceId: originSheet.originSourceId ?? originSheet.id,
                    appliedFilterColumns: resolvedFilterCols,
                  },
                  detail: `${fromOrigin.detail} (Diambil ulang dari sumber utama "${originSheet.name}" sesuai perintah terbaru.)`,
                };
              }
            }
            return {
              dataset: {
                ...res.dataset,
                primarySheetName: sheet.primarySheetName,
                originSourceId: res.dataset.originSourceId ?? sheet.originSourceId ?? sheet.id,
              },
              detail: res.detail,
              scannedRows,
            };
          };

          if (currentDataset.extraSheets && currentDataset.extraSheets.length > 0) {
            const primaryFiltered = filterSingleSheet(currentDataset);
            const extraFiltered = currentDataset.extraSheets.map((sh) => filterSingleSheet(sh));
            const totalScanned =
              primaryFiltered.scannedRows + extraFiltered.reduce((acc, e) => acc + e.scannedRows, 0);
            processedRowCount = Math.max(processedRowCount, totalScanned);

            const baseWorkbookName = stripDerivedDatasetSuffix(currentDataset.name);
            const filterBadge = filters
              .map((f) => `${f.column}: ${f.value}`)
              .join(', ')
              .slice(0, 40);

            const allFilteredSheets = [primaryFiltered.dataset, ...extraFiltered.map((e) => e.dataset)];
            currentDataset = {
              ...primaryFiltered.dataset,
              name: filterBadge ? `${baseWorkbookName} · ${filterBadge}` : baseWorkbookName,
              primarySheetName:
                currentDataset.primarySheetName ||
                primaryFiltered.dataset.primarySheetName ||
                stripDerivedDatasetSuffix(currentDataset.name),
              extraSheets: extraFiltered.map((e, idx) => ({
                ...e.dataset,
                name: currentDataset!.extraSheets![idx].name,
                primarySheetName:
                  currentDataset!.extraSheets![idx].primarySheetName ||
                  currentDataset!.extraSheets![idx].name,
              })),
            };
            hadFilterOrDedup = true;
            const sheetCounts = allFilteredSheets
              .map((s) => `${s.primarySheetName || s.name} (${s.rows.length.toLocaleString('id-ID')} brs)`)
              .join(', ');
            stepLogs.push({
              stepNumber,
              action: step.action,
              label: step.label,
              detail: `Menyaring ${allFilteredSheets.length} sheet (${filterBadge || 'kriteria aktif'}): ${sheetCounts}.`,
              status: 'done',
            });
          } else {
            const single = filterSingleSheet(currentDataset);
            processedRowCount = Math.max(processedRowCount, single.scannedRows);
            hadFilterOrDedup = true;
            currentDataset = single.dataset;
            stepLogs.push({
              stepNumber,
              action: step.action,
              label: step.label,
              detail: single.detail,
              status: 'done',
            });
          }
          break;
        }

        case 'sort_rows': {
          if (!currentDataset) {
            const fallback = resolveList(step.sources);
            currentDataset = fallback[0];
          }
          if (!currentDataset) throw new Error('Tidak ada data tabel untuk diurutkan.');
          processedRowCount = Math.max(processedRowCount, currentDataset.rows.length);
          const sorted = sortTable(currentDataset, step.sortBy, step.sortDirection ?? 'desc');
          currentDataset = sorted.dataset;
          stepLogs.push({
            stepNumber,
            action: step.action,
            label: step.label,
            detail: sorted.detail,
            status: 'done',
          });
          break;
        }

        case 'add_total_row': {
          if (!currentDataset) throw new Error('Tidak ada tabel aktif untuk ditambahkan baris TOTAL.');
          const totaled = addTotalRow(currentDataset);
          currentDataset = totaled.dataset;
          if (currentDocument && !generatedNewDocument && ctx.activeDocument) {
            currentDocument = updateExistingWordDocumentWithTotals(currentDocument, currentDataset);
            generatedNewDocument = true;
          }
          stepLogs.push({
            stepNumber,
            action: step.action,
            label: step.label,
            detail: totaled.detail,
            status: 'done',
          });
          break;
        }

        case 'format_dates': {
          if (!currentDataset) {
            const fallback = resolveList(step.sources);
            currentDataset = fallback[0];
          }
          if (!currentDataset) {
            throw new Error('Tidak ada tabel aktif untuk mengubah format tanggal.');
          }
          const style = step.dateFormatStyle ?? 'long_id';
          const prevExtras = currentDataset.extraSheets;
          processedRowCount = Math.max(processedRowCount, currentDataset.rows.length);
          const formatted = formatDateColumns(currentDataset, style, step.sourceColumn);
          let nextDataset = formatted.dataset;
          let extraFormattedCount = 0;
          if (prevExtras && prevExtras.length > 0) {
            const formattedExtras = prevExtras.map((sh) => {
              const subRes = formatDateColumns(sh, style, step.sourceColumn);
              if (subRes.formattedColumns.length > 0) extraFormattedCount += 1;
              return {
                ...subRes.dataset,
                name: sh.name,
                primarySheetName: sh.primarySheetName || sh.name,
              };
            });
            nextDataset = {
              ...nextDataset,
              name: currentDataset.name,
              primarySheetName: currentDataset.primarySheetName,
              extraSheets: formattedExtras,
            };
          }
          currentDataset = nextDataset;
          stepLogs.push({
            stepNumber,
            action: step.action,
            label: step.label,
            detail:
              extraFormattedCount > 0
                ? `${formatted.detail} Turut memformat kolom tanggal pada ${extraFormattedCount} sheet lainnya.`
                : formatted.detail,
            status: formatted.formattedColumns.length > 0 || extraFormattedCount > 0 ? 'done' : 'warning',
          });
          break;
        }

        case 'update_word_doc': {
          if (!currentDataset) throw new Error('Tidak ada data tabel aktif untuk memperbarui dokumen Word.');
          const totaled = addTotalRow(currentDataset);
          currentDataset = totaled.dataset;
          if (currentDocument) {
            currentDocument = updateExistingWordDocumentWithTotals(currentDocument, currentDataset);
          } else {
            currentDocument = convertDatasetToWordDocument(currentDataset, { isReport: true });
          }
          generatedNewDocument = true;
          stepLogs.push({
            stepNumber,
            action: step.action,
            label: step.label,
            detail: `Dokumen "${currentDocument.title}" diperbarui dengan tabel total keseluruhan.`,
            status: 'done',
          });
          break;
        }

        case 'conditional_column': {
          if (!currentDataset) {
            const fallback = resolveList(step.sources);
            currentDataset = fallback[0];
          }
          if (!currentDataset) throw new Error('Tidak ada data tabel untuk perhitungan IF/IFS.');
          processedRowCount = Math.max(processedRowCount, currentDataset.rows.length);
          const cond = applyConditionalColumn(
            currentDataset,
            step.outputColumn || 'Kategori (IF)',
            step.conditionalRules ?? [],
            step.defaultLabel || 'Lainnya'
          );
          currentDataset = cond.dataset;
          stepLogs.push({
            stepNumber,
            action: step.action,
            label: step.label,
            detail: cond.detail,
            status: 'done',
          });
          break;
        }

        case 'build_custom_table': {
          if (!currentDataset) {
            const fallback = resolveList(step.sources);
            currentDataset = fallback[0];
          }
          if (!currentDataset) throw new Error('Tidak ada sumber data untuk membuat tabel kustom.');
          const customInput = pickDatasetWithColumns(currentDataset, [
            ...(step.requestedColumns ?? []),
            ...(step.groupBy ?? []),
            ...(step.filters?.map((f) => f.column) ?? []),
          ]);
          processedRowCount = Math.max(processedRowCount, customInput.rows.length);
          if (inputTotalQty === undefined) inputTotalQty = estimatePrimaryQtyTotal([customInput]);
          if (step.filters && step.filters.length > 0) hadFilterOrDedup = true;
          const built = buildCustomTableExact(customInput, step.requestedColumns ?? [], {
            filters: step.filters,
            groupByHints: step.groupBy,
            includeTotalRow: Boolean(step.includeTotalRow),
            forceGrouped: Boolean(step.groupBy && step.groupBy.length > 0),
          });
          currentDataset = built.dataset;
          stepLogs.push({
            stepNumber,
            action: step.action,
            label: step.label,
            detail: built.detail,
            status: 'done',
          });
          break;
        }

        case 'project_columns': {
          if (!currentDataset) {
            const fallback = resolveList(step.sources);
            currentDataset = fallback[0];
          }
          if (!currentDataset) throw new Error('Tidak ada tabel aktif untuk memilih kolom.');
          const projInput = pickDatasetWithColumns(currentDataset, step.requestedColumns ?? []);
          processedRowCount = Math.max(processedRowCount, projInput.rows.length);
          const proj = projectExactColumns(projInput, step.requestedColumns ?? []);
          currentDataset = proj.dataset;
          stepLogs.push({
            stepNumber,
            action: step.action,
            label: step.label,
            detail: proj.detail,
            status: 'done',
          });
          break;
        }

        case 'exclude_columns': {
          if (!currentDataset) {
            const fallback = resolveList(step.sources);
            currentDataset = fallback[0];
          }
          if (!currentDataset) throw new Error('Tidak ada tabel aktif untuk mengecualikan kolom.');
          processedRowCount = Math.max(processedRowCount, currentDataset.rows.length);
          const excl = excludeColumnsExact(currentDataset, step.excludedColumns ?? []);
          currentDataset = excl.dataset;
          stepLogs.push({
            stepNumber,
            action: step.action,
            label: step.label,
            detail: excl.detail,
            status: 'done',
          });
          break;
        }

        case 'add_percentage_column': {
          if (!currentDataset) {
            const fallback = resolveList(step.sources);
            currentDataset = fallback[0];
          }
          if (!currentDataset) throw new Error('Tidak ada tabel aktif untuk ditambahkan kolom persentase.');
          processedRowCount = Math.max(processedRowCount, currentDataset.rows.length);
          const pct = addPercentageColumnInPlace(currentDataset, {
            outputColumn: step.outputColumn || 'Persentase',
            targetMetricColumn: step.valueColumns?.[0],
          });
          currentDataset = pct.dataset;
          stepLogs.push({
            stepNumber,
            action: step.action,
            label: step.label,
            detail: pct.detail,
            status: 'done',
          });
          break;
        }

        case 'apply_example_format': {
          if (!currentDataset) {
            const fallback = resolveList(step.sources);
            currentDataset = fallback[0];
          }
          if (!currentDataset) throw new Error('Tidak ada data sumber untuk diterapkan ke format contoh.');
          const exampleFile =
            (step.exampleFileId
              ? ctx.uploadedFiles.find((f) => f.id === step.exampleFileId)
              : undefined) ??
            ctx.uploadedFiles.find((f) => f.excelStyleTemplate || (f.kind === 'spreadsheet' && f.dataset));
          if (!exampleFile) {
            throw new Error('Silakan upload file contoh Excel (.xlsx) terlebih dahulu untuk diikuti formatnya.');
          }
          processedRowCount = Math.max(processedRowCount, currentDataset.rows.length);
          const applied = applyUploadedExampleFormat(currentDataset, exampleFile);
          currentDataset = applied.dataset;
          stepLogs.push({
            stepNumber,
            action: step.action,
            label: step.label,
            detail: applied.detail,
            status: 'done',
          });
          break;
        }

        case 'recap_summary': {
          if (!currentDataset) {
            const fallback = resolveList(step.sources);
            currentDataset = fallback[0];
          }
          if (!currentDataset) throw new Error('Tidak ada sumber data untuk dibuat rekapitulasi.');
          const recapInput = pickDatasetWithColumns(currentDataset, [
            ...(step.groupBy ?? []),
            ...(step.valueColumns ?? []),
            ...(step.filters?.map((f) => f.column) ?? []),
          ]);
          processedRowCount = Math.max(processedRowCount, recapInput.rows.length);
          if (inputTotalQty === undefined) inputTotalQty = estimatePrimaryQtyTotal([recapInput]);
          if (step.filters && step.filters.length > 0) hadFilterOrDedup = true;
          const recap = buildRecapSummary(recapInput, step.groupBy, {
            valueColumns: step.valueColumns,
            filters: step.filters,
            includePercentage: Boolean(step.includePercentage),
            includeRowCount: Boolean(step.includeRowCount),
            includeTotalRow: Boolean(step.includeTotalRow),
          });
          currentDataset = recap.dataset;
          stepLogs.push({
            stepNumber,
            action: step.action,
            label: step.label,
            detail: recap.detail,
            status: 'done',
          });
          break;
        }

        case 'apply_formula_column': {
          if (!currentDataset) {
            const fallback = resolveList(step.sources);
            currentDataset = fallback[0];
          }
          if (!currentDataset) throw new Error('Tidak ada tabel aktif untuk menerapkan rumus Excel.');
          if (!step.formulaTemplate) {
            throw new Error('Rumus Excel tidak ditemukan. Contoh: =B{row}*C{row} atau =IF(C{row}>10,"Tinggi","Normal").');
          }
          processedRowCount = Math.max(processedRowCount, currentDataset.rows.length);
          const applied = applyFormulaColumn(
            currentDataset,
            step.outputColumn || 'Hasil Rumus',
            step.formulaTemplate
          );
          currentDataset = applied.dataset;
          stepLogs.push({
            stepNumber,
            action: step.action,
            label: step.label,
            detail: applied.detail,
            status:
              (applied.dataset.formulaAudit?.errorCount ?? 0) > 0 ||
              (applied.dataset.formulaAudit?.unsupportedFunctions.length ?? 0) > 0
                ? 'warning'
                : 'done',
          });
          break;
        }

        case 'audit_fix_formulas': {
          if (!currentDataset) {
            const fallback = resolveList(step.sources);
            currentDataset = fallback[0];
          }
          if (!currentDataset) throw new Error('Tidak ada tabel aktif untuk diaudit rumusnya.');
          processedRowCount = Math.max(processedRowCount, currentDataset.rows.length);
          const audited = auditAndRepairDatasetFormulas(
            currentDataset,
            step.autoRepairFormulas ?? true
          );
          currentDataset = audited.dataset;
          stepLogs.push({
            stepNumber,
            action: step.action,
            label: step.label,
            detail: audited.detail,
            status: (audited.dataset.formulaAudit?.errorCount ?? 0) > 0 ? 'warning' : 'done',
          });
          break;
        }

        case 'pivot_table': {
          if (!currentDataset) {
            const fallback = resolveList(step.sources);
            currentDataset = fallback[0];
          }
          if (!currentDataset) throw new Error('Tidak ada data tabel untuk membuat Pivot Table.');
          processedRowCount = Math.max(processedRowCount, currentDataset.rows.length);
          const piv = buildPivotTable(currentDataset, {
            rowColumn: step.pivotRowColumn ?? step.groupBy?.[0],
            colColumn: step.pivotColColumn ?? step.groupBy?.[1],
            valueColumn: step.pivotValueColumn ?? step.valueColumns?.[0],
            agg: step.pivotAgg ?? 'SUM',
            includeRowCount: Boolean(step.includeRowCount),
            includePercentage: Boolean(step.includePercentage),
            includeChart: Boolean(step.includeChart),
          });
          currentDataset = piv.dataset;
          stepLogs.push({
            stepNumber,
            action: step.action,
            label: step.label,
            detail: piv.detail,
            status: 'done',
          });
          break;
        }

        case 'text_to_columns': {
          if (!currentDataset) {
            const fallback = resolveList(step.sources);
            currentDataset = fallback[0];
          }
          if (!currentDataset) throw new Error('Tidak ada tabel aktif untuk Text to Columns.');
          processedRowCount = Math.max(processedRowCount, currentDataset.rows.length);
          const ttc = applyTextToColumns(currentDataset, {
            sourceColumn: step.sourceColumn,
            delimiter: step.delimiter,
          });
          currentDataset = ttc.dataset;
          stepLogs.push({
            stepNumber,
            action: step.action,
            label: step.label,
            detail: ttc.detail,
            status: 'done',
          });
          break;
        }

        case 'flash_fill': {
          if (!currentDataset) {
            const fallback = resolveList(step.sources);
            currentDataset = fallback[0];
          }
          if (!currentDataset) throw new Error('Tidak ada tabel aktif untuk Flash Fill.');
          processedRowCount = Math.max(processedRowCount, currentDataset.rows.length);
          const ff = applyFlashFill(currentDataset, {
            sourceColumn: step.sourceColumn,
            pattern: step.flashFillPattern ?? 'prefix',
            outputColumn: step.outputColumn,
          });
          currentDataset = ff.dataset;
          stepLogs.push({
            stepNumber,
            action: step.action,
            label: step.label,
            detail: ff.detail,
            status: 'done',
          });
          break;
        }

        case 'find_extreme': {
          if (!currentDataset) {
            const fallback = resolveList(step.sources);
            currentDataset = fallback[0];
          }
          if (!currentDataset) throw new Error('Tidak ada tabel aktif untuk mencari nilai tertinggi/terendah.');
          processedRowCount = Math.max(processedRowCount, currentDataset.rows.length);
          hadFilterOrDedup = true;
          const ext = findExtremeRows(currentDataset, {
            valueColumn: step.valueColumns?.[0] ?? step.sortBy,
            mode: step.extremeMode ?? 'max',
            topN: step.extremeTopN ?? 5,
          });
          currentDataset = ext.dataset;
          stepLogs.push({
            stepNumber,
            action: step.action,
            label: step.label,
            detail: ext.detail,
            status: 'done',
          });
          break;
        }

        case 'workdays_calc': {
          if (!currentDataset) {
            const fallback = resolveList(step.sources);
            currentDataset = fallback[0];
          }
          if (!currentDataset) throw new Error('Tidak ada tabel aktif untuk menghitung hari kerja (NETWORKDAYS).');
          processedRowCount = Math.max(processedRowCount, currentDataset.rows.length);
          const wd = calculateWorkingDaysColumn(currentDataset, {
            startDateColumn: step.startDateColumn,
            endDateColumn: step.endDateColumn,
            outputColumn: step.outputColumn,
          });
          currentDataset = wd.dataset;
          stepLogs.push({
            stepNumber,
            action: step.action,
            label: step.label,
            detail: wd.detail,
            status: 'done',
          });
          break;
        }

        case 'configure_excel_features': {
          if (!currentDataset) {
            const fallback = resolveList(step.sources);
            currentDataset = fallback[0];
          }
          if (!currentDataset) throw new Error('Tidak ada tabel aktif untuk menerapkan fitur workbook Excel.');
          processedRowCount = Math.max(processedRowCount, currentDataset.rows.length);
          const feat = configureExcelFeatures(currentDataset, {
            conditionalFormatRule: step.conditionalFormatRule,
            dataValidationRule: step.dataValidationRule,
            namedRangeName: step.namedRangeName,
            namedRangeColumn: step.sourceColumn ?? step.valueColumns?.[0],
            freezePanes: step.freezePanes,
            protectSheet: step.protectSheet,
            asExcelTable: step.asExcelTable,
            numberFormat: step.numberFormat,
          });
          currentDataset = feat.dataset;
          stepLogs.push({
            stepNumber,
            action: step.action,
            label: step.label,
            detail: feat.detail,
            status: 'done',
          });
          break;
        }

        case 'generate_chart': {
          if (!currentDataset) {
            const fallback = resolveList(step.sources);
            currentDataset = fallback[0];
          }
          if (!currentDataset) throw new Error('Tidak ada tabel aktif untuk dibuat grafik.');
          processedRowCount = Math.max(processedRowCount, currentDataset.rows.length);
          const ch = buildChartSpec(currentDataset, {
            type: step.chartType ?? 'bar',
            title: step.chartTitle,
            labelColumn: step.groupBy?.[0],
            valueColumn: step.valueColumns?.[0],
          });
          currentDataset = ch.dataset;
          stepLogs.push({
            stepNumber,
            action: step.action,
            label: step.label,
            detail: ch.detail,
            status: 'done',
          });
          break;
        }

        case 'formula_compatibility_test': {
          compatibilityReport = runFormulaCompatibilitySuite();
          const reportRows = compatibilityReport.items.map((item) => ({
            Kategori: item.category,
            'Nama Fungsi': item.functionName,
            Status:
              item.status === 'supported'
                ? 'Didukung (Native)'
                : item.status === 'custom_plugin'
                  ? 'Didukung (Plugin Excel 365)'
                  : 'Belum Didukung',
            'Rumus Uji': item.testFormula,
            'Hasil Ekspektasi': item.expectedSummary,
            'Hasil Aktual': item.actualResult,
            Keterbatasan: item.limitations,
            Alternatif: item.alternative,
          }));
          currentDataset = {
            id: `compat-report-${Date.now()}`,
            name: 'Laporan Kompatibilitas 13 Kategori Rumus Excel',
            columns: [
              'Kategori',
              'Nama Fungsi',
              'Status',
              'Rumus Uji',
              'Hasil Ekspektasi',
              'Hasil Aktual',
              'Keterbatasan',
              'Alternatif',
            ],
            rows: reportRows,
            sourceType: 'computed-result',
            freezePanes: { rows: 1, cols: 1 },
            asExcelTable: true,
          };
          processedRowCount = reportRows.length;
          stepLogs.push({
            stepNumber,
            action: step.action,
            label: step.label,
            detail: `Pengujian langsung 13 kategori selesai (${compatibilityReport.totalNativeFunctions} native + ${compatibilityReport.totalPluginFunctions} plugin = ${compatibilityReport.totalNativeFunctions + compatibilityReport.totalPluginFunctions} fungsi aktif; ${compatibilityReport.passedCount}/${compatibilityReport.testedCount - compatibilityReport.unsupportedCount} uji fungsi lulus, ${compatibilityReport.unsupportedCount} fungsi tidak didukung dilaporkan jujur).`,
            status: 'done',
          });
          break;
        }

        case 'excel_to_word':
        case 'generate_report': {
          if (!currentDataset) {
            const fallback = resolveList(step.sources);
            currentDataset = fallback[0];
          }
          if (!currentDataset) {
            throw new Error('Tidak ada data tabel/file untuk diubah menjadi dokumen Word/Laporan.');
          }
          processedRowCount = Math.max(processedRowCount, currentDataset.rows.length);
          const wordExample = step.exampleFileId
            ? ctx.uploadedFiles.find((f) => f.id === step.exampleFileId)?.wordExampleTemplate
            : undefined;
          currentDocument = convertDatasetToWordDocument(currentDataset, {
            title: step.docTitle,
            notes: step.docBodyNotes,
            isReport: step.action === 'generate_report',
            includeConclusion: step.includeConclusion ?? step.action === 'generate_report',
            wordExampleTemplate: wordExample,
          });
          generatedNewDocument = true;
          stepLogs.push({
            stepNumber,
            action: step.action,
            label: step.label,
            detail: `Menyusun dokumen "${currentDocument.title}" beserta tabel (${currentDocument.table?.rows.length ?? 0} baris).`,
            status: 'done',
          });
          break;
        }

        case 'generate_letter': {
          const maybeSource = step.sources ? resolveList(step.sources)[0] : currentDataset;
          currentDocument = generateOfficialLetter({
            title: step.docTitle,
            recipient: step.docRecipient,
            subject: step.docSubject,
            senderName: step.docSender,
            bodyNotes: step.docBodyNotes,
            attachedDataset: maybeSource,
          });
          generatedNewDocument = true;
          if (maybeSource) {
            processedRowCount = Math.max(processedRowCount, maybeSource.rows.length);
          }
          stepLogs.push({
            stepNumber,
            action: step.action,
            label: step.label,
            detail: `Surat resmi "${currentDocument.subject}" (${currentDocument.docNumber}) selesai dibuat.`,
            status: 'done',
          });
          break;
        }

        case 'fill_word_template': {
          const docFile = ctx.uploadedFiles.find((f) => f.kind === 'document' && f.rawText);
          if (!docFile || !docFile.rawText) {
            throw new Error('Silakan upload file template Word (.docx) terlebih dahulu untuk diisi otomatis.');
          }
          currentDocument = fillWordTemplateDocument(
            docFile.name,
            docFile.rawText,
            step.templateVariables ?? {},
            currentDataset
          );
          generatedNewDocument = true;
          stepLogs.push({
            stepNumber,
            action: step.action,
            label: step.label,
            detail: `Berhasil mengisi template Word "${docFile.name}".`,
            status: 'done',
          });
          break;
        }

        case 'save_template': {
          if (!currentDataset) {
            throw new Error('Belum ada hasil tabel yang dapat disimpan sebagai template.');
          }
          requestedSaveTemplateName =
            step.saveTemplateName?.trim() || `${currentDataset.name} (${new Date().toLocaleDateString('id-ID')})`;
          stepLogs.push({
            stepNumber,
            action: step.action,
            label: step.label,
            detail: `Menyimpan hasil sebagai template baru "${requestedSaveTemplateName}".`,
            status: 'done',
          });
          break;
        }

        case 'save_format': {
          requestedSaveFormatName =
            step.formatName?.trim() || `Format Kerja (${new Date().toLocaleDateString('id-ID')})`;
          stepLogs.push({
            stepNumber,
            action: step.action,
            label: step.label,
            detail: `Menyimpan alur pekerjaan ini ke Memori sebagai "${requestedSaveFormatName}".`,
            status: 'done',
          });
          break;
        }

        case 'verify_result': {
          if (!currentDataset && !currentDocument) {
            throw new Error('Belum ada hasil pekerjaan aktif yang dapat diperiksa.');
          }
          stepLogs.push({
            stepNumber,
            action: step.action,
            label: step.label,
            detail: 'Menjalankan audit kelengkapan baris, total Qty, duplikat, rumus, dan struktur dokumen.',
            status: 'done',
          });
          break;
        }

        case 'export_file': {
          requestedExport = step.exportFormat ?? (generatedNewDocument ? 'docx' : 'xlsx');
          if (requestedExport === 'docx' && !currentDocument && currentDataset) {
            currentDocument = convertDatasetToWordDocument(currentDataset, { isReport: false });
            generatedNewDocument = true;
          }
          stepLogs.push({
            stepNumber,
            action: step.action,
            label: step.label,
            detail: `File format .${requestedExport} siap diunduh.`,
            status: 'done',
          });
          break;
        }

        default: {
          stepLogs.push({
            stepNumber,
            action: step.action,
            label: step.label,
            detail: 'Langkah dilewati karena tidak dikenali.',
            status: 'warning',
          });
        }
      }

      const isMultiSourceOrCatalogStep =
        step.action === 'merge_append' ||
        step.action === 'combine_sheets' ||
        step.action === 'compare_diff' ||
        step.action === 'inspect_templates' ||
        step.action === 'formula_compatibility_test' ||
        step.action === 'select_source';

      if (currentDataset && !isMultiSourceOrCatalogStep) {
        if (!currentDataset.originSourceId && prevOriginSourceId) {
          currentDataset = { ...currentDataset, originSourceId: prevOriginSourceId };
        }
        if (
          step.action !== 'filter_rows' &&
          !currentDataset.appliedFilterColumns &&
          prevAppliedFilterCols &&
          prevAppliedFilterCols.length > 0
        ) {
          currentDataset = { ...currentDataset, appliedFilterColumns: prevAppliedFilterCols };
        }
      }

      executedSteps.push(step);
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Terjadi kesalahan saat mengeksekusi langkah.';
      failedStepError = msg;
      stepLogs.push({
        stepNumber,
        action: step.action,
        label: step.label,
        detail: msg,
        status: 'error',
      });
      // Requirement #9: Preserve completed stages if a later step fails instead of throwing everything away!
      break;
    }
  }

  // Only expose wordDocument on this result if this command created/updated/verified a Word doc
  const finalDocument =
    generatedNewDocument || plan.steps.some((s) => s.action === 'verify_result' || s.action === 'export_file' && s.exportFormat === 'docx')
      ? currentDocument
      : undefined;

  // Automatic Pre-Delivery Exact Instruction Compliance & Self-Checking
  const selfCheckRes = runSelfCheck({
    dataset: currentDataset,
    wordDocument: finalDocument,
    outputSpec: plan.outputSpec,
    inputRowCount: processedRowCount || currentDataset?.rows.length || 0,
    inputTotalQty,
    duplicateRemovedCount,
    mismatchCount,
    hadFilterOrDedup,
  });

  if (selfCheckRes.repairedDataset) {
    currentDataset = selfCheckRes.repairedDataset;
  }

  const isMultiSheetOut = Boolean(
    currentDataset?.extraSheets &&
      currentDataset.extraSheets.length > 0 &&
      (plan.outputSpec?.outputType === 'multi_sheet_excel' || Boolean(currentDataset.primarySheetName))
  );
  const allSheetsOut = currentDataset
    ? [currentDataset, ...(currentDataset.extraSheets ?? [])]
    : [];
  const outputRowCount = isMultiSheetOut
    ? allSheetsOut.reduce((acc, s) => acc + s.rows.length, 0)
    : (currentDataset?.rows.length ?? 0);
  const completedCount = stepLogs.filter((l) => l.status === 'done').length;

  const summaryParts: string[] = [];
  if (failedStepError) {
    if (completedCount > 0) {
      summaryParts.push(
        `${completedCount} tahap berhasil diselesaikan, namun tahap berikutnya terkendala: ${failedStepError} Hasil tahap sebelumnya tetap dipertahankan.`
      );
    } else {
      summaryParts.push(failedStepError);
    }
  } else if (requestedSaveFormatName) {
    summaryParts.push(
      `Format "${requestedSaveFormatName}" berhasil disimpan ke Memori dan siap dipakai kembali kapan saja.`
    );
  } else if (plan.steps.every((s) => s.action === 'select_source' || s.action === 'verify_result')) {
    summaryParts.push(selfCheckRes.report.summary);
  } else if (isMultiSheetOut && currentDataset) {
    const sheetSummaryText = allSheetsOut
      .map((s) => `${s.primarySheetName || s.name} (${s.rows.length.toLocaleString('id-ID')} brs)`)
      .join(', ');
    summaryParts.push(
      `Selesai menyusun 1 file Excel berisi ${allSheetsOut.length} sheet terpisah: ${sheetSummaryText}. Klik tab sheet untuk memeriksa masing-masing isi atau unduh .xlsx / .xls.`
    );
  } else if (finalDocument && currentDataset && plan.steps.some((s) => s.action === 'group_sum' || s.action === 'merge_append' || s.action === 'recap_summary')) {
    summaryParts.push(
      `Selesai memproses ${processedRowCount.toLocaleString('id-ID')} baris → menghasilkan tabel Excel "${currentDataset.name}" (${outputRowCount.toLocaleString('id-ID')} baris) sekaligus laporan Word "${finalDocument.title}".`
    );
  } else if (finalDocument) {
    summaryParts.push(`Dokumen "${finalDocument.title}" berhasil disusun dan siap diunduh (.docx / .pdf).`);
  } else if (currentDataset) {
    summaryParts.push(
      `Selesai memproses ${processedRowCount.toLocaleString('id-ID')} baris → menghasilkan "${currentDataset.name}" (${outputRowCount.toLocaleString('id-ID')} baris, ${currentDataset.columns.length} kolom).`
    );
  }

  if (!failedStepError) {
    if (duplicateRemovedCount > 0) {
      summaryParts.push(`${duplicateRemovedCount.toLocaleString('id-ID')} duplikat dihapus.`);
    }
    if (secondaryDataset) {
      summaryParts.push(`${secondaryDataset.rows.length.toLocaleString('id-ID')} baris dipisahkan ke "${secondaryDataset.name}".`);
    }
    if (mismatchCount > 0) {
      summaryParts.push(`Ditemukan ${mismatchCount.toLocaleString('id-ID')} data tidak cocok / berbeda.`);
    }
  }

  const status: AiExecutionResult['status'] = failedStepError
    ? completedCount > 0
      ? 'partial'
      : 'error'
    : stepLogs.some((l) => l.status === 'warning') || selfCheckRes.report.overallStatus === 'warning'
      ? 'partial'
      : 'success';

  return {
    id: `exec-${Date.now()}`,
    status,
    summary: summaryParts.join(' '),
    engineUsed: plan.engineUsed,
    stepLogs,
    processedRowCount,
    outputRowCount,
    mismatchCount,
    mismatchDetails,
    duplicateRemovedCount,
    dataset: currentDataset,
    secondaryDataset,
    wordDocument: finalDocument,
    columnMappings: columnMappings.length > 0 ? columnMappings : undefined,
    selfCheck: selfCheckRes.report,
    compatibilityReport,
    outputSpec: plan.outputSpec,
    executedSteps,
    requestedExport,
    requestedSaveTemplateName,
    requestedSaveFormatName,
    suggestedFollowUps:
      plan.suggestedFollowUps && plan.suggestedFollowUps.length > 0
        ? plan.suggestedFollowUps.slice(0, 5)
        : buildSmartFollowUps(currentDataset, finalDocument, mismatchCount),
    createdAt: new Date().toISOString(),
  };
}
