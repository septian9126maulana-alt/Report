import { detectNumericColumns, isNumericLike, toNumber } from './excelEngine';
import {
  colIndexToLetter,
  evaluateDatasetFormulas,
  sanitizeExcelSheetName,
} from './formulaEngine';
import type {
  AiDataset,
  CellScalar,
  ExcelChartSpec,
  ExcelConditionalRule,
  ExcelDataValidationRule,
  ExcelFreezePanes,
  ExcelNamedRange,
  ExcelNumberFormat,
} from './types';

function resolveCol(dataset: AiDataset, hint?: string): string | undefined {
  if (!hint) return undefined;
  const h = hint.trim().toLowerCase();
  const exact = dataset.columns.find((c) => c.toLowerCase() === h);
  if (exact) return exact;
  return dataset.columns.find(
    (c) => c.toLowerCase().includes(h) || h.includes(c.toLowerCase())
  );
}

function stripTotalRows(dataset: AiDataset): Array<Record<string, CellScalar>> {
  const firstCol = dataset.columns[0];
  return dataset.rows.filter((r, idx) => {
    if (dataset.hasTotalRow && idx === dataset.rows.length - 1) return false;
    const v = String(r[firstCol] ?? '').trim().toUpperCase();
    return v !== 'TOTAL' && v !== 'GRAND TOTAL';
  });
}

function pickDefaultCategoryColumn(dataset: AiDataset): string {
  const numCols = new Set(detectNumericColumns(dataset));
  return (
    dataset.columns.find(
      (c) => !numCols.has(c) && /kategori|category|store|gudang|whs|cabang|kode|item|nama/i.test(c)
    ) ??
    dataset.columns.find((c) => !numCols.has(c)) ??
    dataset.columns[0]
  );
}

function pickDefaultNumericColumn(dataset: AiDataset): string | undefined {
  const numCols = detectNumericColumns(dataset);
  return (
    numCols.find((c) => /qty|stok|stock|jumlah|total|harga|nilai|amount/i.test(c)) ??
    numCols[0]
  );
}

function looksLikeDateValue(v: CellScalar | undefined): boolean {
  if (v === undefined || v === null) return false;
  const s = String(v).trim();
  if (!s) return false;
  return (
    /^\d{4}-\d{1,2}-\d{1,2}$/.test(s) ||
    /^\d{1,2}[/.-]\d{1,2}[/.-]\d{2,4}$/.test(s)
  );
}

function detectDateColumns(dataset: AiDataset): string[] {
  const sample = dataset.rows.slice(0, 30);
  const found: string[] = [];
  for (const col of dataset.columns) {
    const nameHint = /date|tgl|tanggal|mulai|selesai|start|end|posting|doc/i.test(col);
    const nonEmpty = sample
      .map((r) => r[col])
      .filter((v) => v !== undefined && v !== null && String(v).trim() !== '');
    if (nonEmpty.length === 0) continue;
    const dateHits = nonEmpty.filter((v) => looksLikeDateValue(v)).length;
    if (dateHits / nonEmpty.length >= 0.6 || (nameHint && dateHits > 0)) {
      found.push(col);
    }
  }
  return found;
}

// ---------------------------------------------------------------------------
// 1. Pivot Table Builder (Multi-Sheet Workbook with Live SUM Formulas)
// ---------------------------------------------------------------------------

export interface PivotTableOptions {
  rowColumn?: string;
  colColumn?: string;
  valueColumn?: string;
  agg?: 'SUM' | 'AVG' | 'COUNT' | 'MAX' | 'MIN';
  includeRowCount?: boolean;
  includePercentage?: boolean;
  includeChart?: boolean;
}

export function buildPivotTable(
  dataset: AiDataset,
  opts: PivotTableOptions = {}
): { dataset: AiDataset; detail: string } {
  const baseRows = stripTotalRows(dataset);
  const rowCol = resolveCol(dataset, opts.rowColumn) ?? pickDefaultCategoryColumn(dataset);
  const colCol = opts.colColumn ? resolveCol(dataset, opts.colColumn) : undefined;
  const valCol = resolveCol(dataset, opts.valueColumn) ?? pickDefaultNumericColumn(dataset);
  const agg = opts.agg ?? (valCol ? 'SUM' : 'COUNT');

  const computeAgg = (values: number[], count: number): number => {
    if (agg === 'COUNT') return count;
    if (values.length === 0) return 0;
    if (agg === 'SUM') return Math.round(values.reduce((a, b) => a + b, 0) * 100) / 100;
    if (agg === 'AVG') return Math.round((values.reduce((a, b) => a + b, 0) / values.length) * 100) / 100;
    if (agg === 'MAX') return Math.max(...values);
    if (agg === 'MIN') return Math.min(...values);
    return 0;
  };

  let pivotColumns: string[] = [];
  let pivotRows: Array<Record<string, CellScalar>> = [];
  const cellFormulas: Record<string, string> = {};

  if (colCol && colCol !== rowCol) {
    // 2D Cross-tab Pivot Table
    const colValuesSet = new Set<string>();
    const rowBuckets = new Map<string, Map<string, { nums: number[]; count: number }>>();

    for (const r of baseRows) {
      const rKey = String(r[rowCol] ?? '(Kosong)').trim() || '(Kosong)';
      const cKey = String(r[colCol] ?? '(Kosong)').trim() || '(Kosong)';
      colValuesSet.add(cKey);
      let colMap = rowBuckets.get(rKey);
      if (!colMap) {
        colMap = new Map();
        rowBuckets.set(rKey, colMap);
      }
      let bucket = colMap.get(cKey);
      if (!bucket) {
        bucket = { nums: [], count: 0 };
        colMap.set(cKey, bucket);
      }
      bucket.count += 1;
      if (valCol && isNumericLike(r[valCol])) {
        bucket.nums.push(toNumber(r[valCol]));
      }
    }

    const colKeys = Array.from(colValuesSet).sort((a, b) => a.localeCompare(b, 'id'));
    const totalColName = agg === 'AVG' ? 'Rata-rata Baris' : 'Grand Total';
    pivotColumns = [rowCol, ...colKeys, totalColName];

    const sortedRowKeys = Array.from(rowBuckets.keys()).sort((a, b) => a.localeCompare(b, 'id'));
    pivotRows = sortedRowKeys.map((rKey, rIdx) => {
      const rowObj: Record<string, CellScalar> = { [rowCol]: rKey };
      const colMap = rowBuckets.get(rKey)!;
      colKeys.forEach((ck) => {
        const b = colMap.get(ck);
        rowObj[ck] = b ? computeAgg(b.nums, b.count) : 0;
      });
      const excelRowNum = rIdx + 2;
      const startLetter = colIndexToLetter(1);
      const endLetter = colIndexToLetter(colKeys.length);
      const fnName = agg === 'AVG' ? 'AVERAGE' : 'SUM';
      cellFormulas[`${rIdx}:${totalColName}`] = `=${fnName}(${startLetter}${excelRowNum}:${endLetter}${excelRowNum})`;
      rowObj[totalColName] = 0;
      return rowObj;
    });

    // Bottom Grand Total Row with live Excel =SUM(...) formulas
    const totalIdx = pivotRows.length;
    const totalRowObj: Record<string, CellScalar> = { [rowCol]: 'GRAND TOTAL' };
    for (let cIdx = 1; cIdx < pivotColumns.length; cIdx += 1) {
      const colName = pivotColumns[cIdx];
      const letter = colIndexToLetter(cIdx);
      const fnName = agg === 'AVG' ? 'AVERAGE' : 'SUM';
      cellFormulas[`${totalIdx}:${colName}`] = `=${fnName}(${letter}2:${letter}${totalIdx + 1})`;
      totalRowObj[colName] = 0;
    }
    pivotRows.push(totalRowObj);
  } else {
    // 1D Grouped Pivot Table — ONLY include requested columns (never inject unrequested Jumlah Baris or Kontribusi (%))
    const buckets = new Map<string, { nums: number[]; count: number }>();
    for (const r of baseRows) {
      const rKey = String(r[rowCol] ?? '(Kosong)').trim() || '(Kosong)';
      let b = buckets.get(rKey);
      if (!b) {
        b = { nums: [], count: 0 };
        buckets.set(rKey, b);
      }
      b.count += 1;
      if (valCol && isNumericLike(r[valCol])) {
        b.nums.push(toNumber(r[valCol]));
      }
    }

    const includeCount = Boolean(opts.includeRowCount) && agg !== 'COUNT';
    const includePct = Boolean(opts.includePercentage);
    const metricLabel = agg === 'COUNT' ? 'COUNT Baris' : valCol ? `${agg} ${valCol}` : 'Jumlah Data';
    const shareLabel = 'Kontribusi (%)';

    pivotColumns = [
      rowCol,
      ...(includeCount ? ['Jumlah Baris'] : []),
      metricLabel,
      ...(includePct ? [shareLabel] : []),
    ];

    const sortedEntries = Array.from(buckets.entries()).sort(
      (a, b) => computeAgg(b[1].nums, b[1].count) - computeAgg(a[1].nums, a[1].count)
    );

    const metricColIdx = pivotColumns.indexOf(metricLabel);
    const metricLetter = colIndexToLetter(metricColIdx);
    const totalRowExcelNum = sortedEntries.length + 2;

    pivotRows = sortedEntries.map(([rKey, b], rIdx) => {
      const excelRowNum = rIdx + 2;
      const rowObj: Record<string, CellScalar> = { [rowCol]: rKey };
      if (includeCount) rowObj['Jumlah Baris'] = b.count;
      rowObj[metricLabel] = computeAgg(b.nums, b.count);
      if (includePct) {
        cellFormulas[`${rIdx}:${shareLabel}`] = `=IFERROR(${metricLetter}${excelRowNum}/$${metricLetter}$${totalRowExcelNum},0)`;
        rowObj[shareLabel] = 0;
      }
      return rowObj;
    });

    const totalIdx = pivotRows.length;
    const totalRowObj: Record<string, CellScalar> = { [rowCol]: 'GRAND TOTAL' };
    if (includeCount) {
      const countLetter = colIndexToLetter(pivotColumns.indexOf('Jumlah Baris'));
      cellFormulas[`${totalIdx}:Jumlah Baris`] = `=SUM(${countLetter}2:${countLetter}${totalIdx + 1})`;
      totalRowObj['Jumlah Baris'] = 0;
    }
    const aggFormula =
      agg === 'AVG' ? 'AVERAGE' : agg === 'MAX' ? 'MAX' : agg === 'MIN' ? 'MIN' : 'SUM';
    cellFormulas[`${totalIdx}:${metricLabel}`] = `=${aggFormula}(${metricLetter}2:${metricLetter}${totalIdx + 1})`;
    totalRowObj[metricLabel] = 0;
    if (includePct) {
      const pctLetter = colIndexToLetter(pivotColumns.indexOf(shareLabel));
      cellFormulas[`${totalIdx}:${shareLabel}`] = `=SUM(${pctLetter}2:${pctLetter}${totalIdx + 1})`;
      totalRowObj[shareLabel] = 1;
    }
    pivotRows.push(totalRowObj);
  }

  const columnFormats: Record<string, ExcelNumberFormat> = {};
  pivotColumns.forEach((c, idx) => {
    if (idx === 0) return;
    if (c.includes('(%)')) columnFormats[c] = 'percent';
    else if (/harga|nilai|rp|amount|biaya/i.test(c)) columnFormats[c] = 'currency';
    else columnFormats[c] = 'number';
  });

  // Preserve original source data as a second worksheet ("Data Sumber")
  const sourceSheet: AiDataset = {
    ...dataset,
    id: `pivot-src-${Date.now()}`,
    name: sanitizeExcelSheetName(`Data Sumber`, 'Data Sumber'),
    extraSheets: undefined,
  };

  const rawPivot: AiDataset = {
    id: `pivot-${Date.now()}`,
    name: `Pivot Table (${rowCol}${colCol ? ` × ${colCol}` : ''})`,
    columns: pivotColumns,
    rows: pivotRows,
    sourceType: 'computed-result',
    hasTotalRow: true,
    asExcelTable: true,
    freezePanes: { rows: 1, cols: 1 },
    cellFormulas,
    columnFormats,
    extraSheets: [sourceSheet],
  };

  const evaluated = evaluateDatasetFormulas(rawPivot);
  evaluated.numericColumns = detectNumericColumns(evaluated);

  // Attach chart ONLY if explicitly requested by user
  if (opts.includeChart) {
    const chartMetricCol =
      pivotColumns.find((c, idx) => idx > 0 && !c.includes('(%)') && c !== 'Jumlah Baris') ??
      pivotColumns[1];
    if (chartMetricCol) {
      evaluated.chart = buildChartSpec(evaluated, {
        type: 'bar',
        title: `Grafik Pivot: ${chartMetricCol} per ${rowCol}`,
        labelColumn: rowCol,
        valueColumn: chartMetricCol,
      }).chart;
    }
  }

  return {
    dataset: evaluated,
    detail: `Pivot Table (${agg}) berdasarkan "${rowCol}"${colCol ? ` × "${colCol}"` : ''}${valCol ? ` pada nilai "${valCol}"` : ''} selesai dibuat (${pivotRows.length - 1} grup + Grand Total berumus Excel, disertai sheet Data Sumber).`,
  };
}

// ---------------------------------------------------------------------------
// 2. Text to Columns
// ---------------------------------------------------------------------------

export function applyTextToColumns(
  dataset: AiDataset,
  opts: { sourceColumn?: string; delimiter?: string } = {}
): { dataset: AiDataset; detail: string } {
  const srcCol =
    resolveCol(dataset, opts.sourceColumn) ??
    dataset.columns.find((c) => /kode|item|nama|store|desc|deskripsi|alamat/i.test(c)) ??
    dataset.columns[0];

  // Auto-detect delimiter if not provided
  let delimiter = opts.delimiter;
  if (!delimiter) {
    const sampleValues = dataset.rows
      .slice(0, 30)
      .map((r) => String(r[srcCol] ?? ''))
      .filter(Boolean);
    const candidates = [' - ', '-', '/', ',', '|', ';', ' '];
    delimiter =
      candidates.find((d) => sampleValues.some((v) => v.includes(d))) ?? '-';
  }

  const splitRowsParts = dataset.rows.map((r) => {
    const raw = String(r[srcCol] ?? '').trim();
    if (!raw) return [''];
    return raw.split(delimiter!).map((p) => p.trim());
  });

  const maxParts = Math.min(
    Math.max(2, ...splitRowsParts.map((p) => p.length)),
    6
  );

  const newCols: string[] = [];
  for (let i = 1; i <= maxParts; i += 1) {
    const name = `${srcCol} Bagian ${i}`;
    newCols.push(name);
  }

  const columns = [...dataset.columns, ...newCols.filter((c) => !dataset.columns.includes(c))];
  const rows = dataset.rows.map((r, idx) => {
    const next: Record<string, CellScalar> = { ...r };
    const parts = splitRowsParts[idx] ?? [];
    newCols.forEach((nc, pIdx) => {
      const part = parts[pIdx] ?? '';
      next[nc] = part !== '' && isNumericLike(part) && !/^0\d+/.test(part) ? toNumber(part) : part;
    });
    return next;
  });

  const nextDataset: AiDataset = {
    ...dataset,
    id: `ttc-${Date.now()}`,
    name: `${dataset.name} (Text to Columns)`,
    columns,
    rows,
    sourceType: 'computed-result',
  };
  nextDataset.numericColumns = detectNumericColumns(nextDataset);

  return {
    dataset: nextDataset,
    detail: `Text to Columns memisahkan kolom "${srcCol}" berdasarkan pemisah "${delimiter}" menjadi ${maxParts} kolom baru (${newCols.join(', ')}).`,
  };
}

// ---------------------------------------------------------------------------
// 3. Flash Fill (Pattern Extraction + Live Excel Formulas)
// ---------------------------------------------------------------------------

export function applyFlashFill(
  dataset: AiDataset,
  opts: {
    sourceColumn?: string;
    pattern?: 'prefix' | 'suffix' | 'upper' | 'proper' | 'initials' | 'year' | 'digits';
    outputColumn?: string;
  } = {}
): { dataset: AiDataset; detail: string } {
  const srcCol =
    resolveCol(dataset, opts.sourceColumn) ??
    dataset.columns.find((c) => /kode|item|nama|desc|store/i.test(c)) ??
    dataset.columns[0];
  const srcIdx = dataset.columns.indexOf(srcCol);
  const srcLetter = colIndexToLetter(Math.max(0, srcIdx));
  const pattern = opts.pattern ?? 'prefix';

  const patternLabels: Record<string, string> = {
    prefix: `Prefiks ${srcCol}`,
    suffix: `Sufiks ${srcCol}`,
    upper: `${srcCol} (UPPER)`,
    proper: `${srcCol} (Rapi)`,
    initials: `Inisial ${srcCol}`,
    year: `Tahun ${srcCol}`,
    digits: `Angka ${srcCol}`,
  };

  const outCol = opts.outputColumn?.trim() || patternLabels[pattern] || `Flash Fill ${srcCol}`;
  const columns = dataset.columns.includes(outCol)
    ? [...dataset.columns]
    : [...dataset.columns, outCol];
  const cellFormulas: Record<string, string> = { ...(dataset.cellFormulas ?? {}) };

  const rows = dataset.rows.map((r, rIdx) => {
    const val = String(r[srcCol] ?? '').trim();
    const excelRow = rIdx + 2;
    let computed: CellScalar = val;

    if (pattern === 'upper') {
      cellFormulas[`${rIdx}:${outCol}`] = `=UPPER(${srcLetter}${excelRow})`;
    } else if (pattern === 'proper') {
      cellFormulas[`${rIdx}:${outCol}`] = `=PROPER(TRIM(${srcLetter}${excelRow}))`;
    } else if (pattern === 'prefix') {
      cellFormulas[`${rIdx}:${outCol}`] = `=IFERROR(TEXTBEFORE(${srcLetter}${excelRow},"-"),LEFT(${srcLetter}${excelRow},4))`;
    } else if (pattern === 'suffix') {
      cellFormulas[`${rIdx}:${outCol}`] = `=IFERROR(TEXTAFTER(${srcLetter}${excelRow},"-"),RIGHT(${srcLetter}${excelRow},4))`;
    } else if (pattern === 'year') {
      const m = val.match(/(20\d{2}|19\d{2})/);
      computed = m ? Number(m[1]) : '';
    } else if (pattern === 'digits') {
      const m = val.replace(/\D+/g, '');
      computed = m ? Number(m) : '';
    } else if (pattern === 'initials') {
      computed = val
        .split(/\s+/)
        .filter(Boolean)
        .map((w) => w[0]?.toUpperCase() ?? '')
        .join('');
    }

    return { ...r, [outCol]: computed };
  });

  const evaluated = evaluateDatasetFormulas({
    ...dataset,
    id: `ff-${Date.now()}`,
    name: `${dataset.name} (Flash Fill)`,
    columns,
    rows,
    cellFormulas,
    sourceType: 'computed-result',
  });
  evaluated.numericColumns = detectNumericColumns(evaluated);

  return {
    dataset: evaluated,
    detail: `Flash Fill (${pattern}) berhasil mengisi kolom "${outCol}" dari "${srcCol}" untuk ${rows.length} baris.`,
  };
}

// ---------------------------------------------------------------------------
// 4. Find Highest / Lowest Rows (with Live Excel RANK Formula & Highlight)
// ---------------------------------------------------------------------------

export function findExtremeRows(
  dataset: AiDataset,
  opts: { valueColumn?: string; mode?: 'max' | 'min'; topN?: number } = {}
): { dataset: AiDataset; detail: string } {
  const mode = opts.mode ?? 'max';
  const valCol = resolveCol(dataset, opts.valueColumn) ?? pickDefaultNumericColumn(dataset);
  if (!valCol) {
    throw new Error('Tidak ditemukan kolom angka (Qty / Stok / Harga) untuk dicari nilai tertinggi/terendahnya.');
  }

  const baseRows = stripTotalRows(dataset);
  if (baseRows.length === 0) {
    throw new Error('Tabel kosong, tidak ada baris yang dapat dianalisis.');
  }

  const sorted = [...baseRows].sort((a, b) => {
    const diff = toNumber(a[valCol]) - toNumber(b[valCol]);
    return mode === 'max' ? -diff : diff;
  });

  const topN = opts.topN && opts.topN > 0 ? Math.min(opts.topN, sorted.length) : Math.min(5, sorted.length);
  const selectedRows = sorted.slice(0, topN);
  const rankCol = mode === 'max' ? 'Peringkat Tertinggi' : 'Peringkat Terendah';
  const columns = dataset.columns.includes(rankCol)
    ? [...dataset.columns]
    : [...dataset.columns, rankCol];

  const valColIdx = columns.indexOf(valCol);
  const valLetter = colIndexToLetter(valColIdx);
  const lastRowNum = selectedRows.length + 1;
  const orderArg = mode === 'max' ? 0 : 1;

  const cellFormulas: Record<string, string> = {};
  const rows = selectedRows.map((r, rIdx) => {
    const excelRow = rIdx + 2;
    cellFormulas[`${rIdx}:${rankCol}`] = `=RANK(${valLetter}${excelRow},${valLetter}$2:${valLetter}$${lastRowNum},${orderArg})`;
    return { ...r, [rankCol]: rIdx + 1 };
  });

  const winner = selectedRows[0];
  const labelCol = pickDefaultCategoryColumn(dataset);
  const winnerLabel = String(winner[labelCol] ?? winner[dataset.columns[0]] ?? '-');
  const winnerVal = toNumber(winner[valCol]);

  const condRule: ExcelConditionalRule = {
    id: `cf-extreme-${Date.now()}`,
    column: valCol,
    operator: mode === 'max' ? 'gte' : 'lte',
    value: winnerVal,
    style: mode === 'max' ? 'positive' : 'warning',
    label: mode === 'max' ? `Tertinggi (${valCol})` : `Terendah (${valCol})`,
  };

  const evaluated = evaluateDatasetFormulas({
    ...dataset,
    id: `extreme-${Date.now()}`,
    name: `${mode === 'max' ? 'Tertinggi' : 'Terendah'} berdasarkan ${valCol}`,
    columns,
    rows,
    hasTotalRow: false,
    cellFormulas,
    conditionalFormatting: [...(dataset.conditionalFormatting ?? []), condRule],
    sourceType: 'computed-result',
  });
  evaluated.numericColumns = detectNumericColumns(evaluated);

  return {
    dataset: evaluated,
    detail: `Ditemukan nilai ${mode === 'max' ? 'tertinggi' : 'terendah'} pada "${valCol}": ${winnerLabel} = ${winnerVal.toLocaleString('id-ID')} (menampilkan Top ${topN} dengan rumus Excel =RANK).`,
  };
}

// ---------------------------------------------------------------------------
// 5. Working Days Calculation (Real Excel =NETWORKDAYS Formula!)
// ---------------------------------------------------------------------------

export function calculateWorkingDaysColumn(
  dataset: AiDataset,
  opts: { startDateColumn?: string; endDateColumn?: string; outputColumn?: string } = {}
): { dataset: AiDataset; detail: string } {
  const dateCols = detectDateColumns(dataset);
  const startCol = resolveCol(dataset, opts.startDateColumn) ?? dateCols[0];
  const endCol =
    resolveCol(dataset, opts.endDateColumn) ??
    dateCols.find((c) => c !== startCol) ??
    dateCols[1];

  if (!startCol || !endCol) {
    throw new Error(
      `Dibutuhkan 2 kolom tanggal untuk menghitung hari kerja (=NETWORKDAYS). Kolom tanggal terdeteksi: ${dateCols.length > 0 ? dateCols.join(', ') : 'tidak ada'}.`
    );
  }

  const outCol = opts.outputColumn?.trim() || 'Hari Kerja (NETWORKDAYS)';
  const columns = dataset.columns.includes(outCol)
    ? [...dataset.columns]
    : [...dataset.columns, outCol];

  const startLetter = colIndexToLetter(columns.indexOf(startCol));
  const endLetter = colIndexToLetter(columns.indexOf(endCol));

  const cellFormulas: Record<string, string> = { ...(dataset.cellFormulas ?? {}) };
  const rows = dataset.rows.map((r, rIdx) => {
    const firstVal = String(r[columns[0]] ?? '').trim().toUpperCase();
    const isTotal =
      (dataset.hasTotalRow && rIdx === dataset.rows.length - 1) ||
      firstVal === 'TOTAL' ||
      firstVal === 'GRAND TOTAL';
    const excelRow = rIdx + 2;
    if (!isTotal) {
      cellFormulas[`${rIdx}:${outCol}`] = `=IFERROR(NETWORKDAYS(${startLetter}${excelRow},${endLetter}${excelRow}),0)`;
    } else {
      cellFormulas[`${rIdx}:${outCol}`] = `=AVERAGE(${colIndexToLetter(columns.indexOf(outCol))}2:${colIndexToLetter(columns.indexOf(outCol))}${excelRow - 1})`;
    }
    return { ...r, [outCol]: 0 };
  });

  const evaluated = evaluateDatasetFormulas({
    ...dataset,
    id: `workdays-${Date.now()}`,
    name: `${dataset.name} (Hari Kerja)`,
    columns,
    rows,
    cellFormulas,
    columnFormats: { ...(dataset.columnFormats ?? {}), [outCol]: 'number' },
    sourceType: 'computed-result',
  });
  evaluated.numericColumns = detectNumericColumns(evaluated);

  return {
    dataset: evaluated,
    detail: `Menambahkan kolom "${outCol}" dengan rumus Excel =NETWORKDAYS(${startCol}, ${endCol}) dan dihitung langsung untuk ${rows.length} baris.`,
  };
}

// ---------------------------------------------------------------------------
// 6. Configure Excel Features (Conditional Formatting, Validation, Named Range,
//    Freeze Panes, Sheet Protection, Excel Table, Number/Currency/Percent Format)
// ---------------------------------------------------------------------------

export interface ConfigureExcelFeaturesOptions {
  conditionalFormatRule?: Omit<ExcelConditionalRule, 'id'>;
  dataValidationRule?: ExcelDataValidationRule;
  namedRangeName?: string;
  namedRangeColumn?: string;
  freezePanes?: ExcelFreezePanes;
  protectSheet?: boolean;
  asExcelTable?: boolean;
  numberFormat?: { column: string; format: ExcelNumberFormat };
}

export function configureExcelFeatures(
  dataset: AiDataset,
  opts: ConfigureExcelFeaturesOptions
): { dataset: AiDataset; detail: string } {
  const next: AiDataset = {
    ...dataset,
    id: `excel-feat-${Date.now()}`,
    rows: dataset.rows.map((r) => ({ ...r })),
    conditionalFormatting: [...(dataset.conditionalFormatting ?? [])],
    dataValidations: [...(dataset.dataValidations ?? [])],
    namedRanges: [...(dataset.namedRanges ?? [])],
    columnFormats: { ...(dataset.columnFormats ?? {}) },
  };
  const applied: string[] = [];

  if (opts.conditionalFormatRule) {
    const col =
      resolveCol(next, opts.conditionalFormatRule.column) ??
      pickDefaultNumericColumn(next) ??
      next.columns[0];
    next.conditionalFormatting!.push({
      ...opts.conditionalFormatRule,
      id: `cf-${Date.now()}-${Math.random().toString(36).slice(2, 5)}`,
      column: col,
    });
    applied.push(`Conditional Formatting pada "${col}" (${opts.conditionalFormatRule.label})`);
  }

  if (opts.dataValidationRule) {
    const col =
      resolveCol(next, opts.dataValidationRule.column) ??
      pickDefaultCategoryColumn(next);
    let allowedValues = opts.dataValidationRule.allowedValues;
    if (opts.dataValidationRule.type === 'list' && (!allowedValues || allowedValues.length === 0)) {
      const uniq = Array.from(
        new Set(
          stripTotalRows(next)
            .map((r) => String(r[col] ?? '').trim())
            .filter(Boolean)
        )
      ).slice(0, 20);
      allowedValues = uniq.length > 0 ? uniq : ['Aktif', 'Nonaktif', 'Pending'];
    }
    next.dataValidations = next.dataValidations!.filter((v) => v.column !== col);
    next.dataValidations.push({
      ...opts.dataValidationRule,
      column: col,
      allowedValues,
    });
    applied.push(
      `Data Validation (${opts.dataValidationRule.type === 'list' ? `Dropdown: ${allowedValues?.slice(0, 4).join(', ')}` : opts.dataValidationRule.type}) pada "${col}"`
    );
  }

  if (opts.namedRangeName) {
    const cleanName = opts.namedRangeName.replace(/[^A-Za-z0-9_]/g, '_').replace(/^(\d)/, '_$1');
    const targetCol =
      resolveCol(next, opts.namedRangeColumn) ??
      pickDefaultNumericColumn(next) ??
      next.columns[0];
    const colIdx = Math.max(0, next.columns.indexOf(targetCol));
    const letter = colIndexToLetter(colIdx);
    const lastRow = Math.max(2, next.rows.length + 1 - (next.hasTotalRow ? 1 : 0));
    const nr: ExcelNamedRange = {
      name: cleanName,
      sheetName: sanitizeExcelSheetName(next.name, 'Data'),
      ref: `$${letter}$2:$${letter}$${lastRow}`,
      description: `Kolom ${targetCol}`,
    };
    next.namedRanges = next.namedRanges!.filter((x) => x.name.toLowerCase() !== cleanName.toLowerCase());
    next.namedRanges.push(nr);
    applied.push(`Named Range "${cleanName}" (${nr.ref})`);
  }

  if (opts.freezePanes) {
    next.freezePanes = opts.freezePanes;
    applied.push(
      `Freeze Panes (${opts.freezePanes.rows} baris header${opts.freezePanes.cols > 0 ? `, ${opts.freezePanes.cols} kolom kiri` : ''})`
    );
  }

  if (opts.protectSheet !== undefined) {
    next.sheetProtection = {
      enabled: opts.protectSheet,
      allowSort: true,
      allowAutoFilter: true,
      note: opts.protectSheet ? 'Sheet dikunci (read-only dengan izin filter & urutkan)' : 'Proteksi sheet dinonaktifkan',
    };
    applied.push(opts.protectSheet ? 'Sheet Protection aktif' : 'Sheet Protection dinonaktifkan');
  }

  if (opts.asExcelTable !== undefined) {
    next.asExcelTable = opts.asExcelTable;
    applied.push('Format Excel Table (AutoFilter & baris belang)');
  }

  if (opts.numberFormat) {
    const col =
      resolveCol(next, opts.numberFormat.column) ??
      pickDefaultNumericColumn(next) ??
      next.columns[0];
    next.columnFormats![col] = opts.numberFormat.format;
    applied.push(`Format sel "${col}" → ${opts.numberFormat.format.toUpperCase()}`);
  }

  const finalDataset =
    next.cellFormulas && Object.keys(next.cellFormulas).length > 0
      ? evaluateDatasetFormulas(next)
      : next;

  return {
    dataset: finalDataset,
    detail:
      applied.length > 0
        ? `Fitur Excel profesional diterapkan: ${applied.join('; ')}. Semua pengaturan akan ikut terbawa saat ekspor .xlsx.`
        : 'Pengaturan workbook Excel diperbarui.',
  };
}

// ---------------------------------------------------------------------------
// 7. Chart Builder (Bar / Line / Pie SVG Data Spec)
// ---------------------------------------------------------------------------

export function buildChartSpec(
  dataset: AiDataset,
  opts: {
    type?: 'bar' | 'line' | 'pie';
    title?: string;
    labelColumn?: string;
    valueColumn?: string;
  } = {}
): { dataset: AiDataset; chart: ExcelChartSpec; detail: string } {
  const labelCol = resolveCol(dataset, opts.labelColumn) ?? pickDefaultCategoryColumn(dataset);
  const valCol = resolveCol(dataset, opts.valueColumn) ?? pickDefaultNumericColumn(dataset);

  if (!valCol) {
    throw new Error('Tidak ditemukan kolom angka yang dapat divisualisasikan sebagai grafik.');
  }

  const baseRows = stripTotalRows(dataset);
  const grouped = new Map<string, number>();
  for (const r of baseRows) {
    const key = String(r[labelCol] ?? '(Kosong)').trim() || '(Kosong)';
    grouped.set(key, (grouped.get(key) ?? 0) + toNumber(r[valCol]));
  }

  const type = opts.type ?? 'bar';
  const entries = Array.from(grouped.entries()).map(([label, value]) => ({
    label,
    value: Math.round(value * 100) / 100,
  }));

  if (type !== 'line') {
    entries.sort((a, b) => b.value - a.value);
  }

  const chart: ExcelChartSpec = {
    type,
    title: opts.title?.trim() || `Grafik ${valCol} per ${labelCol}`,
    labelColumn: labelCol,
    valueColumn: valCol,
    data: entries.slice(0, 12),
  };

  const nextDataset: AiDataset = {
    ...dataset,
    chart,
  };

  return {
    dataset: nextDataset,
    chart,
    detail: `Grafik ${type.toUpperCase()} "${chart.title}" selesai dibuat untuk ${chart.data.length} kategori (${valCol}).`,
  };
}
