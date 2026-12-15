import {
  addTotalRow,
  detectNumericColumns,
  evaluateCondition,
  resolveColumnName,
  toNumber,
} from './excelEngine';
import { colIndexToLetter, evaluateDatasetFormulas } from './formulaEngine';
import type {
  AiDataset,
  AiUploadedFile,
  CellScalar,
  ExcelNumberFormat,
  FilterCondition,
} from './types';

function stripTotalRows(ds: AiDataset): Array<Record<string, CellScalar>> {
  const firstCol = ds.columns[0];
  return ds.rows.filter((r, idx) => {
    if (ds.hasTotalRow && idx === ds.rows.length - 1) return false;
    const v = String(r[firstCol] ?? '').trim().toUpperCase();
    return v !== 'TOTAL' && v !== 'GRAND TOTAL';
  });
}

function isPercentageColumnName(name: string): boolean {
  return /\b(persentase|persen|kontribusi|proporsi|share|percentage|pct)\b|%/i.test(name);
}

type ColumnRole =
  | { kind: 'percent'; label: string }
  | { kind: 'count'; label: string }
  | { kind: 'agg'; label: string; agg: 'SUM' | 'AVG' | 'MAX' | 'MIN'; targetHint: string }
  | { kind: 'direct'; label: string; sourceHint: string };

function classifyRequestedColumn(rawCol: string, sourceColumns: string[]): ColumnRole {
  const label = rawCol.trim();

  if (isPercentageColumnName(label)) {
    return { kind: 'percent', label };
  }

  // Exact existing column in source dataset (unless it explicitly says "Total Qty" when source only has "Qty" / "ITR Qty")
  const exactInSource = sourceColumns.find((c) => c.toLowerCase() === label.toLowerCase());
  if (exactInSource && !/^(total|jumlah|rata-rata|avg|average|maks|max|min)\s+/i.test(label)) {
    return { kind: 'direct', label, sourceHint: exactInSource };
  }

  if (/^(jumlah\s+baris|jumlah\s+data|count|banyaknya\s+data|frekuensi)$/i.test(label)) {
    return { kind: 'count', label };
  }

  const aggMatch = label.match(
    /^(total|jumlah|sum|rata-rata|rata\s*rata|avg|average|maksimum|maks|max|minimum|min)\s+(.+)$/i
  );
  if (aggMatch) {
    const kw = aggMatch[1].toLowerCase();
    const rest = aggMatch[2].trim();
    const agg: 'SUM' | 'AVG' | 'MAX' | 'MIN' =
      kw.startsWith('rata') || kw === 'avg' || kw === 'average'
        ? 'AVG'
        : kw.startsWith('mak') || kw === 'max'
          ? 'MAX'
          : kw.startsWith('min')
            ? 'MIN'
            : 'SUM';
    return { kind: 'agg', label, agg, targetHint: rest };
  }

  return { kind: 'direct', label, sourceHint: label };
}

function resolveMetricColumn(
  ds: AiDataset,
  hint: string,
  excludeCols: string[]
): string | null {
  const numCols = detectNumericColumns(ds).filter((c) => !excludeCols.includes(c));
  const resolved = resolveColumnName(hint, ds.columns);
  if (resolved && !excludeCols.includes(resolved) && numCols.includes(resolved)) {
    return resolved;
  }
  if (/^(qty|quantity|jumlah|kuantitas|stok|stock)$/i.test(hint.trim())) {
    const qtyHit =
      numCols.find((c) => /\b(itr\s*qty|^qty$|quantity|total\s*qty|stok|stock)\b/i.test(c)) ??
      numCols.find((c) => /qty|quantity|jumlah|stok/i.test(c) && !/jumlah baris|count/i.test(c));
    if (qtyHit) return qtyHit;
  }
  return resolved && !excludeCols.includes(resolved) ? resolved : numCols[0] ?? null;
}

/**
 * Builds a table containing EXACTLY the columns requested by the user in the EXACT order requested.
 * Never injects unrequested columns (no auto Jumlah Baris, no auto Persentase, no auto TOTAL, no auto Chart).
 */
export function buildCustomTableExact(
  input: AiDataset,
  requestedColumns: string[],
  opts?: {
    filters?: FilterCondition[];
    groupByHints?: string[];
    includeTotalRow?: boolean;
    forceGrouped?: boolean;
  }
): {
  dataset: AiDataset;
  detail: string;
} {
  const cleanRequested = requestedColumns
    .map((c) => c.trim())
    .filter((c, i, arr) => c.length > 0 && arr.findIndex((x) => x.toLowerCase() === c.toLowerCase()) === i);

  if (cleanRequested.length === 0) {
    throw new Error('Tidak ada nama kolom yang ditentukan untuk pembuatan tabel.');
  }

  let workingRows = stripTotalRows(input);
  if (opts?.filters && opts.filters.length > 0) {
    for (const cond of opts.filters) {
      const col = resolveColumnName(cond.column, input.columns);
      if (col) {
        workingRows = workingRows.filter((r) => evaluateCondition(r[col], cond.operator, cond.value));
      }
    }
  }

  const roles = cleanRequested.map((c) => classifyRequestedColumn(c, input.columns));
  const numColsSet = new Set(detectNumericColumns(input));

  const hasExplicitAggOrPct = roles.some(
    (r) => r.kind === 'agg' || r.kind === 'percent' || r.kind === 'count'
  );

  // Also treat "Buat tabel berdasarkan Brand dan Qty" (forceGrouped or groupByHints + numeric column) as grouped sum!
  const shouldGroup =
    hasExplicitAggOrPct ||
    Boolean(opts?.forceGrouped) ||
    Boolean(
      opts?.groupByHints &&
        opts.groupByHints.length > 0 &&
        roles.some((r) => {
          if (r.kind !== 'direct') return false;
          const resolved = resolveColumnName(r.sourceHint, input.columns);
          return Boolean(resolved && numColsSet.has(resolved));
        })
    );

  if (!shouldGroup) {
    // Pure exact row-level projection in exact requested order
    const colMap = cleanRequested.map((req) => ({
      outName: req,
      srcCol: resolveColumnName(req, input.columns),
    }));

    const rows = workingRows.map((r) => {
      const out: Record<string, CellScalar> = {};
      for (const m of colMap) {
        out[m.outName] = m.srcCol ? (r[m.srcCol] ?? '') : '';
      }
      return out;
    });

    const outDataset: AiDataset = {
      id: `res-exact-${Date.now()}`,
      name: `Tabel ${cleanRequested.join(', ')}`,
      columns: [...cleanRequested],
      rows,
      sourceType: 'computed-result',
    };
    outDataset.numericColumns = detectNumericColumns(outDataset);

    const finalDs = opts?.includeTotalRow ? addTotalRow(outDataset).dataset : outDataset;
    return {
      dataset: finalDs,
      detail: `Membuat tabel tepat ${cleanRequested.length} kolom (${cleanRequested.join(', ')}) sesuai urutan perintah (${rows.length} baris).`,
    };
  }

  // Grouped exact table: identify dimension columns vs metric columns
  const dimSpecs: Array<{ outName: string; srcCol: string }> = [];
  const aggSpecs: Array<{
    outName: string;
    agg: 'SUM' | 'AVG' | 'MAX' | 'MIN' | 'COUNT';
    srcCol: string | null;
  }> = [];
  const pctCols: string[] = [];

  for (const role of roles) {
    if (role.kind === 'percent') {
      pctCols.push(role.label);
    } else if (role.kind === 'count') {
      aggSpecs.push({ outName: role.label, agg: 'COUNT', srcCol: null });
    } else if (role.kind === 'agg') {
      const src = resolveMetricColumn(
        input,
        role.targetHint,
        dimSpecs.map((d) => d.srcCol)
      );
      aggSpecs.push({ outName: role.label, agg: role.agg, srcCol: src });
    } else {
      const resolved = resolveColumnName(role.sourceHint, input.columns);
      const isGroupHint = opts?.groupByHints?.some(
        (g) =>
          g.toLowerCase() === role.label.toLowerCase() ||
          (resolved && resolveColumnName(g, input.columns) === resolved)
      );
      const isNumericMetric =
        !isGroupHint &&
        Boolean(resolved && numColsSet.has(resolved)) &&
        (dimSpecs.length > 0 ||
          roles.some(
            (other) =>
              other.kind === 'direct' &&
              other !== role &&
              !numColsSet.has(resolveColumnName(other.sourceHint, input.columns) ?? '')
          ));

      if (isNumericMetric) {
        aggSpecs.push({ outName: role.label, agg: 'SUM', srcCol: resolved });
      } else if (resolved) {
        dimSpecs.push({ outName: role.label, srcCol: resolved });
      } else {
        // Fallback: if user named a column not in source, keep as empty direct column so exact column count & name still match
        dimSpecs.push({ outName: role.label, srcCol: role.label });
      }
    }
  }

  // If user only named numeric/percent columns with no dimension, fall back to grouping by first text col? No — keep exact columns!
  if (dimSpecs.length === 0) {
    const firstDim = input.columns.find((c) => !numColsSet.has(c)) ?? input.columns[0];
    dimSpecs.push({ outName: '__implicit__', srcCol: firstDim });
  }

  interface Bucket {
    dims: Record<string, string>;
    count: number;
    sums: Record<string, number>;
    maxs: Record<string, number>;
    mins: Record<string, number>;
  }

  const buckets = new Map<string, Bucket>();
  for (const row of workingRows) {
    const keyParts = dimSpecs.map((d) => String(row[d.srcCol] ?? '').trim() || '(Kosong)');
    const compositeKey = keyParts.join(' || ');
    let b = buckets.get(compositeKey);
    if (!b) {
      const dims: Record<string, string> = {};
      dimSpecs.forEach((d, idx) => {
        dims[d.outName] = keyParts[idx];
      });
      const sums: Record<string, number> = {};
      const maxs: Record<string, number> = {};
      const mins: Record<string, number> = {};
      for (const a of aggSpecs) {
        sums[a.outName] = 0;
        maxs[a.outName] = -Infinity;
        mins[a.outName] = Infinity;
      }
      b = { dims, count: 0, sums, maxs, mins };
      buckets.set(compositeKey, b);
    }
    b.count += 1;
    for (const a of aggSpecs) {
      if (a.agg === 'COUNT' || !a.srcCol) continue;
      const n = toNumber(row[a.srcCol]);
      b.sums[a.outName] += n;
      if (n > b.maxs[a.outName]) b.maxs[a.outName] = n;
      if (n < b.mins[a.outName]) b.mins[a.outName] = n;
    }
  }

  const rows: Array<Record<string, CellScalar>> = Array.from(buckets.values()).map((b) => {
    const out: Record<string, CellScalar> = {};
    for (const col of cleanRequested) {
      const d = dimSpecs.find((x) => x.outName === col);
      if (d) {
        out[col] = b.dims[col] ?? '';
        continue;
      }
      const a = aggSpecs.find((x) => x.outName === col);
      if (a) {
        let val = 0;
        if (a.agg === 'COUNT') val = b.count;
        else if (a.agg === 'SUM') val = b.sums[col];
        else if (a.agg === 'AVG') val = b.count > 0 ? b.sums[col] / b.count : 0;
        else if (a.agg === 'MAX') val = b.maxs[col] === -Infinity ? 0 : b.maxs[col];
        else if (a.agg === 'MIN') val = b.mins[col] === Infinity ? 0 : b.mins[col];
        out[col] = Math.round(val * 100) / 100;
        continue;
      }
      if (pctCols.includes(col)) {
        out[col] = 0;
        continue;
      }
      out[col] = '';
    }
    return out;
  });

  // Sort stably by first numeric metric descending if grouped (unless user adds an explicit sort step after)
  const primaryMetricCol = aggSpecs[0]?.outName;
  if (primaryMetricCol) {
    rows.sort((a, b) => toNumber(b[primaryMetricCol]) - toNumber(a[primaryMetricCol]));
  }

  const cellFormulas: Record<string, string> = {};
  const columnFormats: Record<string, ExcelNumberFormat> = {};
  const numericCols: string[] = [];

  for (const a of aggSpecs) {
    numericCols.push(a.outName);
    columnFormats[a.outName] = /harga|biaya|nilai|rp|amount/i.test(a.outName) ? 'currency' : 'number';
  }

  // Wire live HyperFormula Excel formulas for any explicitly requested Percentage column(s)
  if (pctCols.length > 0 && primaryMetricCol && rows.length > 0) {
    const metricColIdx = cleanRequested.indexOf(primaryMetricCol);
    const metricLetter = colIndexToLetter(Math.max(0, metricColIdx));
    const lastDataExcelRow = rows.length + 1;
    const totalExcelRow = rows.length + 2;

    for (const pCol of pctCols) {
      numericCols.push(pCol);
      columnFormats[pCol] = 'percent';
      rows.forEach((_r, rIdx) => {
        const excelRow = rIdx + 2;
        if (opts?.includeTotalRow) {
          cellFormulas[`${rIdx}:${pCol}`] = `=IFERROR(${metricLetter}${excelRow}/$${metricLetter}$${totalExcelRow},0)`;
        } else {
          cellFormulas[`${rIdx}:${pCol}`] = `=IFERROR(${metricLetter}${excelRow}/SUM($${metricLetter}$2:$${metricLetter}$${lastDataExcelRow}),0)`;
        }
      });
    }
  }

  // Optional bottom TOTAL row ONLY when explicitly requested
  if (opts?.includeTotalRow && rows.length > 0) {
    const totalIdx = rows.length;
    const totalRow: Record<string, CellScalar> = {};
    cleanRequested.forEach((col, cIdx) => {
      if (cIdx === 0) {
        totalRow[col] = 'TOTAL';
      } else if (pctCols.includes(col)) {
        const letter = colIndexToLetter(cIdx);
        cellFormulas[`${totalIdx}:${col}`] = `=SUM(${letter}2:${letter}${totalIdx + 1})`;
        totalRow[col] = 1;
      } else if (numericCols.includes(col)) {
        const letter = colIndexToLetter(cIdx);
        cellFormulas[`${totalIdx}:${col}`] = `=SUM(${letter}2:${letter}${totalIdx + 1})`;
        totalRow[col] = 0;
      } else {
        totalRow[col] = '';
      }
    });
    rows.push(totalRow);
  }

  const rawDataset: AiDataset = {
    id: `res-custom-${Date.now()}`,
    name: `Tabel ${cleanRequested.join(', ')}`,
    columns: [...cleanRequested],
    rows,
    numericColumns: numericCols,
    hasTotalRow: Boolean(opts?.includeTotalRow),
    cellFormulas: Object.keys(cellFormulas).length > 0 ? cellFormulas : undefined,
    columnFormats: Object.keys(columnFormats).length > 0 ? columnFormats : undefined,
    sourceType: 'computed-result',
  };

  const finalDataset =
    rawDataset.cellFormulas && Object.keys(rawDataset.cellFormulas).length > 0
      ? evaluateDatasetFormulas(rawDataset)
      : rawDataset;

  return {
    dataset: finalDataset,
    detail: `Membuat tabel tepat ${cleanRequested.length} kolom (${cleanRequested.join(', ')}) sesuai instruksi (${rows.length} baris).`,
  };
}

/**
 * Adds a live-formula Percentage column to an EXISTING dataset in-place without rebuilding or adding other columns.
 * Used for iterative follow-up commands like: "Tambahkan persentase".
 */
export function addPercentageColumnInPlace(
  input: AiDataset,
  opts?: { outputColumn?: string; targetMetricColumn?: string }
): {
  dataset: AiDataset;
  detail: string;
} {
  const pctColName = opts?.outputColumn?.trim() || 'Persentase';
  const numCols = detectNumericColumns(input);

  const metricCol =
    (opts?.targetMetricColumn ? resolveColumnName(opts.targetMetricColumn, input.columns) : null) ??
    numCols.find((c) => /qty|quantity|total|nilai|harga|amount|stok/i.test(c) && !isPercentageColumnName(c) && !/jumlah baris|count/i.test(c)) ??
    numCols.find((c) => !isPercentageColumnName(c)) ??
    null;

  if (!metricCol) {
    throw new Error('Tidak ditemukan kolom angka pada tabel aktif untuk dihitung persentasenya.');
  }

  const columns = input.columns.includes(pctColName)
    ? [...input.columns]
    : [...input.columns, pctColName];
  const metricIdx = columns.indexOf(metricCol);
  const metricLetter = colIndexToLetter(Math.max(0, metricIdx));
  const pctIdx = columns.indexOf(pctColName);
  const pctLetter = colIndexToLetter(Math.max(0, pctIdx));

  const hasTotal = Boolean(input.hasTotalRow && input.rows.length > 0);
  const dataRowCount = hasTotal ? input.rows.length - 1 : input.rows.length;
  const lastDataExcelRow = dataRowCount + 1;
  const totalExcelRow = dataRowCount + 2;

  const cellFormulas: Record<string, string> = { ...(input.cellFormulas ?? {}) };
  const rows = input.rows.map((r, rIdx) => {
    const excelRow = rIdx + 2;
    if (hasTotal && rIdx === input.rows.length - 1) {
      cellFormulas[`${rIdx}:${pctColName}`] = `=SUM(${pctLetter}2:${pctLetter}${lastDataExcelRow})`;
      return { ...r, [pctColName]: 1 };
    }
    if (hasTotal) {
      cellFormulas[`${rIdx}:${pctColName}`] = `=IFERROR(${metricLetter}${excelRow}/$${metricLetter}$${totalExcelRow},0)`;
    } else {
      cellFormulas[`${rIdx}:${pctColName}`] = `=IFERROR(${metricLetter}${excelRow}/SUM($${metricLetter}$2:$${metricLetter}$${lastDataExcelRow}),0)`;
    }
    return { ...r, [pctColName]: 0 };
  });

  const columnFormats: Record<string, ExcelNumberFormat> = {
    ...(input.columnFormats ?? {}),
    [pctColName]: 'percent',
  };
  const nextNumeric = numCols.includes(pctColName) ? numCols : [...numCols, pctColName];

  const evaluated = evaluateDatasetFormulas({
    ...input,
    id: `res-pct-${Date.now()}`,
    columns,
    rows,
    numericColumns: nextNumeric,
    cellFormulas,
    columnFormats,
  });

  return {
    dataset: evaluated,
    detail: `Menambahkan kolom "${pctColName}" berbasis rumus Excel aktif dari kolom "${metricCol}" pada tabel yang sama.`,
  };
}

/**
 * Strictly projects & reorders a dataset to match an exact ordered list of columns.
 */
export function projectExactColumns(
  input: AiDataset,
  requestedColumns: string[]
): {
  dataset: AiDataset;
  removedColumns: string[];
  detail: string;
} {
  const cleanRequested = requestedColumns.map((c) => c.trim()).filter(Boolean);
  const mapping = cleanRequested.map((req) => ({
    outName: req,
    srcCol: resolveColumnName(req, input.columns),
  }));

  const usedSrc = new Set(mapping.map((m) => m.srcCol).filter((x): x is string => Boolean(x)));
  const removedColumns = input.columns.filter((c) => !usedSrc.has(c));

  const nextFormulas: Record<string, string> = {};
  const nextFormats: Record<string, ExcelNumberFormat> = {};
  const rows = input.rows.map((r, rIdx) => {
    const out: Record<string, CellScalar> = {};
    for (const m of mapping) {
      out[m.outName] = m.srcCol ? (r[m.srcCol] ?? '') : '';
      if (m.srcCol && input.cellFormulas?.[`${rIdx}:${m.srcCol}`]) {
        nextFormulas[`${rIdx}:${m.outName}`] = input.cellFormulas[`${rIdx}:${m.srcCol}`];
      }
    }
    return out;
  });

  for (const m of mapping) {
    if (m.srcCol && input.columnFormats?.[m.srcCol]) {
      nextFormats[m.outName] = input.columnFormats[m.srcCol];
    }
  }

  const nextDataset: AiDataset = {
    ...input,
    id: `res-proj-${Date.now()}`,
    columns: cleanRequested,
    rows,
    cellFormulas: Object.keys(nextFormulas).length > 0 ? nextFormulas : undefined,
    columnFormats: Object.keys(nextFormats).length > 0 ? nextFormats : undefined,
  };
  nextDataset.numericColumns = detectNumericColumns(nextDataset);

  return {
    dataset: nextDataset,
    removedColumns,
    detail: `Menyelaraskan tabel tepat ke ${cleanRequested.length} kolom (${cleanRequested.join(', ')}) sesuai instruksi.`,
  };
}

/**
 * Maps source data onto an uploaded example Excel file's exact columns, order, and visual ExcelStyleTemplate
 * so both the preview and downloaded .xlsx faithfully follow the uploaded example.
 */
export function applyUploadedExampleFormat(
  sourceDataset: AiDataset,
  exampleFile: AiUploadedFile
): {
  dataset: AiDataset;
  detail: string;
} {
  const tpl = exampleFile.excelStyleTemplate;
  const targetColumns = tpl?.columns ?? exampleFile.dataset?.columns ?? [];
  if (targetColumns.length === 0) {
    throw new Error(`File contoh "${exampleFile.name}" tidak memiliki struktur kolom yang dapat diikuti.`);
  }

  const built = buildCustomTableExact(sourceDataset, targetColumns, {
    includeTotalRow: Boolean(tpl?.hasTotalRow ?? exampleFile.dataset?.hasTotalRow),
  });

  const styledDataset: AiDataset = {
    ...built.dataset,
    id: `res-example-${Date.now()}`,
    name: `${sourceDataset.name} (Format ${exampleFile.name.replace(/\.[^.]+$/, '')})`,
    exampleStyleTemplate: tpl,
    freezePanes: tpl?.freezePanes ?? built.dataset.freezePanes,
  };

  const styleHighlights: string[] = [`${targetColumns.length} kolom (${targetColumns.join(', ')})`];
  if (tpl?.titleRows && tpl.titleRows.length > 0) styleHighlights.push('judul & sel gabungan');
  if (tpl?.headerStyle?.fillColor) styleHighlights.push('warna header');
  if (tpl?.headerStyle?.fontName) styleHighlights.push(`font ${tpl.headerStyle.fontName}`);
  if (tpl?.columnWidths) styleHighlights.push('lebar kolom');
  if (tpl?.columnNumFmts) styleHighlights.push('format angka/tanggal');

  return {
    dataset: styledDataset,
    detail: `Menyusun hasil mengikuti contoh "${exampleFile.name}": ${styleHighlights.join(', ')}.`,
  };
}

/**
 * Removes one or more explicitly excluded columns from a dataset cleanly
 * (e.g. "Jangan masukkan kolom nama supplier", "Hapus kolom Status").
 */
export function excludeColumnsExact(
  input: AiDataset,
  excludedColumnHints: string[]
): {
  dataset: AiDataset;
  removedColumns: string[];
  notFoundColumns: string[];
  detail: string;
} {
  const cleanHints = excludedColumnHints.map((c) => c.trim()).filter(Boolean);
  if (cleanHints.length === 0) {
    return {
      dataset: input,
      removedColumns: [],
      notFoundColumns: [],
      detail: 'Tidak ada kolom yang dikecualikan.',
    };
  }

  const norm = (s: string) => s.toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim();
  const toRemove = new Set<string>();
  const notFoundColumns: string[] = [];

  for (const hint of cleanHints) {
    const resolved = resolveColumnName(hint, input.columns);
    if (resolved) {
      toRemove.add(resolved);
      continue;
    }
    const nh = norm(hint);
    const partial = input.columns.filter((c) => {
      const nc = norm(c);
      return nc.includes(nh) || (nh.length >= 4 && nh.includes(nc));
    });
    if (partial.length > 0) {
      partial.forEach((c) => toRemove.add(c));
    } else {
      notFoundColumns.push(hint);
    }
  }

  const remainingCols = input.columns.filter((c) => !toRemove.has(c));
  if (remainingCols.length === 0) {
    throw new Error('Tidak dapat menghapus semua kolom tabel; minimal harus tersisa 1 kolom.');
  }

  const removedColumns = input.columns.filter((c) => toRemove.has(c));
  const projected = projectExactColumns(input, remainingCols);

  const detailParts: string[] = [];
  if (removedColumns.length > 0) {
    detailParts.push(`Menghapus kolom sesuai instruksi: ${removedColumns.join(', ')}.`);
  }
  if (notFoundColumns.length > 0) {
    detailParts.push(
      `Kolom "${notFoundColumns.join(', ')}" tidak ditemukan pada tabel (sudah tidak ada di hasil).`
    );
  }

  return {
    dataset: {
      ...projected.dataset,
      name: input.name,
    },
    removedColumns,
    notFoundColumns,
    detail: detailParts.join(' '),
  };
}

