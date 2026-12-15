import { alignColumnsAcrossDatasets } from './columnMatcher';
import {
  describeDateFormatStyle,
  evaluateDateCondition,
  formatDateValue,
  isDatasetDateColumn,
  parseDmyFlexibleDate,
  type AiDateFormatStyle,
} from './dateParser';
import type {
  AiDataset,
  CellScalar,
  ColumnMatchReportItem,
  ConditionalRule,
  FilterCondition,
  FilterOperator,
} from './types';

function normCol(value: string): string {
  return value.toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim();
}

export function toNumber(val: CellScalar | undefined): number {
  if (typeof val === 'number') return Number.isFinite(val) ? val : 0;
  if (val === undefined || val === null) return 0;
  const cleaned = String(val).trim();
  if (!cleaned) return 0;
  // Handle Indonesian/European thousands (1.234.567 or 1.234,56) vs decimals safely
  if (/^-?\d{1,3}(\.\d{3})+(,\d+)?$/.test(cleaned)) {
    const normalized = cleaned.replace(/\./g, '').replace(',', '.');
    const n = Number(normalized);
    return Number.isFinite(n) ? n : 0;
  }
  // Handle Indonesian decimal comma without thousands (e.g. 42,54)
  if (/^-?\d+,\d{1,2}$/.test(cleaned)) {
    const n = Number(cleaned.replace(',', '.'));
    return Number.isFinite(n) ? n : 0;
  }
  const normalized = cleaned.replace(/,/g, '');
  const n = Number(normalized);
  return Number.isFinite(n) ? n : 0;
}

export function isNumericLike(val: CellScalar | undefined): boolean {
  if (typeof val === 'number') return Number.isFinite(val);
  if (val === undefined || val === null) return false;
  const s = String(val).trim();
  if (!s) return false;
  // Reject dot-separated dates (DD.MM.YY / DD.MM.YYYY) and version codes; accept only valid numbers
  return (
    /^-?\d+(\.\d+)?$/.test(s) ||
    /^-?\d+,\d{1,2}$/.test(s) ||
    /^-?\d{1,3}(,\d{3})+(\.\d+)?$/.test(s) ||
    /^-?\d{1,3}(\.\d{3})+(,\d+)?$/.test(s)
  );
}

export function detectNumericColumns(dataset: AiDataset): string[] {
  if (dataset.numericColumns && dataset.numericColumns.length > 0) {
    return dataset.numericColumns.filter((c) => dataset.columns.includes(c));
  }
  const detected: string[] = [];
  for (const col of dataset.columns) {
    const lower = col.toLowerCase();
    // Skip ID / document code columns even if digits-only
    if (
      /\b(no|number|nomor|kode|code|phone|telp|awb|po gps|so yuna|do yuna|grpo|itr number|to number|tin number|document number|date|tanggal|time|jam)\b/i.test(
        lower
      ) &&
      !/qty|quantity|jumlah|total|pcs|items|amount|nilai|harga|sqm|staff|selisih|persen/i.test(lower)
    ) {
      continue;
    }
    const sample = dataset.rows.slice(0, 60).map((r) => r[col]).filter((v) => v !== '' && v !== undefined);
    if (sample.length === 0) continue;
    const numericHits = sample.filter((v) => isNumericLike(v)).length;
    if (numericHits / sample.length >= 0.75) {
      detected.push(col);
    }
  }
  return detected;
}

/**
 * Resolves a fuzzy column name (e.g., "kode barang", "qty", "brand", "toko") against dataset columns.
 */
export function resolveColumnName(
  requested: string | undefined,
  columns: string[],
  fallbackKeywords: string[] = []
): string | null {
  if (columns.length === 0) return null;

  const tryMatch = (query: string): string | null => {
    const normQ = normCol(query);
    if (!normQ) return null;

    // 1. Exact case-insensitive match
    const exact = columns.find((c) => normCol(c) === normQ);
    if (exact) return exact;

    // 2. Semantic synonyms (Indonesian <-> SAP/Warehouse columns)
    const synonymMap: Array<{ triggers: string[]; targets: string[] }> = [
      {
        triggers: ['kode barang', 'sku', 'item code', 'product code', 'kode item', 'kode produk', 'kode'],
        targets: ['kode barang', 'sku', 'item code', 'product code', 'itr number', 'document number', 'po gps', 'so yuna', 'warehouse code', 'store code'],
      },
      {
        triggers: ['brand', 'merek', 'merk'],
        targets: ['brand', 'delivery brand'],
      },
      {
        triggers: ['store', 'store name', 'toko', 'gudang', 'warehouse', 'cabang'],
        targets: ['store name', 'warehouse name', 'to warehouse', 'to wh', 'from warehouse', 'from wh', 'store code', 'warehouse code'],
      },
      {
        triggers: ['qty', 'quantity', 'jumlah', 'kuantitas', 'total qty'],
        targets: ['itr qty', 'total quantity', 'to qty', 'tout qty', 'tin qty', 'po qty', 'so qty', 'do qty', 'grpo qty', 'qty', 'quantity', 'jumlah'],
      },
      {
        triggers: ['status', 'keadaan'],
        targets: ['status', 'itr status', 'document status', 'po status', 'so status', 'do status', 'grpo status'],
      },
      {
        triggers: ['itr', 'itr number', 'nomor itr', 'no itr'],
        targets: ['itr number', 'document number'],
      },
      {
        triggers: ['so', 'so yuna', 'nomor so', 'no so'],
        targets: ['so yuna', 'document number'],
      },
      {
        triggers: ['po', 'po gps', 'nomor po'],
        targets: ['po gps'],
      },
      {
        triggers: ['tanggal', 'date', 'tgl', 'bulan', 'month', 'tahun', 'year'],
        targets: ['itr date', 'date', 'tanggal', 'posting date', 'po date', 'so date', 'to date', 'tout date', 'tin date', 'date copy', 'open store'],
      },
      {
        triggers: ['kota', 'city'],
        targets: ['city', 'kota'],
      },
      {
        triggers: ['channel', 'kanal'],
        targets: ['channel'],
      },
    ];

    for (const group of synonymMap) {
      if (group.triggers.some((t) => normQ === t || normQ.includes(t))) {
        // Prefer exact match across all synonym targets first (e.g. "ITR Status" / "PO Status" before "TO Status Cancel")
        for (const target of group.targets) {
          const exactHit = columns.find((c) => normCol(c) === target);
          if (exactHit) return exactHit;
        }
        // Fallback to partial match, avoiding "cancel" columns when searching generic "status"
        const isGenericStatus = group.triggers.includes('status') && !/cancel|batal/i.test(normQ);
        for (const target of group.targets) {
          const partialHit = columns.find(
            (c) => normCol(c).includes(target) && (!isGenericStatus || !/cancel/i.test(c))
          );
          if (partialHit) return partialHit;
        }
      }
    }

    // 3. Substring match
    const partial = columns.find((c) => normCol(c).includes(normQ) || normQ.includes(normCol(c)));
    if (partial) return partial;

    return null;
  };

  if (requested) {
    const matched = tryMatch(requested);
    if (matched) return matched;
  }

  for (const kw of fallbackKeywords) {
    const matched = tryMatch(kw);
    if (matched) return matched;
  }

  return null;
}

export function findCommonKeyColumn(leftCols: string[], rightCols: string[], preferred?: string): {
  leftKey: string;
  rightKey: string;
} {
  if (preferred) {
    const l = resolveColumnName(preferred, leftCols);
    const r = resolveColumnName(preferred, rightCols);
    if (l && r) return { leftKey: l, rightKey: r };
  }

  const priorityKeys = [
    'ITR Number',
    'Document Number',
    'SO YUNA',
    'PO GPS',
    'Kode Barang',
    'SKU',
    'Item Code',
    'Warehouse Code',
    'Store Name',
    'Warehouse Name',
    'TO Number',
    'Brand',
  ];

  for (const candidate of priorityKeys) {
    const l = resolveColumnName(candidate, leftCols);
    const r = resolveColumnName(candidate, rightCols);
    if (l && r) return { leftKey: l, rightKey: r };
  }

  // Exact matching column name other than "No"
  for (const lc of leftCols) {
    if (normCol(lc) === 'no' || normCol(lc) === 'row no') continue;
    const rc = rightCols.find((c) => normCol(c) === normCol(lc));
    if (rc) return { leftKey: lc, rightKey: rc };
  }

  return {
    leftKey: leftCols[0] ?? 'Kolom 1',
    rightKey: rightCols[0] ?? 'Kolom 1',
  };
}

function stripExistingTotalRows(rows: Array<Record<string, CellScalar>>, columns: string[]) {
  if (rows.length === 0 || columns.length === 0) return rows;
  const firstCol = columns[0];
  return rows.filter((r) => {
    const v = String(r[firstCol] ?? '').trim().toUpperCase();
    return v !== 'TOTAL' && v !== 'GRAND TOTAL';
  });
}

function isTotalRow(row: Record<string, CellScalar>, columns: string[]): boolean {
  const firstCol = columns[0];
  if (!firstCol) return false;
  const v = String(row[firstCol] ?? '').trim().toUpperCase();
  return v === 'TOTAL' || v === 'GRAND TOTAL';
}

export function evaluateCondition(
  cellValue: CellScalar | undefined,
  operator: FilterOperator,
  targetValue: string
): boolean {
  const strVal = String(cellValue ?? '').trim();
  const strTarget = targetValue.trim();

  if (operator === 'is_empty') {
    return strVal === '' || strVal.toLowerCase() === '(kosong)';
  }
  if (operator === 'is_not_empty') {
    return strVal !== '' && strVal.toLowerCase() !== '(kosong)';
  }

  // Natural Indonesian / English spelled-out date & DD.MM.YY (day left, month middle, year right) matching
  const dateEval = evaluateDateCondition(cellValue, operator, strTarget);
  if (dateEval !== null) {
    return dateEval;
  }

  if (operator === 'gt' || operator === 'gte' || operator === 'lt' || operator === 'lte') {
    const a = toNumber(cellValue);
    const b = toNumber(strTarget);
    if (operator === 'gt') return a > b;
    if (operator === 'gte') return a >= b;
    if (operator === 'lt') return a < b;
    return a <= b;
  }

  const lowerVal = strVal.toLowerCase();
  const lowerTarget = strTarget.toLowerCase();

  switch (operator) {
    case 'eq':
      return lowerVal === lowerTarget;
    case 'neq':
      return lowerVal !== lowerTarget;
    case 'contains':
      return lowerVal.includes(lowerTarget);
    case 'not_contains':
      return !lowerVal.includes(lowerTarget);
    default:
      return false;
  }
}

/**
 * 1. Merge / Append 2 or more datasets vertically with semantic cross-template column alignment
 */
export function mergeAppendTables(
  datasets: AiDataset[],
  includeSourceCol = true,
  learnedAliases: Array<{ from: string; to: string }> = []
): {
  dataset: AiDataset;
  columnMappings: ColumnMatchReportItem[];
  ambiguousNote?: string;
  detail: string;
} {
  if (datasets.length === 0) {
    throw new Error('Tidak ada sumber data untuk digabungkan.');
  }

  const alignment = alignColumnsAcrossDatasets(datasets, learnedAliases);
  const columns: string[] = [];
  if (includeSourceCol && datasets.length > 1) {
    columns.push('Sumber Data');
  }
  for (const col of alignment.unifiedColumns) {
    if (!columns.includes(col)) columns.push(col);
  }

  const mergedRows: Array<Record<string, CellScalar>> = [];
  for (const ds of datasets) {
    const cleanRows = stripExistingTotalRows(ds.rows, ds.columns);
    const colMap = alignment.canonicalByDatasetAndCol.get(ds.id);
    for (const row of cleanRows) {
      const out: Record<string, CellScalar> = {};
      if (includeSourceCol && datasets.length > 1) {
        out['Sumber Data'] = ds.name;
      }
      for (const col of columns) {
        if (col === 'Sumber Data') continue;
        out[col] = '';
      }
      for (const rawCol of ds.columns) {
        const finalCol = colMap?.get(rawCol) ?? rawCol;
        const val = row[rawCol];
        if (val !== undefined && val !== '') {
          out[finalCol] = val;
        }
      }
      mergedRows.push(out);
    }
  }

  const result: AiDataset = {
    id: `res-merge-${Date.now()}`,
    name: `Gabungan ${datasets.map((d) => d.name).join(' + ')}`,
    columns,
    rows: mergedRows,
    sourceType: 'computed-result',
  };
  result.numericColumns = detectNumericColumns(result);

  const semanticNote =
    alignment.matchReport.length > 0
      ? ` Pencocokan kolom otomatis: ${alignment.matchReport
          .slice(0, 4)
          .map((m) => `${m.originalColumn} → ${m.canonicalColumn}`)
          .join(', ')}.`
      : '';

  return {
    dataset: result,
    columnMappings: alignment.matchReport,
    ambiguousNote: alignment.ambiguousNote,
    detail: `Menggabungkan ${datasets.length} sumber data (${datasets.map((d) => `${d.name}: ${d.rows.length} baris`).join(', ')}) menjadi ${mergedRows.length} baris dan ${columns.length} kolom.${semanticNote}`,
  };
}

/**
 * 2. VLOOKUP / XLOOKUP / INDEX+MATCH join across two tables
 */
export function joinLookupTables(
  left: AiDataset,
  right: AiDataset,
  options?: {
    keyColumn?: string;
    rightKeyColumn?: string;
    lookupColumns?: string[];
    mode?: 'VLOOKUP' | 'XLOOKUP' | 'INDEX_MATCH';
  }
): {
  dataset: AiDataset;
  matchedCount: number;
  unmatchedCount: number;
  unmatchedDetails: string[];
  detail: string;
} {
  const mode = options?.mode ?? 'XLOOKUP';
  const common = findCommonKeyColumn(left.columns, right.columns, options?.keyColumn);
  const leftKey = options?.keyColumn
    ? resolveColumnName(options.keyColumn, left.columns) ?? common.leftKey
    : common.leftKey;
  const rightKey = options?.rightKeyColumn
    ? resolveColumnName(options.rightKeyColumn, right.columns) ?? common.rightKey
    : options?.keyColumn
      ? resolveColumnName(options.keyColumn, right.columns) ?? common.rightKey
      : common.rightKey;

  const rightCleanRows = stripExistingTotalRows(right.rows, right.columns);
  const rightIndex = new Map<string, Record<string, CellScalar>>();
  for (const r of rightCleanRows) {
    const k = String(r[rightKey] ?? '').trim().toLowerCase();
    if (k && !rightIndex.has(k)) {
      rightIndex.set(k, r);
    }
  }

  let colsToPull: string[] = [];
  if (options?.lookupColumns && options.lookupColumns.length > 0) {
    colsToPull = options.lookupColumns
      .map((c) => resolveColumnName(c, right.columns))
      .filter((c): c is string => Boolean(c) && c !== rightKey);
  }
  if (colsToPull.length === 0) {
    // Pull up to 6 informative columns from right table that aren't already identical in left
    const leftNorms = new Set(left.columns.map(normCol));
    const novel = right.columns.filter((c) => c !== rightKey && !leftNorms.has(normCol(c)));
    colsToPull = (novel.length > 0 ? novel : right.columns.filter((c) => c !== rightKey)).slice(0, 6);
  }

  const outputColumns = [...left.columns];
  const pullMap = colsToPull.map((rc) => {
    const outName = outputColumns.includes(rc) ? `${rc} (${right.name})` : rc;
    outputColumns.push(outName);
    return { rightCol: rc, outName };
  });
  outputColumns.push('Status Lookup');

  let matchedCount = 0;
  let unmatchedCount = 0;
  const unmatchedDetails: string[] = [];

  const leftCleanRows = stripExistingTotalRows(left.rows, left.columns);
  const outRows = leftCleanRows.map((row) => {
    const keyVal = String(row[leftKey] ?? '').trim();
    const match = keyVal ? rightIndex.get(keyVal.toLowerCase()) : undefined;
    const out: Record<string, CellScalar> = { ...row };
    if (match) {
      matchedCount += 1;
      for (const p of pullMap) {
        out[p.outName] = match[p.rightCol] ?? '';
      }
      out['Status Lookup'] = 'Cocok';
    } else {
      unmatchedCount += 1;
      for (const p of pullMap) {
        out[p.outName] = '';
      }
      out['Status Lookup'] = 'Tidak Ditemukan';
      if (unmatchedDetails.length < 10) {
        unmatchedDetails.push(`${leftKey} "${keyVal || '(kosong)'}" tidak ditemukan di ${right.name}`);
      }
    }
    return out;
  });

  const dataset: AiDataset = {
    id: `res-lookup-${Date.now()}`,
    name: `${mode} ${left.name} ← ${right.name}`,
    columns: outputColumns,
    rows: outRows,
    sourceType: 'computed-result',
  };
  dataset.numericColumns = detectNumericColumns(dataset);

  return {
    dataset,
    matchedCount,
    unmatchedCount,
    unmatchedDetails,
    detail: `Menjalankan ${mode} antara "${left.name}" (${leftKey}) dan "${right.name}" (${rightKey}): ${matchedCount} cocok, ${unmatchedCount} tidak ditemukan.`,
  };
}

/**
 * 3. SUM / SUMIF / SUMIFS / COUNTIF / COUNTIFS / GROUP BY aggregation
 */
export function groupAggregateTable(
  input: AiDataset,
  options: {
    groupBy?: string[];
    valueColumns?: string[];
    aggregation?: 'SUM' | 'SUMIF' | 'SUMIFS' | 'COUNTIF' | 'COUNTIFS' | 'AVG' | 'MAX' | 'MIN';
    filters?: FilterCondition[];
    includeRowCount?: boolean;
    includeCompanionCols?: boolean;
  }
): {
  dataset: AiDataset;
  detail: string;
} {
  const agg = options.aggregation ?? 'SUM';
  let workingRows = stripExistingTotalRows(input.rows, input.columns);

  // Apply SUMIF / SUMIFS / COUNTIF / COUNTIFS criteria filters first
  const appliedFilterNotes: string[] = [];
  if (options.filters && options.filters.length > 0) {
    for (const cond of options.filters) {
      const col = resolveColumnName(cond.column, input.columns);
      if (col) {
        workingRows = workingRows.filter((r) => evaluateCondition(r[col], cond.operator, cond.value));
        appliedFilterNotes.push(`${col} ${cond.operator} "${cond.value}"`);
      }
    }
  }

  // Resolve group-by columns (including virtual Month / Year buckets derived from DD.MM.YY dates)
  const groupCols: string[] = [];
  const virtualDateGroupExtractors = new Map<
    string,
    { sourceDateCol: string; mode: 'month_year' | 'year' }
  >();

  if (options.groupBy && options.groupBy.length > 0) {
    for (const g of options.groupBy) {
      const lowerG = g.trim().toLowerCase();
      const hasLiteralCol = input.columns.some((c) => normCol(c) === normCol(g));

      if (!hasLiteralCol && /^(bulan|month|bulan\s*(?:&|dan)\s*tahun|periode\s*bulan)$/i.test(lowerG)) {
        const srcDateCol =
          input.columns.find((c) => isDatasetDateColumn(c, workingRows)) ??
          resolveColumnName('Tanggal', input.columns);
        if (srcDateCol) {
          const outLabel = 'Bulan';
          if (!groupCols.includes(outLabel)) {
            groupCols.push(outLabel);
            virtualDateGroupExtractors.set(outLabel, {
              sourceDateCol: srcDateCol,
              mode: 'month_year',
            });
          }
          continue;
        }
      }

      if (!hasLiteralCol && /^(tahun|year)$/i.test(lowerG)) {
        const srcDateCol =
          input.columns.find((c) => isDatasetDateColumn(c, workingRows)) ??
          resolveColumnName('Tanggal', input.columns);
        if (srcDateCol) {
          const outLabel = 'Tahun';
          if (!groupCols.includes(outLabel)) {
            groupCols.push(outLabel);
            virtualDateGroupExtractors.set(outLabel, {
              sourceDateCol: srcDateCol,
              mode: 'year',
            });
          }
          continue;
        }
      }

      const resolved = resolveColumnName(g, input.columns);
      if (resolved && !groupCols.includes(resolved)) groupCols.push(resolved);
    }
  }
  if (groupCols.length === 0) {
    const detectedForGroup = new Set(detectNumericColumns(input));
    const autoGroup = resolveColumnName(undefined, input.columns, [
      'Brand',
      'Kode Barang',
      'Kategori',
      'Category',
      'Cabang',
      'Wilayah',
      'Region',
      'Customer',
      'Store Name',
      'Outlet',
      'Produk',
      'Product',
      'Nama Barang',
      'Sales',
      'Divisi',
      'Departemen',
      'ITR Number',
      'Status',
      'Warehouse Code',
    ]);
    if (autoGroup) {
      groupCols.push(autoGroup);
    } else {
      const firstTextCol = input.columns.find(
        (c) =>
          !detectedForGroup.has(c) &&
          !/^(no|no\.|#|row|nomor|id)$/i.test(c.trim()) &&
          !isDatasetDateColumn(c, workingRows)
      );
      if (firstTextCol) groupCols.push(firstTextCol);
      else if (input.columns[0]) groupCols.push(input.columns[0]);
    }
  }

  // Resolve numeric value columns to sum/avg/max/min
  const detectedNums = detectNumericColumns(input);
  let valCols: string[] = [];
  if (options.valueColumns && options.valueColumns.length > 0) {
    for (const vc of options.valueColumns) {
      // If user generically said "qty", pull all Qty columns if multiple exist, or best match
      if (/^(qty|quantity|jumlah)$/i.test(vc.trim())) {
        const allQtyCols = detectedNums.filter((c) => /qty|quantity|jumlah/i.test(c));
        if (allQtyCols.length > 0) {
          for (const qc of allQtyCols) {
            if (!valCols.includes(qc)) valCols.push(qc);
          }
          continue;
        }
      }
      const resolved = resolveColumnName(vc, input.columns);
      if (resolved && !groupCols.includes(resolved) && !valCols.includes(resolved)) {
        valCols.push(resolved);
      }
    }
  }
  if (valCols.length === 0) {
    const qtyNums = detectedNums.filter(
      (c) => !groupCols.includes(c) && /qty|quantity|jumlah|pcs|items|amount|stok|stock|harga/i.test(c)
    );
    valCols = (qtyNums.length > 0 ? qtyNums : detectedNums.filter((c) => !groupCols.includes(c))).slice(0, 5);
  }

  // Preserve descriptive companion column (e.g. Nama Barang / Description) when grouping by Kode Barang / SKU (unless disabled)
  const companionCols: string[] = [];
  if (options.includeCompanionCols !== false && groupCols.some((gc) => /kode barang|item code|sku|product code/i.test(gc))) {
    const descCol = input.columns.find(
      (c) => !groupCols.includes(c) && /nama barang|description|item name|product name/i.test(c)
    );
    if (descCol) companionCols.push(descCol);
  }

  interface Bucket {
    keys: Record<string, string>;
    companions: Record<string, string>;
    count: number;
    sums: Record<string, number>;
    maxs: Record<string, number>;
    mins: Record<string, number>;
  }

  const buckets = new Map<string, Bucket>();
  for (const row of workingRows) {
    const keyParts = groupCols.map((gc) => {
      const virt = virtualDateGroupExtractors.get(gc);
      if (virt) {
        const parsed = parseDmyFlexibleDate(row[virt.sourceDateCol]);
        if (!parsed) return '(Tanpa Tanggal)';
        return virt.mode === 'month_year' ? parsed.idMonthYear : String(parsed.year);
      }
      return String(row[gc] ?? '').trim() || '(Kosong)';
    });
    const compositeKey = keyParts.join(' || ');
    let bucket = buckets.get(compositeKey);
    if (!bucket) {
      const keysObj: Record<string, string> = {};
      groupCols.forEach((gc, i) => {
        keysObj[gc] = keyParts[i];
      });
      const compObj: Record<string, string> = {};
      for (const cc of companionCols) {
        compObj[cc] = String(row[cc] ?? '').trim();
      }
      const sumsObj: Record<string, number> = {};
      const maxsObj: Record<string, number> = {};
      const minsObj: Record<string, number> = {};
      for (const vc of valCols) {
        sumsObj[vc] = 0;
        maxsObj[vc] = -Infinity;
        minsObj[vc] = Infinity;
      }
      bucket = { keys: keysObj, companions: compObj, count: 0, sums: sumsObj, maxs: maxsObj, mins: minsObj };
      buckets.set(compositeKey, bucket);
    } else {
      for (const cc of companionCols) {
        if (!bucket.companions[cc] && row[cc]) {
          bucket.companions[cc] = String(row[cc]).trim();
        }
      }
    }
    bucket.count += 1;
    for (const vc of valCols) {
      const n = toNumber(row[vc]);
      bucket.sums[vc] += n;
      if (n > bucket.maxs[vc]) bucket.maxs[vc] = n;
      if (n < bucket.mins[vc]) bucket.mins[vc] = n;
    }
  }

  const isCountOnly = agg === 'COUNTIF' || agg === 'COUNTIFS';
  const showCountCol = isCountOnly || Boolean(options.includeRowCount);
  const countLabel = isCountOnly ? 'Jumlah Data (COUNT)' : 'Jumlah Baris';
  const valueOutputHeaders = isCountOnly
    ? []
    : valCols.map((vc) => {
        if (agg === 'AVG') return /^rata-rata\s+/i.test(vc) ? vc : `Rata-rata ${vc}`;
        if (agg === 'MAX') return /^maksimum\s+/i.test(vc) ? vc : `Maksimum ${vc}`;
        if (agg === 'MIN') return /^minimum\s+/i.test(vc) ? vc : `Minimum ${vc}`;
        return /^total\s+/i.test(vc) ? vc : `Total ${vc}`;
      });

  const outColumns = [
    ...groupCols,
    ...companionCols,
    ...(showCountCol ? [countLabel] : []),
    ...valueOutputHeaders,
  ];
  const outRows: Array<Record<string, CellScalar>> = Array.from(buckets.values()).map((b) => {
    const r: Record<string, CellScalar> = { ...b.keys, ...b.companions };
    if (showCountCol) r[countLabel] = b.count;
    if (!isCountOnly) {
      valCols.forEach((vc, idx) => {
        let raw = b.sums[vc];
        if (agg === 'AVG') raw = b.count > 0 ? b.sums[vc] / b.count : 0;
        else if (agg === 'MAX') raw = b.maxs[vc] === -Infinity ? 0 : b.maxs[vc];
        else if (agg === 'MIN') raw = b.mins[vc] === Infinity ? 0 : b.mins[vc];
        r[valueOutputHeaders[idx]] = Math.round(raw * 100) / 100;
      });
    }
    return r;
  });

  // Default sort descending by first metric so highest values are immediately visible
  const primarySortCol = valueOutputHeaders[0] ?? (showCountCol ? countLabel : outColumns[0]);
  if (primarySortCol && (valueOutputHeaders.includes(primarySortCol) || primarySortCol === countLabel)) {
    outRows.sort((a, b) => toNumber(b[primarySortCol]) - toNumber(a[primarySortCol]));
  }

  const dataset: AiDataset = {
    id: `res-group-${Date.now()}`,
    name: `${agg} per ${groupCols.join(' & ')}`,
    columns: outColumns,
    rows: outRows,
    numericColumns: [...(showCountCol ? [countLabel] : []), ...valueOutputHeaders],
    sourceType: 'computed-result',
  };

  const filterSuffix = appliedFilterNotes.length > 0 ? ` dengan kriteria (${appliedFilterNotes.join(' AND ')})` : '';
  return {
    dataset,
    detail: `Menjalankan ${agg} berdasarkan ${groupCols.join(', ')}${filterSuffix}: merangkum ${workingRows.length} baris menjadi ${outRows.length} kelompok.`,
  };
}

/**
 * 4. Remove duplicate rows (by key column(s) or full row)
 */
export function deduplicateTable(
  input: AiDataset,
  keyColumns?: string[]
): {
  dataset: AiDataset;
  removedCount: number;
  detail: string;
} {
  const cleanRows = stripExistingTotalRows(input.rows, input.columns);
  const resolvedKeys = (keyColumns ?? [])
    .map((k) => resolveColumnName(k, input.columns))
    .filter((k): k is string => Boolean(k));

  const seen = new Set<string>();
  const uniqueRows: Array<Record<string, CellScalar>> = [];
  let removedCount = 0;

  const colsToHash = resolvedKeys.length > 0 ? resolvedKeys : input.columns.filter((c) => normCol(c) !== 'no');

  for (const row of cleanRows) {
    const signature = colsToHash
      .map((c) => String(row[c] ?? '').trim().toLowerCase())
      .join('␟');
    if (seen.has(signature)) {
      removedCount += 1;
    } else {
      seen.add(signature);
      uniqueRows.push(row);
    }
  }

  const dataset: AiDataset = {
    id: `res-dedup-${Date.now()}`,
    name: `${input.name} (Tanpa Duplikat)`,
    columns: [...input.columns],
    rows: uniqueRows,
    numericColumns: detectNumericColumns(input),
    sourceType: 'computed-result',
  };

  const basis = resolvedKeys.length > 0 ? `kolom ${resolvedKeys.join(', ')}` : 'seluruh kolom';
  return {
    dataset,
    removedCount,
    detail: `Menghapus ${removedCount} baris duplikat berdasarkan ${basis} (${cleanRows.length} → ${uniqueRows.length} baris unik).`,
  };
}

/**
 * 5. Compare two datasets / Excel files and find differences & mismatches
 */
export function compareTables(
  left: AiDataset,
  right: AiDataset,
  options?: { keyColumn?: string; onlyDifferences?: boolean }
): {
  dataset: AiDataset;
  mismatchCount: number;
  mismatchDetails: string[];
  detail: string;
} {
  const { leftKey, rightKey } = findCommonKeyColumn(left.columns, right.columns, options?.keyColumn);
  const leftQtyCol = resolveColumnName('qty', left.columns, detectNumericColumns(left));
  const rightQtyCol = resolveColumnName('qty', right.columns, detectNumericColumns(right));

  const leftRows = stripExistingTotalRows(left.rows, left.columns);
  const rightRows = stripExistingTotalRows(right.rows, right.columns);

  const leftMap = new Map<string, { rawKey: string; count: number; qty: number; sample: Record<string, CellScalar> }>();
  for (const r of leftRows) {
    const rawKey = String(r[leftKey] ?? '').trim();
    if (!rawKey) continue;
    const k = rawKey.toLowerCase();
    const prev = leftMap.get(k);
    const q = leftQtyCol ? toNumber(r[leftQtyCol]) : 0;
    if (prev) {
      prev.count += 1;
      prev.qty += q;
    } else {
      leftMap.set(k, { rawKey, count: 1, qty: q, sample: r });
    }
  }

  const rightMap = new Map<string, { rawKey: string; count: number; qty: number; sample: Record<string, CellScalar> }>();
  for (const r of rightRows) {
    const rawKey = String(r[rightKey] ?? '').trim();
    if (!rawKey) continue;
    const k = rawKey.toLowerCase();
    const prev = rightMap.get(k);
    const q = rightQtyCol ? toNumber(r[rightQtyCol]) : 0;
    if (prev) {
      prev.count += 1;
      prev.qty += q;
    } else {
      rightMap.set(k, { rawKey, count: 1, qty: q, sample: r });
    }
  }

  const allKeys = new Set<string>([...leftMap.keys(), ...rightMap.keys()]);
  const colAName = `${left.name} (${leftQtyCol ?? 'Baris'})`;
  const colBName = `${right.name} (${rightQtyCol ?? 'Baris'})`;

  const columns = [
    leftKey,
    'Status Perbandingan',
    colAName,
    colBName,
    'Selisih',
    'Keterangan',
  ];

  const rows: Array<Record<string, CellScalar>> = [];
  let mismatchCount = 0;
  const mismatchDetails: string[] = [];

  for (const k of allKeys) {
    const l = leftMap.get(k);
    const r = rightMap.get(k);
    const valA = l ? (leftQtyCol ? l.qty : l.count) : 0;
    const valB = r ? (rightQtyCol ? r.qty : r.count) : 0;
    const diff = Math.round((valA - valB) * 100) / 100;
    const displayKey = l?.rawKey ?? r?.rawKey ?? k;

    let status: string;
    let note: string;
    if (l && !r) {
      status = 'Hanya di Sumber 1';
      note = `Ada di ${left.name}, tidak ditemukan di ${right.name}`;
      mismatchCount += 1;
      if (mismatchDetails.length < 12) mismatchDetails.push(`${displayKey}: hanya ada di ${left.name}`);
    } else if (!l && r) {
      status = 'Hanya di Sumber 2';
      note = `Ada di ${right.name}, tidak ditemukan di ${left.name}`;
      mismatchCount += 1;
      if (mismatchDetails.length < 12) mismatchDetails.push(`${displayKey}: hanya ada di ${right.name}`);
    } else if (diff !== 0) {
      status = 'Nilai Berbeda';
      note = `Selisih ${diff > 0 ? `+${diff}` : diff} antara ${left.name} dan ${right.name}`;
      mismatchCount += 1;
      if (mismatchDetails.length < 12) mismatchDetails.push(`${displayKey}: ${valA} vs ${valB} (selisih ${diff})`);
    } else {
      status = 'Cocok';
      note = 'Data sesuai di kedua sumber';
    }

    if (options?.onlyDifferences && status === 'Cocok') continue;

    rows.push({
      [leftKey]: displayKey,
      'Status Perbandingan': status,
      [colAName]: Math.round(valA * 100) / 100,
      [colBName]: Math.round(valB * 100) / 100,
      Selisih: diff,
      Keterangan: note,
    });
  }

  // Sort mismatches to the top so user immediately inspects discrepancies
  const priority: Record<string, number> = {
    'Nilai Berbeda': 0,
    'Hanya di Sumber 1': 1,
    'Hanya di Sumber 2': 2,
    Cocok: 3,
  };
  rows.sort((a, b) => (priority[String(a['Status Perbandingan'])] ?? 9) - (priority[String(b['Status Perbandingan'])] ?? 9));

  const dataset: AiDataset = {
    id: `res-compare-${Date.now()}`,
    name: `Perbandingan ${left.name} vs ${right.name}`,
    columns,
    rows,
    numericColumns: [colAName, colBName, 'Selisih'],
    sourceType: 'computed-result',
  };

  return {
    dataset,
    mismatchCount,
    mismatchDetails,
    detail: `Membandingkan "${left.name}" dan "${right.name}" berdasarkan ${leftKey}: ${allKeys.size} kunci diperiksa, ${mismatchCount} perbedaan ditemukan.`,
  };
}

/**
 * Strips stacked derived suffixes like "(Terfilter) (Terfilter)", "(Hanya Aktif)",
 * "(Hasil Pemisahan)", or " · ..." so consecutive operations never produce bloated names.
 */
export function stripDerivedDatasetSuffix(name: string): string {
  const cleaned = name
    .replace(/(?:\s*\((?:Terfilter|Hanya Aktif|Hasil Pemisahan|Filtered)\))+/gi, '')
    .replace(/\s*·\s*[^·]+$/g, '')
    .trim();
  return cleaned || name.trim();
}

function buildConciseFilterBadge(
  appliedParts: Array<{ col: string; operator: FilterOperator; value: string }>
): string {
  if (appliedParts.length === 0) return '';
  const labels = appliedParts.map(({ col, operator, value }) => {
    const cleanVal = value.trim();
    if (operator === 'eq' || operator === 'contains') {
      return /^(?:itr\s*date|tanggal|tgl|date|doc\s*date)$/i.test(col)
        ? cleanVal
        : `${col}: ${cleanVal}`;
    }
    const opSym: Record<FilterOperator, string> = {
      eq: '=',
      neq: '!=',
      gt: '>',
      gte: '>=',
      lt: '<',
      lte: '<=',
      contains: ':',
      not_contains: '!=',
      is_empty: 'kosong',
      is_not_empty: 'terisi',
    };
    return `${col} ${opSym[operator]} ${cleanVal}`.trim();
  });
  const joined = labels.join(', ');
  return joined.length > 40 ? `${joined.slice(0, 39)}…` : joined;
}

/**
 * 6. Filter rows by one or more conditions
 */
export function filterTable(
  input: AiDataset,
  filters: FilterCondition[]
): {
  dataset: AiDataset;
  detail: string;
} {
  const cleanRows = stripExistingTotalRows(input.rows, input.columns);
  const applied: string[] = [];
  const appliedParts: Array<{ col: string; operator: FilterOperator; value: string }> = [];
  const appliedCols: string[] = [];
  let rows = [...cleanRows];

  for (const cond of filters) {
    const col = resolveColumnName(cond.column, input.columns);
    if (!col) continue;
    rows = rows.filter((r) => evaluateCondition(r[col], cond.operator, cond.value));
    applied.push(`${col} ${cond.operator} "${cond.value}"`);
    appliedParts.push({ col, operator: cond.operator, value: cond.value });
    if (!appliedCols.some((c) => c.toLowerCase() === col.toLowerCase())) {
      appliedCols.push(col);
    }
  }

  const baseName = stripDerivedDatasetSuffix(input.name);
  const badge = buildConciseFilterBadge(appliedParts);
  const mergedFilterCols = Array.from(
    new Set([...(input.appliedFilterColumns ?? []), ...appliedCols])
  );

  const dataset: AiDataset = {
    id: `res-filter-${Date.now()}`,
    name: badge ? `${baseName} · ${badge}` : baseName,
    columns: [...input.columns],
    rows,
    numericColumns: detectNumericColumns(input),
    sourceType: 'computed-result',
    originSourceId: input.originSourceId ?? input.id,
    appliedFilterColumns: mergedFilterCols.length > 0 ? mergedFilterCols : input.appliedFilterColumns,
  };

  return {
    dataset,
    detail:
      applied.length > 0
        ? `Menyaring data (${applied.join(' AND ')}): ${rows.length} dari ${cleanRows.length} baris memenuhi kriteria.`
        : `Tidak ada filter spesifik yang cocok dengan kolom tabel; mempertahankan ${rows.length} baris.`,
  };
}

/**
 * 7. Sort rows ascending or descending (keeping bottom TOTAL row pinned if present)
 */
export function sortTable(
  input: AiDataset,
  sortBy?: string,
  direction: 'asc' | 'desc' = 'desc'
): {
  dataset: AiDataset;
  detail: string;
} {
  const numCols = detectNumericColumns(input);
  const qtyCols = numCols.filter((c) => /qty|quantity|amount|nilai|harga|selisih/i.test(c));
  const totalNonCountCols = numCols.filter(
    (c) => /^total\b/i.test(c) && !/jumlah baris|count/i.test(c) && !qtyCols.includes(c)
  );
  const resolvedCol =
    resolveColumnName(sortBy, input.columns, [
      ...qtyCols,
      ...totalNonCountCols,
      ...numCols,
      'Brand',
      'Store Name',
    ]) ?? input.columns[0];

  const totalRows = input.rows.filter((r) => isTotalRow(r, input.columns));
  const dataRows = input.rows.filter((r) => !isTotalRow(r, input.columns));
  const isNumericCol = numCols.includes(resolvedCol);
  const isDateCol = !isNumericCol && isDatasetDateColumn(resolvedCol, dataRows);

  const sorted = [...dataRows].sort((a, b) => {
    if (isNumericCol) {
      const diff = toNumber(a[resolvedCol]) - toNumber(b[resolvedCol]);
      return direction === 'asc' ? diff : -diff;
    }
    if (isDateCol) {
      const da = parseDmyFlexibleDate(a[resolvedCol]);
      const db = parseDmyFlexibleDate(b[resolvedCol]);
      if (da && db) {
        const diff = da.sortKey - db.sortKey;
        return direction === 'asc' ? diff : -diff;
      }
      if (da && !db) return -1;
      if (!da && db) return 1;
    }
    const cmp = String(a[resolvedCol] ?? '').localeCompare(String(b[resolvedCol] ?? ''), 'id', {
      numeric: true,
      sensitivity: 'base',
    });
    return direction === 'asc' ? cmp : -cmp;
  });

  const dataset: AiDataset = {
    ...input,
    id: `res-sort-${Date.now()}`,
    rows: [...sorted, ...totalRows],
    hasTotalRow: totalRows.length > 0 || input.hasTotalRow,
    numericColumns: numCols,
  };

  return {
    dataset,
    detail: `Mengurutkan ${sorted.length} baris berdasarkan "${resolvedCol}" secara ${
      isDateCol
        ? direction === 'desc'
          ? 'terbaru ke terlama (kronologis)'
          : 'terlama ke terbaru (kronologis)'
        : direction === 'desc'
          ? 'terbesar ke terkecil (Z-A / 9-0)'
          : 'terkecil ke terbesar (A-Z / 0-9)'
    }.`,
  };
}

/**
 * 7b. Convert DD.MM.YY (or any date) columns into Indonesian word format ("10 April 2019") or target style
 */
export function formatDateColumns(
  input: AiDataset,
  style: AiDateFormatStyle = 'long_id',
  targetColumnHint?: string
): {
  dataset: AiDataset;
  formattedColumns: string[];
  convertedCells: number;
  detail: string;
} {
  const targetCols: string[] = [];
  if (targetColumnHint) {
    const resolved = resolveColumnName(targetColumnHint, input.columns);
    if (resolved) targetCols.push(resolved);
  }
  if (targetCols.length === 0) {
    for (const col of input.columns) {
      if (isDatasetDateColumn(col, input.rows)) {
        targetCols.push(col);
      }
    }
  }

  if (targetCols.length === 0) {
    return {
      dataset: input,
      formattedColumns: [],
      convertedCells: 0,
      detail: 'Tidak ditemukan kolom tanggal (DD.MM.YY / tanggal) pada tabel aktif.',
    };
  }

  let convertedCells = 0;
  const targetSet = new Set(targetCols);
  const nextRows = input.rows.map((row) => {
    const copy: Record<string, CellScalar> = { ...row };
    for (const col of targetCols) {
      if (!targetSet.has(col)) continue;
      const original = row[col];
      if (original === undefined || original === null || String(original).trim() === '') continue;
      const parsed = parseDmyFlexibleDate(original);
      if (parsed) {
        copy[col] = formatDateValue(original, style);
        convertedCells += 1;
      }
    }
    return copy;
  });

  const dataset: AiDataset = {
    ...input,
    id: `res-datefmt-${Date.now()}`,
    rows: nextRows,
  };

  return {
    dataset,
    formattedColumns: targetCols,
    convertedCells,
    detail: `Mengubah ${convertedCells.toLocaleString('id-ID')} sel tanggal pada kolom ${targetCols.join(', ')} (format DD.MM.YY: tanggal kiri · bulan tengah · tahun kanan) menjadi ${describeDateFormatStyle(style)}.`,
  };
}

/**
 * 8. Add or recalculate a Grand Total row at the bottom
 */
export function addTotalRow(input: AiDataset): {
  dataset: AiDataset;
  detail: string;
} {
  const cleanRows = stripExistingTotalRows(input.rows, input.columns);
  const numCols = detectNumericColumns(input);
  const firstCol = input.columns[0] ?? 'TOTAL';

  const totalRow: Record<string, CellScalar> = {};
  for (const col of input.columns) {
    if (col === firstCol) {
      totalRow[col] = 'TOTAL';
    } else if (numCols.includes(col)) {
      const sum = cleanRows.reduce((acc, r) => acc + toNumber(r[col]), 0);
      totalRow[col] = Math.round(sum * 100) / 100;
    } else {
      totalRow[col] = '';
    }
  }

  const dataset: AiDataset = {
    ...input,
    id: `res-total-${Date.now()}`,
    rows: [...cleanRows, totalRow],
    hasTotalRow: true,
    numericColumns: numCols,
  };

  const sumSummary = numCols
    .slice(0, 3)
    .map((c) => `${c}: ${Number(totalRow[c]).toLocaleString('id-ID')}`)
    .join(', ');

  return {
    dataset,
    detail: `Menambahkan baris TOTAL di bagian bawah (${sumSummary || `${cleanRows.length} baris`}).`,
  };
}

/**
 * 9. IF / IFS conditional column computation
 */
export function applyConditionalColumn(
  input: AiDataset,
  outputColumn: string,
  rules: ConditionalRule[],
  defaultLabel = 'Lainnya'
): {
  dataset: AiDataset;
  detail: string;
} {
  const cleanRows = stripExistingTotalRows(input.rows, input.columns);
  const columns = input.columns.includes(outputColumn)
    ? [...input.columns]
    : [...input.columns, outputColumn];

  const rows = cleanRows.map((row) => {
    let assigned = defaultLabel;
    for (const rule of rules) {
      const col = resolveColumnName(rule.column, input.columns);
      if (col && evaluateCondition(row[col], rule.operator, rule.value)) {
        assigned = rule.resultLabel;
        break;
      }
    }
    return { ...row, [outputColumn]: assigned };
  });

  const dataset: AiDataset = {
    id: `res-if-${Date.now()}`,
    name: `${input.name} (+ ${outputColumn})`,
    columns,
    rows,
    numericColumns: detectNumericColumns(input),
    sourceType: 'computed-result',
  };

  return {
    dataset,
    detail: `Menambahkan kolom bersyarat (IF/IFS) "${outputColumn}" untuk ${rows.length} baris.`,
  };
}

/**
 * 10. Flexible Recapitulation — strictly obeys user options & original file columns.
 * NEVER injects Kontribusi (%) or a bottom TOTAL row unless explicitly requested.
 */
export function buildRecapSummary(
  input: AiDataset,
  groupBy?: string[],
  options?: {
    valueColumns?: string[];
    filters?: FilterCondition[];
    includePercentage?: boolean;
    includeRowCount?: boolean;
    includeTotalRow?: boolean;
  }
): {
  dataset: AiDataset;
  detail: string;
} {
  const agg = groupAggregateTable(input, {
    groupBy,
    valueColumns: options?.valueColumns,
    aggregation: options?.filters && options.filters.length > 0 ? 'SUMIF' : 'SUM',
    filters: options?.filters,
    includeRowCount: Boolean(options?.includeRowCount),
  });
  const baseRows = agg.dataset.rows;
  const numCols = agg.dataset.numericColumns ?? [];
  const primaryMetric =
    numCols.find((c) => !/jumlah baris|count/i.test(c) && /total/i.test(c)) ??
    numCols.find((c) => !/jumlah baris|count/i.test(c)) ??
    numCols[0];

  const cleanSourceName = stripDerivedDatasetSuffix(input.name);
  let finalDataset: AiDataset = {
    ...agg.dataset,
    name: `Rekap ${cleanSourceName}`,
  };

  if (options?.includePercentage && primaryMetric) {
    const grandTotal = baseRows.reduce((acc, r) => acc + toNumber(r[primaryMetric]), 0);
    const pctCol = 'Kontribusi (%)';
    const withPctRows = baseRows.map((r) => ({
      ...r,
      [pctCol]: grandTotal > 0 ? Math.round((toNumber(r[primaryMetric]) / grandTotal) * 10000) / 100 : 0,
    }));
    finalDataset = {
      ...finalDataset,
      columns: [...finalDataset.columns, pctCol],
      rows: withPctRows,
      numericColumns: [...numCols, pctCol],
    };
  }

  if (options?.includeTotalRow) {
    const withTotal = addTotalRow(finalDataset);
    if (withTotal.dataset.columns.includes('Kontribusi (%)') && withTotal.dataset.rows.length > 0) {
      withTotal.dataset.rows[withTotal.dataset.rows.length - 1]['Kontribusi (%)'] = 100;
    }
    finalDataset = withTotal.dataset;
  }

  const extras: string[] = [];
  if (options?.includePercentage) extras.push('Kontribusi (%)');
  if (options?.includeTotalRow) extras.push('baris TOTAL');
  const extraNote = extras.length > 0 ? ` + ${extras.join(' & ')}` : '';

  return {
    dataset: finalDataset,
    detail: `Membuat rekap "${cleanSourceName}" berdasarkan ${
      groupBy && groupBy.length > 0 ? groupBy.join(', ') : finalDataset.columns[0]
    } (${baseRows.length} kelompok${extraNote}).`,
  };
}

/**
 * 11. Exclude inactive / cancelled rows ("Jangan masukkan barang yang statusnya tidak aktif")
 */
export function excludeInactiveRows(input: AiDataset): {
  dataset: AiDataset;
  excludedCount: number;
  secondaryDataset?: AiDataset;
  detail: string;
} {
  const cleanRows = stripExistingTotalRows(input.rows, input.columns);
  const statusCols = input.columns.filter((c) =>
    /\b(status|inactive|aktif|cancel|document status|itr status)\b/i.test(c)
  );

  if (statusCols.length === 0) {
    return {
      dataset: { ...input, rows: cleanRows },
      excludedCount: 0,
      detail: `Tidak ditemukan kolom Status/Inactive pada "${input.name}"; mempertahankan ${cleanRows.length} baris.`,
    };
  }

  const kept: Array<Record<string, CellScalar>> = [];
  const excluded: Array<Record<string, CellScalar>> = [];

  for (const row of cleanRows) {
    const isInactive = statusCols.some((col) => {
      const val = String(row[col] ?? '').trim().toLowerCase();
      if (!val) return false;
      if (/inactive/i.test(col)) {
        return val === 'y' || val === 'yes' || val === 'ya' || val === 'true' || val === '1' || val === 'inactive';
      }
      return (
        val === 'tidak aktif' ||
        val === 'nonaktif' ||
        val === 'non-aktif' ||
        val === 'inactive' ||
        val === 'cancel' ||
        val === 'cancel y' ||
        val === 'cancelled' ||
        val === 'batal' ||
        val === 'discontinued'
      );
    });
    if (isInactive) excluded.push(row);
    else kept.push(row);
  }

  const dataset: AiDataset = {
    id: `res-active-${Date.now()}`,
    name: `${stripDerivedDatasetSuffix(input.name)} · Hanya Aktif`,
    columns: [...input.columns],
    rows: kept,
    numericColumns: detectNumericColumns(input),
    sourceType: 'computed-result',
    originSourceId: input.originSourceId ?? input.id,
    appliedFilterColumns: input.appliedFilterColumns,
  };

  const secondaryDataset: AiDataset | undefined =
    excluded.length > 0
      ? {
          id: `res-inactive-${Date.now()}`,
          name: 'Data Tidak Aktif / Dibatalkan',
          columns: [...input.columns],
          rows: excluded,
          numericColumns: detectNumericColumns(input),
          sourceType: 'computed-result',
        }
      : undefined;

  return {
    dataset,
    excludedCount: excluded.length,
    secondaryDataset,
    detail: `Menyaring data tidak aktif/dibatalkan (${statusCols.join(', ')}): mempertahankan ${kept.length} baris aktif dan memisahkan ${excluded.length} baris tidak aktif.`,
  };
}

/**
 * 12. Split dataset into Primary (matching criteria) and Secondary (separated rows) so no data is silently lost
 */
export function splitRowsByCondition(
  input: AiDataset,
  filters: FilterCondition[],
  secondaryLabel = 'Data Terpisah'
): {
  primaryDataset: AiDataset;
  secondaryDataset?: AiDataset;
  detail: string;
} {
  const cleanRows = stripExistingTotalRows(input.rows, input.columns);
  const resolvedFilters = filters
    .map((f) => ({ ...f, resolvedCol: resolveColumnName(f.column, input.columns) }))
    .filter((f): f is FilterCondition & { resolvedCol: string } => Boolean(f.resolvedCol));

  if (resolvedFilters.length === 0) {
    return {
      primaryDataset: { ...input, rows: cleanRows },
      detail: `Kriteria pemisahan tidak cocok dengan kolom tabel; mempertahankan seluruh ${cleanRows.length} baris.`,
    };
  }

  const matched: Array<Record<string, CellScalar>> = [];
  const unmatched: Array<Record<string, CellScalar>> = [];

  for (const row of cleanRows) {
    const passes = resolvedFilters.every((cond) =>
      evaluateCondition(row[cond.resolvedCol], cond.operator, cond.value)
    );
    if (passes) matched.push(row);
    else unmatched.push(row);
  }

  const primaryDataset: AiDataset = {
    id: `res-split-main-${Date.now()}`,
    name: `${stripDerivedDatasetSuffix(input.name)} · Hasil Pemisahan`,
    columns: [...input.columns],
    rows: matched,
    numericColumns: detectNumericColumns(input),
    sourceType: 'computed-result',
    originSourceId: input.originSourceId ?? input.id,
    appliedFilterColumns: input.appliedFilterColumns,
  };

  const secondaryDataset: AiDataset | undefined =
    unmatched.length > 0
      ? {
          id: `res-split-sec-${Date.now()}`,
          name: secondaryLabel,
          columns: [...input.columns],
          rows: unmatched,
          numericColumns: detectNumericColumns(input),
          sourceType: 'computed-result',
        }
      : undefined;

  const condText = resolvedFilters
    .map((c) => `${c.resolvedCol} ${c.operator}${c.value ? ` "${c.value}"` : ''}`)
    .join(' AND ');

  return {
    primaryDataset,
    secondaryDataset,
    detail: `Memisahkan data (${condText}): ${matched.length} baris di tabel utama dan ${unmatched.length} baris dipisahkan ke "${secondaryLabel}".`,
  };
}

/**
 * 13. Combine multiple datasets (checked templates and/or uploaded files) into ONE Excel workbook
 * where EACH source becomes its own separate worksheet, keeping every source's exact original
 * columns, row order, formulas, and formats intact (including 0-row templates so headers are preserved).
 */
export function buildMultiSheetWorkbook(datasets: AiDataset[]): {
  dataset: AiDataset;
  totalRowCount: number;
  sheetSummaries: Array<{ name: string; rowCount: number; columnCount: number }>;
  detail: string;
} {
  if (datasets.length === 0) {
    throw new Error('Tidak ada template atau file yang dipilih untuk dijadikan file multi-sheet.');
  }

  // Flatten cleanly: each source becomes its own sheet (preserving extraSheets if an uploaded file already had them)
  const flattened: AiDataset[] = [];
  for (const ds of datasets) {
    const cleanPrimaryName = stripDerivedDatasetSuffix(ds.primarySheetName || ds.name) || ds.name;
    flattened.push({
      ...ds,
      name: cleanPrimaryName,
      primarySheetName: cleanPrimaryName,
      originSourceId: ds.originSourceId ?? ds.id,
      columns: [...ds.columns],
      rows: ds.rows.map((r) => ({ ...r })),
      numericColumns: ds.numericColumns ? [...ds.numericColumns] : detectNumericColumns(ds),
      cellFormulas: ds.cellFormulas ? { ...ds.cellFormulas } : undefined,
      columnFormats: ds.columnFormats ? { ...ds.columnFormats } : undefined,
      extraSheets: undefined,
      sourceType: 'computed-result',
    });

    if (ds.extraSheets && ds.extraSheets.length > 0) {
      for (const sub of ds.extraSheets) {
        const cleanSubName = stripDerivedDatasetSuffix(sub.primarySheetName || sub.name) || sub.name;
        flattened.push({
          ...sub,
          name: cleanSubName,
          primarySheetName: cleanSubName,
          originSourceId: sub.originSourceId ?? sub.id,
          columns: [...sub.columns],
          rows: sub.rows.map((r) => ({ ...r })),
          numericColumns: sub.numericColumns ? [...sub.numericColumns] : detectNumericColumns(sub),
          cellFormulas: sub.cellFormulas ? { ...sub.cellFormulas } : undefined,
          columnFormats: sub.columnFormats ? { ...sub.columnFormats } : undefined,
          extraSheets: undefined,
          sourceType: 'computed-result',
        });
      }
    }
  }

  // Deduplicate display names cleanly (e.g. if user selects two files with identical name)
  const seenNames = new Map<string, number>();
  const normalizedSheets = flattened.map((sheet, idx) => {
    const baseName = (sheet.primarySheetName || sheet.name || `Sheet ${idx + 1}`).trim();
    const key = baseName.toLowerCase();
    const count = (seenNames.get(key) ?? 0) + 1;
    seenNames.set(key, count);
    const uniqueName = count === 1 ? baseName : `${baseName} (${count})`;
    return {
      ...sheet,
      name: uniqueName,
      primarySheetName: uniqueName,
    };
  });

  const [first, ...rest] = normalizedSheets;
  const sheetSummaries = normalizedSheets.map((s) => ({
    name: s.primarySheetName || s.name,
    rowCount: s.rows.length,
    columnCount: s.columns.length,
  }));
  const totalRowCount = sheetSummaries.reduce((acc, s) => acc + s.rowCount, 0);

  const labelNames = sheetSummaries.map((s) => s.name);
  const workbookTitle =
    normalizedSheets.length === 1
      ? labelNames[0]
      : normalizedSheets.length <= 3
        ? `Workbook ${normalizedSheets.length} Sheet (${labelNames.join(', ')})`
        : `Workbook ${normalizedSheets.length} Sheet (${labelNames.slice(0, 2).join(', ')} +${normalizedSheets.length - 2} lainnya)`;

  const dataset: AiDataset = {
    ...first,
    id: `res-multisheet-${Date.now()}`,
    name: workbookTitle,
    primarySheetName: first.primarySheetName || first.name,
    extraSheets: rest.length > 0 ? rest : undefined,
    sourceType: 'computed-result',
  };

  const sheetListText = sheetSummaries
    .map((s, idx) => `Sheet ${idx + 1}: "${s.name}" (${s.rowCount.toLocaleString('id-ID')} baris, ${s.columnCount} kolom)`)
    .join('; ');

  return {
    dataset,
    totalRowCount,
    sheetSummaries,
    detail: `Menyatukan ${normalizedSheets.length} sumber pilihan ke dalam 1 file Excel dengan masing-masing sheet terpisah — ${sheetListText}.`,
  };
}


