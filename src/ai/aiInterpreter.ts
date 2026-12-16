import {
  describeDateFormatStyle,
  detectDateFormatStyleIntent,
  extractDateFiltersFromPrompt,
} from './dateParser';
import {
  buildCompactMemoryContextForPrompt,
  findSavedFormatByName,
  getPreferredLearnedPattern,
} from './memoryStore';
import { extractTemplateReferencesFromPrompt } from './templateRegistry';
import { detectNumericColumns } from './excelEngine';
import { resolveSourceDataset } from './templateRegistry';
import type {
  AiClarificationPrompt,
  AiCommandPlan,
  AiDataset,
  AiEngineMode,
  AiOutputSpecification,
  AiOutputType,
  AiPersistentMemory,
  AiPlanStep,
  AiTemplateDescriptor,
  AiUploadedFile,
  AiWordDocument,
  ConditionalRule,
  FilterCondition,
  FilterOperator,
} from './types';

export interface InterpretContext {
  prompt: string;
  selectedTemplateIds: string[];
  catalog: {
    descriptors: AiTemplateDescriptor[];
    datasetsById: Map<string, AiDataset>;
  };
  uploadedFiles: AiUploadedFile[];
  activeDataset?: AiDataset;
  activeDocument?: AiWordDocument;
  activeDocumentTitle?: string;
  memory?: AiPersistentMemory;
  recentHistory?: Array<{ role: 'user' | 'assistant'; content: string }>;
}

function escapeRegex(value: string): string {
  return value.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

function normColName(value: string): string {
  return value.toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim();
}

function parseFilterExpression(text: string, availableColumns: string[] = []): FilterCondition[] {
  const filters: FilterCondition[] = [];

  // Numeric comparisons: "Qty > 10", "Qty-nya di atas 100", "ITR Qty >= 5", "Omzet > 500000"
  const numRegex =
    /\b([a-zA-Z][a-zA-Z0-9\s/_-]{1,28}?)(?:-nya|\s+nya)?\s*(>=|<=|!=|<>|>|<|=|lebih besar dari|lebih dari|di atas|diatas|kurang dari|di bawah|dibawah|sama dengan)\s*["']?(-?\d+(?:[.,]\d+)?)["']?/gi;
  let m: RegExpExecArray | null;
  while ((m = numRegex.exec(text)) !== null) {
    const rawCol = m[1]
      .replace(
        /^(?:(?:yang|jika|dimana|where|dengan|untuk|filter|saring|hanya|kolom|pisahkan|barang|data|produk|item|baris|tampilkan|ambil)\s+)+/gi,
        ''
      )
      .replace(/-nya$/i, '')
      .trim();
    const rawOp = m[2].toLowerCase().trim();
    const val = m[3].trim();
    if (!rawCol || rawCol.length < 2) continue;

    let operator: FilterOperator = 'eq';
    if (rawOp === '>' || rawOp === 'lebih besar dari' || rawOp === 'lebih dari' || rawOp === 'di atas' || rawOp === 'diatas')
      operator = 'gt';
    else if (rawOp === '>=') operator = 'gte';
    else if (rawOp === '<' || rawOp === 'kurang dari' || rawOp === 'di bawah' || rawOp === 'dibawah')
      operator = 'lt';
    else if (rawOp === '<=') operator = 'lte';
    else if (rawOp === '!=' || rawOp === '<>') operator = 'neq';

    filters.push({ column: rawCol, operator, value: val });
  }

  // Status / Brand / Store / City equality
  const textPatterns: Array<{
    regex: RegExp;
    column: string;
    op: FilterOperator;
    onlyIfColumnMissing?: boolean;
  }> = [
    {
      regex:
        /\bstatus(?:\s+perbandingan)?\s*(?:=|adalah|sama dengan|bertuliskan|berisi|:)\s*["']?([A-Za-z0-9][A-Za-z0-9\s/_-]{0,28}?)["']?(?=\s+(?:saja|aja|only|dan|lalu|kemudian|urutkan|jumlahkan|total|ubah|download|simpan|dari\s+(?:template|file|data))|[,;.]|$)/i,
      column: 'Status',
      op: 'eq',
    },
    {
      regex:
        /\bstatus\s+(?:yang\s+)?([A-Za-z0-9][A-Za-z0-9\s/_-]{0,28}?)\s+(?:saja|aja|only)\b/i,
      column: 'Status',
      op: 'eq',
      onlyIfColumnMissing: true,
    },
    {
      regex:
        /\bstatus(?:\s+perbandingan)?\s*(?:=|adalah|sama dengan|bertuliskan|berisi|:)?\s*["']?(open|tin|closed|cancel\s*y|batal|selesai|nilai berbeda|aktif|tidak aktif|nonaktif|delivered|pending|picking|done|in\s+transit|on\s+going)["']?/i,
      column: 'Status',
      op: 'eq',
      onlyIfColumnMissing: true,
    },
    {
      regex: /\bbrand\s*(?:=|adalah|sama dengan|:)?\s*["']([a-zA-Z0-9\s&._-]+)["']/i,
      column: 'Brand',
      op: 'contains',
    },
    {
      regex:
        /(?<!\b(?:berdasarkan|per|kolom|by|menurut|tiap|setiap|dengan)\s+)\bbrand\s*(?:=|adalah|:)\s*([A-Za-z0-9][A-Za-z0-9\s&._-]{1,24}?)(?=\s+(?:dan|lalu|kemudian|urutkan|jumlahkan|total|ubah|download|simpan|dari\s+(?:template|file|data|itr|so|intercompany|list|store|report|sheet|tabel))|$)/i,
      column: 'Brand',
      op: 'contains',
    },
    {
      regex: /\b(?:store|toko|gudang)\s*(?:=|adalah|:)?\s*["']([a-zA-Z0-9\s&._-]+)["']/i,
      column: 'Store Name',
      op: 'contains',
    },
    {
      regex:
        /\b(?:kota|city)\s*(?:=|adalah|:)?\s*["']?([a-zA-Z\s]{3,22}?)["']?(?=\s+(?:dan|lalu|kemudian|urutkan|total)|$)/i,
      column: 'City',
      op: 'contains',
    },
  ];

  for (const pat of textPatterns) {
    const match = text.match(pat.regex);
    if (match && match[1]) {
      const val = match[1].trim();
      const colName = /status perbandingan/i.test(match[0]) ? 'Status Perbandingan' : pat.column;
      if (
        pat.onlyIfColumnMissing &&
        filters.some((f) => f.column.toLowerCase() === colName.toLowerCase())
      ) {
        continue;
      }
      if (
        val &&
        !filters.some(
          (f) => f.column.toLowerCase() === colName.toLowerCase() && f.value.toLowerCase() === val.toLowerCase()
        )
      ) {
        filters.push({ column: colName, operator: pat.op, value: val });
      }
    }
  }

  // Generic quoted equality: kolom "X" = "Y" or "X" berisi "Y"
  const genericRegex =
    /\b(?:kolom\s+)?([a-zA-Z][a-zA-Z0-9\s/_-]{1,24}?)\s*(=|berisi|mengandung|tidak sama dengan)\s*["']([^"']+)["']/gi;
  let gm: RegExpExecArray | null;
  while ((gm = genericRegex.exec(text)) !== null) {
    const col = gm[1].replace(/^(filter|saring|yang|jika|dimana|where|hanya|tampilkan)\s+/i, '').trim();
    const rawOp = gm[2].toLowerCase();
    const val = gm[3].trim();
    const operator: FilterOperator =
      rawOp === 'berisi' || rawOp === 'mengandung'
        ? 'contains'
        : rawOp === 'tidak sama dengan'
          ? 'neq'
          : 'eq';
    if (col && val && !filters.some((f) => f.column.toLowerCase() === col.toLowerCase() && f.value.toLowerCase() === val.toLowerCase())) {
      filters.push({ column: col, operator, value: val });
    }
  }

  // Natural Indonesian / English spelled-out dates & DD.MM.YY filters ("bulan April 2019", "tanggal 10 April 2019", "sepuluh April 2019")
  const dateFilters = extractDateFiltersFromPrompt(text);
  for (const df of dateFilters) {
    if (
      !filters.some(
        (f) =>
          f.column.toLowerCase() === df.column.toLowerCase() &&
          f.operator === df.operator &&
          f.value.toLowerCase() === df.value.toLowerCase()
      )
    ) {
      filters.push(df);
    }
  }

  // Dynamic column-aware filters against ACTUAL columns of the uploaded file / active source
  // Supports arbitrary file columns like "Filter Wilayah = Jakarta", "Tampilkan hanya Cabang Bandung", "Hanya Kategori Sepatu"
  if (availableColumns.length > 0) {
    const sortedCols = [...availableColumns]
      .filter((c) => c.trim().length >= 2)
      .sort((a, b) => b.length - a.length);

    const stopValRx =
      /^(?:yang|saja|ini|tersebut|semua|terbesar|terkecil|tertinggi|terendah|naik|turun|asc|desc|dari|dan|atau|lalu|kemudian|berdasarkan|per|kolom|di|ke|pada|lebih|kurang|di atas|di bawah)$/i;

    for (const col of sortedCols) {
      // Skip date columns if dateFilters already captured them
      if (dateFilters.length > 0 && /\b(date|tanggal|tgl)\b/i.test(col)) continue;
      // Skip if we already extracted a filter for this exact column
      if (filters.some((f) => normColName(f.column) === normColName(col))) continue;

      const colEsc = escapeRegex(col);

      // 1. Explicit operator without quotes: "Wilayah = Jakarta", "Cabang: Bandung", "Customer berisi Maju"
      const opRx = new RegExp(
        `\\b${colEsc}\\b\\s*(=|!=|<>|:|adalah|sama dengan|berisi|mengandung|tidak sama dengan)\\s*["']?([A-Za-z0-9][A-Za-z0-9\\s&._/-]{0,36}?)["']?(?=\\s+(?:dan|lalu|kemudian|urutkan|jumlahkan|total|ubah|download|unduh|simpan|tampilkan|ambil|dari\\s+(?:template|file|data|itr|so|intercompany|list|store|report|sheet|tabel)|berdasarkan|per\\b)|[,;.]|$)`,
        'i'
      );
      const opMatch = opRx.exec(text);
      if (opMatch && opMatch[2]) {
        const before = text.slice(Math.max(0, opMatch.index - 28), opMatch.index);
        const val = opMatch[2].trim();
        if (
          !/\b(?:berdasarkan|per|by|menurut|tiap|setiap|urutkan|jika|if|apabila)\s*$/i.test(before) &&
          val &&
          !stopValRx.test(val)
        ) {
          const rawOp = opMatch[1].toLowerCase().trim();
          const operator: FilterOperator =
            rawOp === '!=' || rawOp === '<>' || rawOp === 'tidak sama dengan'
              ? 'neq'
              : rawOp === 'berisi' || rawOp === 'mengandung'
                ? 'contains'
                : 'eq';
          filters.push({ column: col, operator, value: val });
          continue;
        }
      }

      // 2. Natural Indonesian phrase without "=": "Tampilkan hanya Wilayah Jakarta", "Filter Cabang Bandung", "Hanya Kategori Sepatu"
      const natRx = new RegExp(
        `\\b(?:filter|saring|tampilkan\\s+hanya|ambil\\s+hanya|hanya\\s+tampilkan|hanya\\s+ambil|hanya\\s+data|hanya|khusus)\\s+(?:yang\\s+|data\\s+|kolom\\s+)?${colEsc}\\s+(?:(?:=|adalah|sama dengan|:)\\s*)?["']?([A-Za-z0-9][A-Za-z0-9\\s&._/-]{0,36}?)["']?(?=\\s+(?:dan|lalu|kemudian|urutkan|jumlahkan|total|ubah|download|unduh|simpan|tampilkan|ambil|dari\\s+(?:template|file|data|itr|so|intercompany|list|store|report|sheet|tabel)|berdasarkan|per\\b)|[,;.]|$)`,
        'i'
      );
      const natMatch = natRx.exec(text);
      if (natMatch && natMatch[1]) {
        const val = natMatch[1].trim();
        if (
          val &&
          !stopValRx.test(val) &&
          !/^(?:>|>=|<|<=|!=|lebih|kurang|di\s+atas|di\s+bawah)\b/i.test(val) &&
          !availableColumns.some((other) => other !== col && normColName(other) === normColName(val))
        ) {
          filters.push({ column: col, operator: 'contains', value: val });
        }
      }
    }
  }

  return filters;
}

function extractGroupByColumns(prompt: string, availableColumns: string[] = []): string[] {
  // Exclude "urutkan berdasarkan ..." so sort columns don't accidentally pollute groupBy
  const withoutSortClause = prompt.replace(
    /\b(?:urutkan|sort|sorting)\s+(?:data\s+|hasil\s+|tabel\s+)?(?:berdasarkan|by|kolom|dari)\s+[^.,;]+/gi,
    ' '
  );

  // 1. Direct match against ACTUAL columns of the source file after grouping prepositions (longest-first)
  if (availableColumns.length > 0) {
    const sortedCols = [...availableColumns]
      .filter((c) => c.trim().length >= 2)
      .sort((a, b) => b.length - a.length);
    const clauseMatch = withoutSortClause.match(
      /\b(?:berdasarkan|per|by|group\s*by|menurut|berdasar|tiap|setiap|kelompokkan(?:\s+berdasarkan)?)\s+([^.,;]+?)(?=\s*(?:dari\s+(?:template|file|data|hasil|tabel|sumber)|lalu|kemudian|urutkan|tambahkan|ubah|simpan|download|unduh|dengan\s+persen|$))/i
    );
    if (clauseMatch && clauseMatch[1]) {
      const clause = clauseMatch[1];
      const matchedCols: Array<{ col: string; idx: number }> = [];
      let masked = clause;
      for (const col of sortedCols) {
        const rx = new RegExp(`\\b${escapeRegex(col)}\\b`, 'i');
        const hit = rx.exec(masked);
        if (hit) {
          matchedCols.push({ col, idx: hit.index });
          masked =
            masked.slice(0, hit.index) +
            ' '.repeat(hit[0].length) +
            masked.slice(hit.index + hit[0].length);
        }
      }
      if (matchedCols.length > 0) {
        return matchedCols.sort((a, b) => a.idx - b.idx).map((x) => x.col);
      }
    }
  }

  const match = withoutSortClause.match(
    /\b(?:berdasarkan|per|by|group\s*by|menurut|berdasar|tiap|setiap)\s+([a-zA-Z0-9\s/_&-]{2,55}?)(?=\s*(?:,|dari\s+(?:template|file|data|hasil|tabel|sumber)|lalu|kemudian|dan\s+(?:urutkan|tambahkan|ubah|simpan|download|bandingkan|hapus|hitung|buat|cari|pisahkan|jumlahkan)|yang\s+sama|urutkan|tambahkan|ubah|simpan|download|$))/i
  );
  if (match && match[1]) {
    const raw = match[1].replace(/\b(kolom|yang sama|sama|saja)\b/gi, '').trim();
    if (raw) {
      const cols = raw
        .split(/\s*(?:,|&|\bdan\b|\bserta\b)\s*/i)
        .map((s) => s.trim())
        .filter((s) => s.length >= 2 && s.length <= 36);
      if (cols.length > 0) return cols;
    }
  }

  // Natural Indonesian informal phrasing: "jangan sampai ada kode barang yang dobel, kalau ada kode yang sama jumlahkan Qty-nya"
  if (/\b(kode\s*barang|item\s*code|sku|kode\s*item|kode\s*produk|kode\s+yang\s+sama)\b/i.test(prompt)) {
    return ['Kode Barang'];
  }
  if (/\b(nama\s*barang|nama\s*produk|description)\b/i.test(withoutSortClause)) {
    return ['Nama Barang'];
  }
  if (/\bbrand\b/i.test(withoutSortClause) && /\b(sama|dobel|per\s+brand|tiap\s+brand|jumlahkan)\b/i.test(withoutSortClause)) {
    return ['Brand'];
  }
  if (/\b(per\s+bulan|tiap\s+bulan|setiap\s+bulan|berdasarkan\s+bulan|bulanan)\b/i.test(withoutSortClause)) {
    return ['Bulan'];
  }
  if (/\b(per\s+tahun|tiap\s+tahun|setiap\s+tahun|berdasarkan\s+tahun|tahunan)\b/i.test(withoutSortClause)) {
    return ['Tahun'];
  }
  return [];
}

/**
 * Dynamically extracts numeric value columns mentioned in the prompt using the ACTUAL columns
 * of the target file/dataset (e.g. Omzet, Penjualan, Subtotal, Margin, Revenue, Qty, ITR Qty).
 */
function extractValueColumnsFromPrompt(
  prompt: string,
  availableNumericColumns: string[],
  excludeGroupCols: string[] = []
): string[] {
  const lower = prompt.toLowerCase();
  const excludedNorm = new Set(excludeGroupCols.map((g) => normColName(g)));

  // Strip group-by and sort clauses so a grouping column isn't accidentally picked as a metric
  const metricText = prompt
    .replace(/\b(?:berdasarkan|per|tiap|setiap|by|group\s*by|menurut)\s+[^.,;]+/gi, ' ')
    .replace(/\b(?:urutkan|sort|sorting)\s+(?:data\s+|hasil\s+|tabel\s+)?(?:berdasarkan|by|kolom|dari)\s+[^.,;]+/gi, ' ');

  const matched: string[] = [];
  if (availableNumericColumns.length > 0) {
    const sortedNums = [...availableNumericColumns]
      .filter((c) => c.trim().length >= 2 && !excludedNorm.has(normColName(c)))
      .sort((a, b) => b.length - a.length);

    let masked = metricText;
    for (const col of sortedNums) {
      const rx = new RegExp(`\\b${escapeRegex(col)}\\b`, 'i');
      const hit = rx.exec(masked);
      if (hit) {
        if (!matched.includes(col)) matched.push(col);
        masked =
          masked.slice(0, hit.index) +
          ' '.repeat(hit[0].length) +
          masked.slice(hit.index + hit[0].length);
      }
    }
  }

  if (matched.length > 0) return matched;

  // Fallback semantic aliases for built-in warehouse / inventory templates
  if (/\bitr\s*qty\b/i.test(lower)) matched.push('ITR Qty');
  if (/\b(tout|to)\s*qty\b/i.test(lower)) matched.push('TOut Qty');
  if (/\btin\s*qty\b/i.test(lower)) matched.push('TIn Qty');
  if (/\bpo\s*qty\b/i.test(lower)) matched.push('PO Qty');
  if (/\bso\s*qty\b/i.test(lower)) matched.push('SO Qty');
  if (/\bqty\s*masuk\b/i.test(lower)) matched.push('Qty Masuk');
  if (/\bqty\s*keluar\b/i.test(lower)) matched.push('Qty Keluar');
  if (/\bqty\s*order\b/i.test(lower)) matched.push('Qty Order');
  if (/\bqty\s*kirim\b/i.test(lower)) matched.push('Qty Kirim');
  if (/\bstok|stock\b/i.test(lower)) matched.push('Stok');
  if (/\bharga|price\b/i.test(lower)) matched.push('Harga');
  if (matched.length === 0 && /\b(qty|quantity)\b/i.test(lower)) {
    matched.push('qty');
  }

  return matched;
}

function extractSortSpec(
  prompt: string,
  availableColumns: string[] = [],
  availableNumericColumns: string[] = []
): { sortBy?: string; direction: 'asc' | 'desc' } {
  const lower = prompt.toLowerCase();
  const isAsc =
    /\b(terkecil|naik|ascending|asc|a\s*-\s*z|a\s+ke\s+z|dari\s+kecil|paling\s+kecil|terendah|abjad|terlama|paling\s+lama|kronologis|awal\s+ke\s+akhir)\b/i.test(lower);
  const isDesc =
    /\b(terbesar|turun|descending|desc|z\s*-\s*a|z\s+ke\s+a|dari\s+besar|paling\s+besar|tertinggi|terbaru|paling\s+baru|akhir\s+ke\s+awal)\b/i.test(lower);

  let sortBy: string | undefined;

  // 1. Direct match against ACTUAL columns in the sort clause (longest-first)
  if (availableColumns.length > 0) {
    const sortClause = prompt.match(
      /\b(?:urutkan|urutin|sort|sorting|kelompokkan|rapikan)\s+([^.,;]+)/i
    );
    if (sortClause && sortClause[1]) {
      const sortedCols = [...availableColumns]
        .filter((c) => c.trim().length >= 2)
        .sort((a, b) => b.length - a.length);
      for (const col of sortedCols) {
        if (new RegExp(`\\b${escapeRegex(col)}\\b`, 'i').test(sortClause[1])) {
          sortBy = col;
          break;
        }
      }
    }
  }

  if (!sortBy) {
    const colMatch = prompt.match(
      /\b(?:urutkan|urutin|sort|sorting|kelompokkan|rapikan)\s+(?:data\s+|hasil\s+|tabel\s+)?(?:berdasarkan|by|kolom|dari)?\s*([a-zA-Z0-9\s/_-]{2,36}?)(?=\s*(?:dari|secara|yang|terbesar|terkecil|terbaru|terlama|naik|turun|asc|desc|lalu|kemudian|dan|,|\.|$))/i
    );
    const rawCol = colMatch?.[1]
      ?.replace(/\b(dari|secara|yang|hasil|ini|nya|paling|nilai|data|akhirnya)\b/gi, '')
      .trim();
    sortBy = rawCol && rawCol.length >= 2 ? rawCol : undefined;
  }

  if (!sortBy && /\b(terbaru|terlama|paling\s+baru|paling\s+lama|kronologis)\b/i.test(lower)) {
    sortBy = 'Tanggal';
  }

  // Text/identifier columns default to A-Z ('asc') unless user explicitly requests 'desc'
  const isKnownNumeric = Boolean(
    sortBy && availableNumericColumns.some((nc) => normColName(nc) === normColName(sortBy!))
  );
  const isTextIdentifierSort =
    !isKnownNumeric &&
    Boolean(
      sortBy &&
        (/\b(kode|code|sku|nama|name|brand|store|toko|item|kategori|category|description|kota|city|wilayah|cabang|customer|outlet|sales|produk|divisi|region)\b/i.test(
          sortBy
        ) ||
          (availableColumns.length > 0 &&
            availableColumns.some((c) => normColName(c) === normColName(sortBy!))))
    );

  let direction: 'asc' | 'desc' = 'desc';
  if (isAsc && !isDesc) direction = 'asc';
  else if (isDesc && !isAsc) direction = 'desc';
  else if (isTextIdentifierSort) direction = 'asc';

  return { sortBy, direction };
}

function extractConditionalSpec(prompt: string): {
  outputColumn: string;
  rules: ConditionalRule[];
  defaultLabel: string;
} | null {
  const ifMatch = prompt.match(
    /\b(?:jika|if|apabila)\s+([a-zA-Z][a-zA-Z0-9\s/_-]{1,24}?)\s*(>=|<=|!=|>|<|=|lebih besar dari|lebih dari|kurang dari)\s*["']?([a-zA-Z0-9._-]+)["']?\s*(?:maka|then|,)\s*["']?([a-zA-Z0-9\s_-]{1,28}?)["']?(?:\s*(?:selain itu|else|jika tidak|lainnya)\s*["']?([a-zA-Z0-9\s_-]{1,28})["']?)?(?=$|[.,]|lalu|kemudian)/i
  );
  if (!ifMatch) return null;

  const col = ifMatch[1].trim();
  const rawOp = ifMatch[2].toLowerCase().trim();
  const val = ifMatch[3].trim();
  const trueLabel = ifMatch[4].trim();
  const falseLabel = ifMatch[5]?.trim() || 'Lainnya';

  let operator: FilterOperator = 'eq';
  if (rawOp === '>' || rawOp === 'lebih besar dari' || rawOp === 'lebih dari') operator = 'gt';
  else if (rawOp === '>=') operator = 'gte';
  else if (rawOp === '<' || rawOp === 'kurang dari') operator = 'lt';
  else if (rawOp === '<=') operator = 'lte';
  else if (rawOp === '!=') operator = 'neq';

  return {
    outputColumn: 'Kategori (IF)',
    rules: [{ column: col, operator, value: val, resultLabel: trueLabel }],
    defaultLabel: falseLabel,
  };
}

function extractSavedFormatName(prompt: string): string | null {
  // "Simpan format penggabungan ini sebagai format rekap bulanan"
  const saveMatch = prompt.match(
    /\bsimpan\s+(?:format|pola|alur|workflow)(?:\s+[a-zA-Z]+){0,3}?\s+(?:ini\s+)?(?:sebagai|jadi|dengan nama)\s+["']?([a-zA-Z0-9\s._-]{2,48})["']?/i
  );
  if (saveMatch && saveMatch[1]) {
    return saveMatch[1].replace(/[.,!?]+$/, '').trim();
  }
  return null;
}

function extractRequestedFormatToApply(prompt: string): string | null {
  // "Gunakan format rekap bulanan untuk kedua file ini"
  const applyMatch = prompt.match(
    /\b(?:gunakan|pakai|terapkan|jalankan)\s+(format\s+[a-zA-Z0-9\s._-]{2,44}?)(?=\s+(?:untuk|pada|ke|di|dengan|dari|terhadap)\b|[.,!?]|$)/i
  );
  if (applyMatch && applyMatch[1]) {
    const candidate = applyMatch[1].trim();
    if (!/\b(excel|word|pdf|docx|xlsx|yang biasa|biasanya)\b/i.test(candidate)) {
      return candidate;
    }
  }
  return null;
}

function extractLookupValueColumns(prompt: string): string[] | undefined {
  // "Ambil harga terbaru dari template kedua" / "ambil kolom Harga dan Kategori dari template 2"
  const m = prompt.match(
    /\b(?:ambil|tarik|lengkapi dengan)\s+(?:kolom\s+|data\s+)?([a-zA-Z0-9\s/_&-]{2,36}?)(?=\s+(?:terbaru|terkini|dari|di|pada|template|file)|$)/i
  );
  if (!m || !m[1]) return undefined;
  const raw = m[1].replace(/\b(terbaru|terkini|data|kolom|yang)\b/gi, '').trim();
  if (!raw || raw.length < 2) return undefined;
  return raw
    .split(/\s*(?:,|&|\bdan\b)\s*/i)
    .map((s) => s.trim())
    .filter((s) => s.length >= 2);
}

/**
 * Extracts explicitly requested column lists from natural Indonesian/English instructions.
 * Examples:
 * - "Buatkan tabel dengan kolom Brand, Total Qty, dan Persentase dari template 1" -> ['Brand', 'Total Qty', 'Persentase']
 * - "Tampilkan hanya kolom Kode Barang, Nama Barang, dan Qty" -> ['Kode Barang', 'Nama Barang', 'Qty']
 * - "Buat tabel berdasarkan Brand dan Qty" -> ['Brand', 'Qty'] (forceGrouped = true)
 */
function extractRequestedColumns(
  prompt: string,
  availableColumns: string[] = []
): {
  columns: string[];
  forceGrouped: boolean;
  isProjectionOnly: boolean;
} | null {
  // Never steal Pivot Table, Chart, or Formula-column prompts
  if (/\b(pivot\s*table|tabel\s*pivot|buat\s*pivot|grafik|chart|diagram)\b/i.test(prompt)) {
    return null;
  }

  const splitCols = (raw: string): string[] => {
    const cleaned = raw
      .replace(/\s+\bdari\s+(?:template|file|data|hasil|tabel|sumber)\b.*$/i, '')
      .replace(/\s+\b(?:lalu|kemudian|urutkan|tambahkan|download|unduh|ekspor|simpan|format|dimana|where)\b.*$/i, '')
      .replace(/[.,;!?]+$/g, '')
      .trim();
    if (!cleaned) return [];
    return cleaned
      .split(/\s*(?:,|&|\bdan\b|\bserta\b)\s*/i)
      .map((s) => s.replace(/^(?:kolom|field|atribut|bernama)\s+/i, '').replace(/^["']|["']$/g, '').trim())
      .filter((s) => s.length >= 2 && s.length <= 42 && !/^(yang|untuk|pada|di|ke|dari|ini|tersebut|saja)$/i.test(s));
  };

  // Pattern 1: Explicit "dengan kolom X, Y, dan Z" / "berisi kolom X, Y, Z" / "kolomnya X, Y, Z"
  // Works even when prompt says "Buat rekap dengan kolom Cabang, Total Omzet"!
  const explicitColMatch = prompt.match(
    /\b(?:dengan\s+kolom(?:-kolom)?|berisi\s+kolom(?:-kolom)?|memiliki\s+kolom|kolom(?:nya)?\s*(?:yaitu|adalah|:))\s+([a-zA-Z0-9\s/_%(),&-]{3,160}?)(?=\s+(?:dari\s+(?:template|file|data|hasil|tabel|sumber)|lalu|kemudian|urutkan|tambahkan\s+total|download|unduh|ekspor|simpan|dimana|where)|[.;]|$)/i
  );
  if (explicitColMatch && explicitColMatch[1]) {
    const cols = splitCols(explicitColMatch[1]);
    if (cols.length >= 1) {
      return { columns: cols, forceGrouped: false, isProjectionOnly: false };
    }
  }

  // Pattern 2: Explicit column selection WITH the word "kolom":
  // "tampilkan kolom A, B, C", "tampilkan hanya kolom A, B", "ambil kolom A, B", "sisakan kolom A, B", "pilih kolom A, B"
  const projWithKolomMatch = prompt.match(
    /\b(?:tampilkan\s+(?:hanya\s+)?|hanya\s+tampilkan\s+|ambil\s+(?:hanya\s+)?|sisakan\s+(?:hanya\s+)?|pilih\s+|pakai\s+|tunjukkan\s+|hanya\s+)kolom(?:-kolom)?\s+([a-zA-Z0-9\s/_%(),&-]{2,160}?)(?=\s+(?:dari\s+(?:template|file|data|hasil|tabel|sumber)|lalu|kemudian|urutkan|tambahkan|download|unduh|ekspor|simpan|dimana|where)|[.;]|$)/i
  );
  if (projWithKolomMatch && projWithKolomMatch[1]) {
    const cols = splitCols(projWithKolomMatch[1]);
    if (cols.length >= 1) {
      return { columns: cols, forceGrouped: false, isProjectionOnly: true };
    }
  }

  // Pattern 2b: "tampilkan hanya A, B, dan C" WITHOUT the word "kolom" — ONLY when multiple items match real columns
  // (NEVER steal row filters like "Tampilkan hanya Wilayah Jakarta" or "Tampilkan hanya bulan April 2019"!)
  const projBareMatch = prompt.match(
    /\b(?:tampilkan\s+hanya|hanya\s+tampilkan|ambil\s+hanya)\s+([a-zA-Z0-9\s/_%(),&-]{3,140}?)(?=\s+(?:dari\s+(?:template|file|data|hasil|tabel|sumber)|lalu|kemudian|urutkan|tambahkan|download|unduh|ekspor|simpan)|[.;]|$)/i
  );
  if (projBareMatch && projBareMatch[1] && !/[=<>!]/.test(projBareMatch[1])) {
    const cols = splitCols(projBareMatch[1]);
    if (
      cols.length >= 2 &&
      availableColumns.length > 0 &&
      cols.every(
        (c) =>
          availableColumns.some((ac) => normColName(ac) === normColName(c)) ||
          /^(total|jumlah|rata-rata|persentase|persen|kontribusi)\b/i.test(c)
      )
    ) {
      return { columns: cols, forceGrouped: false, isProjectionOnly: true };
    }
  }

  // Pattern 3: "Buat tabel berdasarkan Brand dan Qty" / "Buatkan tabel per Brand dan Total Qty"
  if (!/\b(rekap|rekapitulasi)\b/i.test(prompt)) {
    const tableByMatch = prompt.match(
      /\b(?:buat(?:kan)?|susun)\s+tabel\s+(?:berdasarkan|per|berdasar)\s+([a-zA-Z0-9\s/_%(),&-]{3,90}?)(?=\s+(?:dari\s+(?:template|file|data|hasil|tabel|sumber)|lalu|kemudian|urutkan|tambahkan|download|unduh|ekspor|simpan)|[.;]|$)/i
    );
    if (tableByMatch && tableByMatch[1]) {
      const cols = splitCols(tableByMatch[1]);
      if (cols.length >= 2) {
        return { columns: cols, forceGrouped: true, isProjectionOnly: false };
      }
    }
  }

  return null;
}

/**
 * Detects when the user asks to replicate an uploaded example Excel or Word file's exact structure/style.
 */
function detectExampleFormatFile(
  prompt: string,
  uploadedFiles: AiUploadedFile[]
): AiUploadedFile | null {
  if (uploadedFiles.length === 0) return null;
  const wantsExample =
    /\b(seperti\s+contoh|sesuai\s+contoh|ikuti\s+(?:format|contoh|template)|mengikuti\s+(?:format|contoh|template)|format\s+(?:excel|word|dokumen|laporan|tabel)\s+seperti|contoh\s+(?:yang\s+)?(?:saya\s+)?(?:di)?upload|contoh\s+file|file\s+contoh|sama\s+persis\s+dengan\s+(?:contoh|file))\b/i.test(
      prompt
    );
  if (!wantsExample) return null;

  const wantsWordExample = /\b(word|docx|surat|dokumen\s+word)\b/i.test(prompt);
  if (wantsWordExample) {
    const docMatch =
      uploadedFiles.find((f) => f.kind === 'document' && /contoh|template|format|example|sample/i.test(f.name)) ??
      uploadedFiles.find((f) => f.kind === 'document');
    if (docMatch) return docMatch;
  }

  const spreadsheets = uploadedFiles.filter((f) => f.kind === 'spreadsheet' && f.dataset);
  if (spreadsheets.length === 0) return null;

  // Prefer file explicitly named "contoh / format / template / example", otherwise pick the most recently uploaded spreadsheet
  return (
    spreadsheets.find((f) => /contoh|format|template|example|sample/i.test(f.name)) ??
    spreadsheets[spreadsheets.length - 1]
  );
}

/**
 * Detects when the user asks to add a Percentage column in-place on an existing active table.
 */
function detectAddPercentageIntent(prompt: string): { outputColumn: string } | null {
  const match = /\b(tambahkan|tambah|hitung|buatkan|sertakan)\s+(?:kolom\s+)?(persentase|persen|kontribusi(?:\s*\(%\))?)\b/i.test(
    prompt
  );
  if (!match) return null;
  return {
    outputColumn: /kontribusi/i.test(prompt) ? 'Kontribusi (%)' : 'Persentase',
  };
}

/**
 * Extracts explicitly excluded columns (e.g. "Jangan masukkan kolom nama supplier",
 * "Hapus kolom Status dan Remarks", "Tanpa kolom From WH").
 */
export function extractExcludedColumns(prompt: string): string[] {
  const results: string[] = [];
  const patterns = [
    /\b(?:jangan\s+(?:masukkan|sertakan|tampilkan|ikutkan)|hapus|hilangkan|buang|kecualikan|tanpa)\s+kolom(?:-kolom)?\s+([a-zA-Z0-9\s/_%(),&-]{2,90}?)(?=\s*(?:lalu|kemudian|urutkan|tambahkan|download|unduh|simpan|ubah|buat|setuju)|[.;!?]|$)/gi,
    /\b(?:jangan\s+(?:masukkan|sertakan|tampilkan|ikutkan))\s+(?:data\s+)?(nama\s+supplier|supplier|pemasok|store\s+name|from\s+wh|to\s+wh|remarks|keterangan|status|brand|city|kota|pic|driver|vehicle)\b/gi,
  ];

  for (const rx of patterns) {
    let m: RegExpExecArray | null;
    while ((m = rx.exec(prompt)) !== null) {
      const raw = (m[1] ?? '').trim();
      if (!raw) continue;
      const parts = raw
        .split(/\s*(?:,|&|\bdan\b|\bserta\b|\batau\b)\s*/i)
        .map((s) => s.replace(/^(?:kolom|field)\s+/i, '').replace(/^["']|["']$/g, '').trim())
        .filter((s) => s.length >= 2 && s.length <= 42);
      for (const p of parts) {
        if (!results.some((x) => x.toLowerCase() === p.toLowerCase())) {
          results.push(p);
        }
      }
    }
  }
  return results;
}

/**
 * Smart Ambiguity Detection (Requirement #6):
 * Asks the user BEFORE guessing when they generically say "jumlahkan Qty" and source files have
 * multiple distinct / opposing Qty columns without specifying which one (or saying "semua Qty").
 */
function detectAmbiguousQtyClarification(
  prompt: string,
  resolvedSources: string[],
  ctx: InterpretContext,
  hasExplicitGroupBy: boolean
): AiClarificationPrompt | null {
  const lower = prompt.toLowerCase();
  // User already specified "semua Qty" or named a specific Qty column -> NOT ambiguous
  if (/\b(semua\s+qty|seluruh\s+qty|all\s+qty|semua\s+kolom\s+qty)\b/i.test(lower)) return null;
  if (/\b(itr|tout|to|tin|po|so)\s*qty\b/i.test(lower)) return null;
  if (/\bqty\s*(masuk|keluar|order|kirim|awal|akhir|beli|jual|terima|retur|tersedia|fisik)\b/i.test(lower)) {
    return null;
  }
  if (!/\b(qty|quantity)\b/i.test(lower)) return null;

  // Collect all distinct Qty columns across resolved source datasets
  const datasets: AiDataset[] = [];
  for (const ref of resolvedSources) {
    const ds = resolveSourceDataset(ref, ctx.catalog, ctx.uploadedFiles, ctx.activeDataset);
    if (ds) datasets.push(ds);
  }
  if (datasets.length === 0) return null;

  const qtyCols: string[] = [];
  for (const ds of datasets) {
    const nums = detectNumericColumns(ds);
    for (const col of nums) {
      if (/\b(qty|quantity)\b/i.test(col) && !/jumlah\s+baris|count/i.test(col)) {
        if (!qtyCols.some((q) => q.toLowerCase() === col.toLowerCase())) {
          qtyCols.push(col);
        }
      }
    }
  }

  if (qtyCols.length < 2) return null;

  // Check whether the Qty columns represent opposing directions (e.g., Qty Masuk vs Qty Keluar, Qty Order vs Qty Kirim)
  const hasOpposingQty =
    (qtyCols.some((c) => /masuk|in\b|terima|beli|awal|order/i.test(c)) &&
      qtyCols.some((c) => /keluar|out\b|kirim|jual|akhir|retur/i.test(c))) &&
    datasets.some((d) => d.sourceType === 'uploaded-file');

  // Trigger clarification if opposing Qty columns exist OR if user did not specify groupBy at all
  if (!hasOpposingQty && hasExplicitGroupBy) return null;

  const options = [
    ...qtyCols.slice(0, 3).map((col) => ({
      label: `Jumlahkan kolom ${col}`,
      command: prompt.replace(/\b(qty|quantity)\b/i, col),
    })),
    {
      label: `Jumlahkan semua kolom Qty (${qtyCols.slice(0, 3).join(', ')})`,
      command: prompt.replace(/\b(qty|quantity)\b/i, 'semua Qty'),
    },
  ];

  return {
    question: `Ditemukan beberapa kolom Qty yang berbeda (${qtyCols.join(', ')}). Kolom Qty mana yang ingin Anda jumlahkan?`,
    reason: 'Terdapat lebih dari satu kolom Qty dengan makna berbeda sehingga AI tidak menebak tanpa konfirmasi.',
    options,
  };
}

/**
 * Builds the single unified AiOutputSpecification contract for a plan.
 */
function buildOutputSpec(params: {
  prompt: string;
  steps: AiPlanStep[];
  requestedColumns?: string[];
  strictColumnMode?: boolean;
  includePercentage?: boolean;
  includeRowCount?: boolean;
  includeTotalRow?: boolean;
  includeChart?: boolean;
  includeConclusion?: boolean;
  includeSourceColumn?: boolean;
  exampleFileId?: string;
  requestedFileFormat?: 'xlsx' | 'xls' | 'docx' | 'pdf';
}): AiOutputSpecification {
  const actions = new Set(params.steps.map((s) => s.action));
  let outputType: AiOutputType = 'excel_table';

  if (actions.has('apply_example_format')) outputType = 'example_format';
  else if (actions.has('generate_letter')) outputType = 'official_letter';
  else if (actions.has('generate_report')) outputType = 'word_report';
  else if (actions.has('excel_to_word') || actions.has('fill_word_template') || actions.has('update_word_doc')) {
    outputType = params.includeConclusion ? 'word_report' : 'word_document';
  } else if (actions.has('formula_compatibility_test') || actions.has('audit_fix_formulas')) {
    outputType = 'formula_audit';
  } else if (actions.has('pivot_table')) {
    outputType = 'pivot_table';
  } else if (actions.has('generate_chart') && !actions.has('build_custom_table')) {
    outputType = 'chart';
  } else if (actions.has('compare_diff')) {
    outputType = 'comparison';
  } else if (actions.has('build_custom_table') || actions.has('project_columns')) {
    outputType = 'custom_table';
  } else if (actions.has('recap_summary')) {
    outputType = 'recap';
  } else if (actions.has('combine_sheets')) {
    outputType = 'multi_sheet_excel';
  } else if (actions.has('merge_append') && !actions.has('group_sum')) {
    outputType = 'merged_excel';
  } else if (params.requestedFileFormat === 'pdf') {
    outputType = 'pdf_document';
  }

  return {
    outputType,
    requestedColumns: params.requestedColumns,
    strictColumnMode: Boolean(params.strictColumnMode),
    includePercentage: Boolean(params.includePercentage),
    includeRowCount: Boolean(params.includeRowCount),
    includeTotalRow: Boolean(params.includeTotalRow),
    includeChart: Boolean(params.includeChart),
    includeConclusion: Boolean(params.includeConclusion),
    includeSourceColumn: Boolean(params.includeSourceColumn),
    exampleFileId: params.exampleFileId,
    requestedFileFormat: params.requestedFileFormat,
    originalPrompt: params.prompt,
  };
}

/**
 * Local deterministic Indonesian & English Professional Work Agent Interpreter (100% Free / Offline)
 */
export function interpretCommandLocally(ctx: InterpretContext): AiCommandPlan {
  const prompt = ctx.prompt.trim();
  const lower = prompt.toLowerCase();
  const steps: AiPlanStep[] = [];
  const memory = ctx.memory;

  const promptRefs = extractTemplateReferencesFromPrompt(prompt, ctx.catalog, ctx.uploadedFiles);
  const spreadsheetFiles = ctx.uploadedFiles.filter((f) => f.dataset);
  const wordFiles = ctx.uploadedFiles.filter((f) => f.kind === 'document' && f.rawText);

  const refersToActive =
    /\b(hasil ini|hasil sebelumnya|data ini|tabel ini|hasil tersebut|yang tadi|di atas|lanjutkan|sekarang\s+(?:pisahkan|urutkan|filter|tambahkan|ubah|buat|periksa|cek))\b/i.test(
      lower
    );
  const refersToUploadedFiles =
    /\b(kedua file|dua file|2 file|tiga file|ketiga file|3 file|semua file|file excel|file ini|file yang diupload|file yang saya upload)\b/i.test(
      lower
    );

  // Detect if an uploaded file is being referenced as an EXAMPLE format/template
  const exampleFormatFile = detectExampleFormatFile(prompt, ctx.uploadedFiles);

  const resolvedSources: string[] = [];
  for (const r of promptRefs) {
    if (exampleFormatFile && r === exampleFormatFile.id) continue;
    if (!resolvedSources.includes(r)) resolvedSources.push(r);
  }
  for (const s of ctx.selectedTemplateIds) {
    if (exampleFormatFile && s === exampleFormatFile.id) continue;
    if (!resolvedSources.includes(s)) resolvedSources.push(s);
  }
  // If user explicitly mentions uploaded files ("kedua file ini", "tiga file Excel", "semua file") -> include uploaded spreadsheets.
  // Also prioritize newly uploaded spreadsheet files whenever activeDataset is absent OR came from a different source
  // (e.g., an earlier built-in template run or a replaced upload), while keeping multi-file merged results active!
  const nonExampleSpreadsheets = spreadsheetFiles.filter((f) => !exampleFormatFile || f.id !== exampleFormatFile.id);
  const originId = ctx.activeDataset?.originSourceId;
  const activeFromDifferentSource = Boolean(
    ctx.activeDataset &&
      (ctx.activeDataset.sourceType === 'app-template' ||
        (originId &&
          !originId.startsWith('res-') &&
          !nonExampleSpreadsheets.some(
            (f) => f.id === originId || f.dataset?.id === originId
          )))
  );
  if (refersToUploadedFiles && nonExampleSpreadsheets.length > 0) {
    for (const f of nonExampleSpreadsheets) {
      if (!resolvedSources.includes(f.id)) resolvedSources.push(f.id);
    }
  } else if (
    resolvedSources.length === 0 &&
    nonExampleSpreadsheets.length > 0 &&
    !refersToActive &&
    (!ctx.activeDataset || activeFromDifferentSource)
  ) {
    for (const f of nonExampleSpreadsheets) resolvedSources.push(f.id);
  }

  // Collect ACTUAL column names & numeric columns from target source(s) + origin dataset so parsing
  // adapts flexibly to ANY user-uploaded Excel/CSV file instead of hardcoding ITR/Brand columns!
  const targetDatasetsForColumns: AiDataset[] = [];
  if (resolvedSources.length > 0) {
    for (const ref of resolvedSources) {
      const ds = resolveSourceDataset(ref, ctx.catalog, ctx.uploadedFiles, ctx.activeDataset);
      if (ds) targetDatasetsForColumns.push(ds);
    }
  } else if (ctx.activeDataset) {
    targetDatasetsForColumns.push(ctx.activeDataset);
    if (ctx.activeDataset.originSourceId) {
      const originDs = resolveSourceDataset(
        ctx.activeDataset.originSourceId,
        ctx.catalog,
        ctx.uploadedFiles
      );
      if (originDs && originDs !== ctx.activeDataset) {
        targetDatasetsForColumns.push(originDs);
      }
    }
  } else if (nonExampleSpreadsheets.length > 0) {
    for (const f of nonExampleSpreadsheets) {
      if (f.dataset) targetDatasetsForColumns.push(f.dataset);
    }
  } else {
    const defaultTpl = ctx.catalog.datasetsById.get('tpl-itr');
    if (defaultTpl) targetDatasetsForColumns.push(defaultTpl);
  }

  const availableColumns: string[] = [];
  const availableNumericColumns: string[] = [];
  for (const ds of targetDatasetsForColumns) {
    for (const col of ds.columns) {
      if (!availableColumns.some((c) => normColName(c) === normColName(col))) {
        availableColumns.push(col);
      }
    }
    for (const nc of detectNumericColumns(ds)) {
      if (!availableNumericColumns.some((c) => normColName(c) === normColName(nc))) {
        availableNumericColumns.push(nc);
      }
    }
  }

  // 1. PURE SAVE FORMAT REQUEST: "Simpan format penggabungan ini sebagai format rekap bulanan"
  const saveFormatName = extractSavedFormatName(prompt);
  if (saveFormatName && !/\b(gabungkan|jumlahkan|bandingkan|filter|urutkan)\b/i.test(lower)) {
    return {
      intentSummary: `Menyimpan alur pekerjaan aktif ke Memori sebagai "${saveFormatName}".`,
      engineUsed: 'local',
      steps: [
        ...(ctx.activeDataset
          ? [{ action: 'select_source' as const, label: 'Mempertahankan hasil pekerjaan aktif', sources: ['__ACTIVE__'] }]
          : []),
        {
          action: 'save_format',
          label: `Menyimpan format "${saveFormatName}" ke Memori`,
          formatName: saveFormatName,
        },
      ],
      suggestedFollowUps: [
        `Gunakan ${saveFormatName} untuk kedua file ini`,
        'Download hasil dalam format Excel (.xlsx)',
      ],
    };
  }

  // 1b. FORMULA COMPATIBILITY BENCHMARK REPORT (13 Excel categories)
  const wantsCompatibilityTest =
    /\b(uji kompatibilitas|tes(?:t)?\s+(?:rumus|fungsi)\s*excel|kompatibilitas\s+(?:rumus|fungsi)|daftar\s+(?:rumus|fungsi)\s*excel|laporan\s+kompatibilitas\s+rumus|13\s+kategori)\b/i.test(
      lower
    );
  if (wantsCompatibilityTest) {
    return {
      intentSummary:
        'Menjalankan pengujian langsung kompatibilitas 13 kategori fungsi Excel (HyperFormula + Ekstensi Excel 365 & Database).',
      engineUsed: 'local',
      steps: [
        {
          action: 'formula_compatibility_test',
          label: 'Menjalankan uji kompatibilitas 13 kategori rumus Excel',
        },
      ],
      suggestedFollowUps: [
        'Buat Pivot Table dari template 1 berdasarkan Brand',
        'Temukan barang yang memiliki Qty paling tinggi di template 1',
        'Download laporan ini dalam format Excel (.xlsx)',
      ],
    };
  }

  // 2. PURE SELF-CHECK / AUDIT REQUEST: "Periksa kembali apakah hasil perhitungan sudah benar"
  const wantsFormulaRepair =
    /\b(perbaiki\s+rumus|audit\s+rumus|cek\s+rumus|periksa\s+rumus|rumus\s+(?:yang\s+)?(?:error|salah|rusak))\b/i.test(
      lower
    );
  if (wantsFormulaRepair) {
    return {
      intentSummary:
        'Mengaudit seluruh rumus Excel aktif, melacak dependensi antar-sel, dan memperbaiki error yang dapat dipulihkan secara aman.',
      engineUsed: 'local',
      steps: [
        ...(ctx.activeDataset
          ? [{ action: 'select_source' as const, label: 'Memuat tabel aktif untuk diaudit rumusnya', sources: ['__ACTIVE__'] }]
          : resolvedSources.length > 0
            ? [{ action: 'select_source' as const, label: 'Memuat sumber data untuk audit rumus', sources: [resolvedSources[0]] }]
            : []),
        {
          action: 'audit_fix_formulas',
          label: 'Mengaudit dependensi & memperbaiki rumus Excel yang error',
          autoRepairFormulas: true,
        },
      ],
      suggestedFollowUps: [
        'Download hasil dalam format Excel (.xlsx)',
        'Uji kompatibilitas 13 kategori rumus Excel',
      ],
    };
  }

  const wantsVerifyOnly =
    /\b(periksa kembali|cek kembali|cek ulang|periksa ulang|verifikasi|audit|apakah hasil.*benar|pastikan.*benar|koreksi perhitungan)\b/i.test(
      lower
    ) &&
    !/\b(gabungkan|satukan|jumlahkan|urutkan|filter|pisahkan|buat surat|buat laporan|simpan format|pivot|grafik|chart)\b/i.test(
      lower
    );
  if (wantsVerifyOnly) {
    return {
      intentSummary: 'Menjalankan pemeriksaan otomatis (Self-Check) atas akurasi perhitungan, kelengkapan baris, duplikat, dan struktur dokumen.',
      engineUsed: 'local',
      steps: [
        ...(ctx.activeDataset
          ? [{ action: 'select_source' as const, label: 'Memuat hasil pekerjaan aktif untuk diperiksa', sources: ['__ACTIVE__'] }]
          : []),
        {
          action: 'verify_result',
          label: 'Menjalankan Self-Check akurasi data & rumus',
        },
      ],
      suggestedFollowUps: [
        'Download hasil dalam format Excel (.xlsx)',
        'Ubah hasil ini menjadi laporan Word',
      ],
    };
  }

  // 3. PURE TEMPLATE INSPECTION
  if (
    /\b(daftar template|lihat template|list template|template apa saja|template yang tersedia|struktur kolom)\b/i.test(
      lower
    ) &&
    !/\b(gabung|jumlah|banding|hapus|urut|rekap|word|surat|laporan|download|simpan|vlookup|xlookup)\b/i.test(lower)
  ) {
    return {
      intentSummary: 'Menampilkan daftar seluruh template yang tersimpan beserta struktur kolom dan jumlah barisnya.',
      engineUsed: 'local',
      steps: [
        {
          action: 'inspect_templates',
          label: 'Membaca daftar template tersimpan',
        },
      ],
      suggestedFollowUps: [
        'Gabungkan template 1 dan template 2, lalu jumlahkan Qty berdasarkan Brand',
        'Buat rekapitulasi otomatis dari template 1',
        'Bandingkan template 1 dan template 2 untuk mencari selisih',
      ],
    };
  }

  // 4. APPLY SAVED FORMAT OR LEARNED PATTERN ("Gunakan format rekap bulanan..." / "Gabungkan kedua file ini seperti biasanya")
  const requestedFormatName = extractRequestedFormatToApply(prompt);
  const wantsUsualFormat =
    /\b(seperti biasa|seperti biasanya|format yang biasa|cara yang biasa|pola biasa|pola favorit)\b/i.test(lower);

  if (requestedFormatName) {
    const matchedFmt = memory ? findSavedFormatByName(memory, requestedFormatName) : null;
    if (!matchedFmt && memory) {
      const options = [
        ...memory.savedFormats.slice(0, 3).map((f) => ({
          label: `Gunakan "${f.name}"`,
          command: `Gunakan ${f.name}`,
        })),
        {
          label: 'Gabungkan & jumlahkan Qty berdasarkan Kode Barang',
          command:
            'Gabungkan sumber data ini, kalau ada kode barang yang sama jumlahkan Qty-nya, lalu urutkan dan tambahkan total di bawah',
        },
      ];
      const clarification: AiClarificationPrompt = {
        question: `Format "${requestedFormatName}" belum tersimpan di Memori. Ingin memakai format yang sudah ada atau menjalankan penggabungan standar?`,
        reason: 'Nama format belum ditemukan di daftar Memori Tersimpan.',
        options,
      };
      return {
        intentSummary: `Memerlukan konfirmasi format "${requestedFormatName}".`,
        engineUsed: 'local',
        steps: [],
        clarification,
      };
    }

    const sources =
      resolvedSources.length > 0
        ? resolvedSources
        : spreadsheetFiles.length >= 2
          ? spreadsheetFiles.map((f) => f.id)
          : ['tpl-itr', 'tpl-itr-report'];

    return {
      intentSummary: `Menerapkan format tersimpan "${matchedFmt?.name ?? requestedFormatName}" pada ${sources.length} sumber data.`,
      engineUsed: 'local',
      steps: [
        {
          action: 'apply_saved_format',
          label: `Menerapkan ${matchedFmt?.name ?? requestedFormatName}`,
          formatName: matchedFmt?.name ?? requestedFormatName,
          sources,
        },
      ],
    };
  }

  if (wantsUsualFormat && memory && (memory.savedFormats.length > 0 || memory.learnedPatterns.length > 0)) {
    const preferred = getPreferredLearnedPattern(memory);
    const fallbackSaved = memory.savedFormats[0];
    const sources =
      resolvedSources.length > 0
        ? resolvedSources
        : spreadsheetFiles.length >= 2
          ? spreadsheetFiles.map((f) => f.id)
          : ['tpl-itr', 'tpl-itr-report'];
    return {
      intentSummary: `Menerapkan pola pekerjaan favorit Anda (${preferred?.label ?? fallbackSaved?.name}) secara otomatis.`,
      engineUsed: 'local',
      steps: [
        {
          action: 'apply_saved_format',
          label: `Menerapkan pola favorit "${preferred?.label ?? fallbackSaved?.name}"`,
          formatName: preferred ? undefined : fallbackSaved?.name,
          sources,
        },
      ],
    };
  }

  // 5. CLARIFICATION CHECK when user explicitly asks to process "kedua file" / "tiga file" without uploading enough files or selecting templates
  const explicitlyAsksMultiFile = /\b(kedua file|dua file|2 file|tiga file|ketiga file|3 file)\b/i.test(lower);
  const needsThree = /\b(tiga file|ketiga file|3 file)\b/i.test(lower);
  if (
    explicitlyAsksMultiFile &&
    promptRefs.length === 0 &&
    ctx.selectedTemplateIds.length === 0 &&
    spreadsheetFiles.length < (needsThree ? 3 : 2)
  ) {
    const needed = needsThree ? 3 : 2;
    const clarification: AiClarificationPrompt = {
      question: `Anda menyebutkan ${needed} file Excel, tetapi baru ${spreadsheetFiles.length} file yang di-upload. Apakah Anda ingin meng-upload file terlebih dahulu atau menggunakan Template aplikasi yang tersedia?`,
      reason: 'Sumber file belum lengkap untuk perintah multi-file.',
      options: [
        {
          label: 'Gunakan Template 1 (ITR) & Template 2 (Report)',
          command: `${prompt.replace(/\b(kedua file|dua file|2 file|tiga file|ketiga file|3 file)\b/gi, 'template 1 dan template 2')}`,
        },
        {
          label: 'Gunakan Template 1, 2, & Template 3 (SO)',
          command: 'Gabungkan template 1, template 2, dan template 3 lalu jumlahkan Qty berdasarkan Brand',
        },
        {
          label: 'Lihat daftar template yang tersedia',
          command: 'Lihat daftar template yang tersedia',
        },
      ],
    };
    return {
      intentSummary: 'Meminta konfirmasi sumber file atau template sebelum mengeksekusi.',
      engineUsed: 'local',
      steps: [],
      clarification,
    };
  }

  // Intent flags (informal & formal Indonesian + English)
  const wantsSeparateSheets =
    /\b(masing[\s-]*masing\s+sheet|tiap\s+sheet|setiap\s+sheet|per\s+sheet|beda\s+sheet|sheet\s+berbeda|sheet\s+terpisah|terpisah\s+(?:per|tiap|setiap|masing[\s-]*masing)\s+sheet|multi[\s-]*sheet|banyak\s+sheet|beberapa\s+sheet|sheet\s+sendiri[\s-]*sendiri|sheet[\s-]*nya\s+masing[\s-]*masing|satu\s+sheet\s+per\s+(?:template|file|pilihan))\b/i.test(
      lower
    ) ||
    (/\b(satu\s+file|1\s+file|satu\s+excel|1\s+excel|satu\s+workbook|1\s+workbook)\b/i.test(lower) &&
      /\bsheets?\b/i.test(lower));
  const wantsAllTemplates = /\b(semua\s+template|seluruh\s+template|all\s+templates)\b/i.test(lower);
  const wantsMerge =
    !wantsSeparateSheets &&
    /\b(gabung|gabungkan|satukan|combine|merge|append|konsolidasi)\b/i.test(lower);
  const wantsLookup =
    /\b(vlookup|xlookup|index\s*[\+&]?\s*match|lookup|hubungkan|join|ambil\s+(?:harga|kolom|data|stok|kategori)\b.*\bdari\b)\b/i.test(
      lower
    );
  const wantsCompare =
    /\b(bandingkan|compare|perbandingan|cari data yang berbeda|cari yang berbeda|cari perbedaan|cari selisih|selisih antara|diff)\b/i.test(
      lower
    );
  const wantsCountIf = /\b(countifs?|hitung jumlah baris|hitung berapa|banyaknya data)\b/i.test(lower);
  const wantsSumOrGroup =
    /\b(jumlahkan|jumlahin|sumifs?|sum\b|total\s+qty|totalkan|agregasi|group\s*by|rata-rata|average|kalau ada .* sama.*jumlah|jika ada .* sama.*jumlah)\b/i.test(
      lower
    ) || wantsCountIf;

  // IMPORTANT: "jangan sampai ada kode barang yang dobel, kalau ada kode yang sama jumlahkan Qty-nya"
  // means GROUP & SUM by Kode Barang (do NOT delete duplicates before summing!)
  const wantsSumDuplicates =
    wantsSumOrGroup &&
    /\b(dobel|duplikat|sama|kembar|ganda)\b/i.test(lower);
  const wantsDedup =
    !wantsSumDuplicates &&
    /\b(duplikat|duplicate|hapus ganda|hapus data ganda|data unik|dedup|deduplikasi|jangan sampai ada.*dobel|hapus.*dobel)\b/i.test(
      lower
    );

  const wantsExcludeInactive =
    /\b(tidak aktif|nonaktif|non-aktif|inactive|discontinued|batal)\b/i.test(lower) &&
    /\b(jangan|tanpa|kecuali|keluarkan|hapus|buang|abaikan|exclude)\b/i.test(lower);

  const wantsSplitNoCode =
    /\b(pisahkan|pisah|kelompokkan tersendiri)\b/i.test(lower) &&
    /\b(tidak memiliki kode|tanpa kode|tidak punya kode|kode kosong|kosong kodenya|belum ada kode)\b/i.test(lower);

  const wantsSplitCondition =
    !wantsSplitNoCode &&
    /\b(pisahkan|pisah)\b/i.test(lower) &&
    /(>=|<=|!=|>|<|=|di atas|diatas|lebih dari|lebih besar|di bawah|dibawah|kurang dari)/i.test(lower);

  const wantsRecap = /\b(rekap|rekapitulasi|ringkasan otomatis|summary otomatis)\b/i.test(lower);
  const wantsFilter =
    !wantsSplitCondition &&
    !wantsSplitNoCode &&
    /\b(filter|saring|tampilkan hanya|ambil hanya|hanya yang|hanya|khusus|dimana|where)\b/i.test(lower);
  const wantsSort =
    /\b(urutkan|urutin|sort|sorting|terbesar|terkecil|ranking|peringkat)\b/i.test(lower) ||
    (/\b(kelompokkan|rapikan)\s+berdasarkan\b/i.test(lower) && !wantsSumOrGroup && !wantsRecap);

  const hasActiveWordDoc = Boolean(ctx.activeDocument || ctx.activeDocumentTitle);
  const wantsUpdateWordWithTotals =
    hasActiveWordDoc &&
    /\b(tambahkan tabel total|tambah tabel total|tabel total keseluruhan|perbarui dokumen|update dokumen|tambahkan ringkasan total)\b/i.test(
      lower
    );

  const wantsTotalRow =
    !wantsUpdateWordWithTotals &&
    /\b(tambahkan total|tambah total|baris total|grand total|total di (bagian )?bawah|jumlah di bawah|tabel total keseluruhan)\b/i.test(
      lower
    );
  const wantsConditional =
    /\b(rumus if|rumus ifs|\bif\b|\bifs\b|kategori jika|status jika|tandai jika)\b/i.test(lower) &&
    /\b(jika|if|apabila)\b/i.test(lower);
  const wantsFillWordTemplate =
    wordFiles.length > 0 &&
    /\b(isi template|isi dokumen|isi surat|gunakan template word|word yang diupload)\b/i.test(lower);
  const wantsLetter =
    /\b(surat resmi|buat surat|surat pemberitahuan|surat pengiriman|surat konfirmasi|memo resmi)\b/i.test(lower);
  const wantsExcelToWord =
    /\b(ubah.*word|konversi.*word|jadikan.*word|ke dokumen word|ke word|format word|ekspor.*word|laporan excel dan word|excel dan word|word dan excel)\b/i.test(
      lower
    );
  const wantsReport =
    /\b(buat(?:kan)? laporan|laporan akhir|laporan resmi|laporan operasional|laporan berdasarkan|dokumen laporan|laporan word)\b/i.test(
      lower
    );
  const wantsPivotTable = /\b(pivot\s*table|tabel\s*pivot|buat\s*pivot|ringkasan\s*pivot)\b/i.test(lower);
  const wantsWorkdays =
    /\b(hari\s*kerja|networkdays|working\s*days|selisih\s*hari\s*kerja|jumlah\s*hari\s*kerja)\b/i.test(
      lower
    );
  const wantsFindExtreme =
    /\b(paling\s+tinggi|tertinggi|paling\s+besar|paling\s+banyak|terbanyak|paling\s+rendah|terendah|paling\s+kecil|paling\s+sedikit|top\s+\d+)\b/i.test(
      lower
    ) &&
    !/\b(urutkan|sort|sorting|dari\s+terbesar\s+ke\s+terkecil|dari\s+terkecil\s+ke\s+terbesar)\b/i.test(lower);
  const wantsTextToColumns =
    /\b(text\s*to\s*columns?|pisahkan\s+kolom|pecah\s+kolom|split\s+column)\b/i.test(lower);
  const wantsFlashFill = /\b(flash\s*fill|isi\s+otomatis\s+pola|ekstrak\s+(?:prefiks|sufiks|inisial|tahun|angka))\b/i.test(
    lower
  );
  const explicitFormulaMatch = prompt.match(/(?:rumus|formula)\s*[:=]?\s*(=\s*[A-Za-z0-9_.$:(),"'+\-*/^&<>=!\s{}]+)/i)
    ?? prompt.match(/(?:^|\s)(=[A-Z][A-Z0-9_.]*\([^)]*\)(?:[+\-*/&][^,.\n]*)?)/);
  const wantsChart =
    /\b(grafik|chart|diagram\s*(?:batang|garis|lingkaran|pie)|bar\s*chart|line\s*chart|pie\s*chart|visualisasi)\b/i.test(
      lower
    );
  const dateFormatStyleIntent = detectDateFormatStyleIntent(prompt);
  const wantsExcelFeatures =
    !dateFormatStyleIntent &&
    /\b(conditional\s*formatting|format\s*bersyarat|sorot\s+(?:nilai|sel|baris)|highlight|data\s*validation|dropdown\s*list|validasi\s*data|named\s*range|rentang\s*bernama|freeze\s*panes?|bekukan\s*(?:baris|header|kolom)|sheet\s*protection|lindungi\s*sheet|proteksi\s*sheet|kunci\s*sheet|excel\s*table|format\s*(?:rupiah|mata\s*uang|currency|persen|percent|tanggal))\b/i.test(
      lower
    );

  const wantsSaveTemplate =
    /\b(simpan (hasil )?(ini )?(sebagai|jadi) template|jadikan template baru|save template)\b/i.test(lower);
  const wantsDownloadXlsLegacy =
    /\b(download|unduh|ekspor|export)\b.*\b(\.xls\b|excel\s*97|excel\s*lama)\b/i.test(lower) &&
    !/\.xlsx\b/i.test(lower);
  const wantsDownloadExcel =
    !wantsDownloadXlsLegacy &&
    /\b(download|unduh|ekspor|export)\b.*\b(excel|xlsx)\b|\bformat excel\b/i.test(lower) &&
    !exampleFormatFile;
  const wantsDownloadWord =
    /\b(download|unduh|ekspor|export)\b.*\b(word|docx)\b/i.test(lower);
  const wantsDownloadPdf =
    /\b(download|unduh|ekspor|export)\b.*\b(pdf)\b|\bformat pdf\b/i.test(lower);

  // Exact instruction signals (zero-assumption opt-in flags)
  const requestedColSpec = extractRequestedColumns(prompt, availableColumns);
  const addPctIntent = !requestedColSpec ? detectAddPercentageIntent(prompt) : null;
  const wantsRowCount =
    wantsCountIf || /\b(jumlah\s+baris|jumlah\s+transaksi|banyaknya\s+data|jumlah\s+data)\b/i.test(lower);
  const wantsPercentage =
    Boolean(addPctIntent) ||
    Boolean(requestedColSpec?.columns.some((c) => /persen|kontribusi|proporsi|share|pct|%/i.test(c))) ||
    /\b(persentase|persen|kontribusi)\b|%/i.test(lower);
  const wantsSourceColumn = /\b(kolom\s+sumber|sumber\s+data|asal\s+file|asal\s+template)\b/i.test(lower);
  const wantsConclusion = /\b(kesimpulan|ringkasan\s+eksekutif|analisis\s+singkat|insight|rekomendasi)\b/i.test(lower);
  const wantsOnlyDifferences =
    wantsCompare &&
    /\b(hanya.*berbeda|hanya.*selisih|tampilkan\s+perbedaan|cari\s+data\s+yang\s+berbeda|cari\s+perbedaan|perbedaan\s+qty|selisih\s+saja)\b/i.test(
      lower
    );
  const wantsFinalExecutiveReport = /\blaporan\s+akhir(?:nya)?\b/i.test(lower);

  // SMART CLARIFICATION CHECK: Multiple distinct/opposing Qty columns when user generically says "jumlahkan Qty"
  if (wantsSumOrGroup && !requestedColSpec && !wantsPivotTable && !wantsRecap && !exampleFormatFile) {
    const qtySources =
      resolvedSources.length > 0
        ? resolvedSources
        : ctx.activeDataset
          ? ['__ACTIVE__']
          : [];
    const extractedGroups = extractGroupByColumns(prompt, availableColumns);
    const qtyClarification = detectAmbiguousQtyClarification(
      prompt,
      qtySources,
      ctx,
      extractedGroups.length > 0
    );
    if (qtyClarification) {
      return {
        intentSummary: 'Memerlukan konfirmasi kolom Qty sebelum menjumlahkan data.',
        engineUsed: 'local',
        steps: [],
        clarification: qtyClarification,
      };
    }
  }

  const ensureSources = (minNeeded: number): string[] => {
    if (resolvedSources.length >= minNeeded) return resolvedSources;
    if (minNeeded === 1) {
      if (ctx.activeDataset) return ['__ACTIVE__'];
      if (spreadsheetFiles[0]) return [spreadsheetFiles[0].id];
      return ['tpl-itr'];
    }
    const fallback = [...resolvedSources];
    if (spreadsheetFiles.length >= minNeeded && fallback.length === 0) {
      return spreadsheetFiles.map((f) => f.id);
    }
    if (ctx.activeDataset && fallback.length === 1) {
      return ['__ACTIVE__', fallback[0]];
    }
    for (const defId of ['tpl-itr', 'tpl-itr-report', 'tpl-so']) {
      if (fallback.length < minNeeded && !fallback.includes(defId)) fallback.push(defId);
    }
    return fallback;
  };

  // STEP 1: Source acquisition (Multi-Sheet Workbook / Merge / Lookup / Compare / Select)
  if (wantsSeparateSheets) {
    let sheetSources = [...resolvedSources];
    if (sheetSources.length === 0 && wantsAllTemplates) {
      sheetSources = ctx.catalog.descriptors.map((d) => d.id);
    }
    if (nonExampleSpreadsheets.length > 0 && (sheetSources.length < 2 || refersToUploadedFiles)) {
      for (const f of nonExampleSpreadsheets) {
        if (!sheetSources.includes(f.id)) sheetSources.push(f.id);
      }
    }
    if (sheetSources.length === 0) {
      const clarification: AiClarificationPrompt = {
        question:
          'Belum ada template yang dicentang atau file yang di-upload. Pilihan mana yang ingin dijadikan 1 file Excel dengan masing-masing sheet?',
        reason: 'Dibutuhkan minimal 1 template yang dicentang atau file upload untuk membuat workbook multi-sheet.',
        options: [
          {
            label: 'Template 1 (ITR), Template 2 (Report) & Template 3 (SO)',
            command:
              'Buatkan hasil dari template 1, template 2, dan template 3 menjadi satu file namun masing-masing sheet',
          },
          {
            label: `Semua Template Tersimpan (${ctx.catalog.descriptors.length} sheet)`,
            command: 'Buatkan hasil dari semua template menjadi satu file namun masing-masing sheet',
          },
          {
            label: 'Lihat daftar template yang tersedia',
            command: 'Lihat daftar template yang tersedia',
          },
        ],
      };
      return {
        intentSummary: 'Meminta pilihan template atau file untuk dijadikan 1 file Excel multi-sheet.',
        engineUsed: 'local',
        steps: [],
        clarification,
      };
    }

    steps.push({
      action: 'combine_sheets',
      label: `Menyatukan ${sheetSources.length} pilihan ke dalam 1 file Excel (masing-masing sheet terpisah)`,
      sources: sheetSources,
    });
  } else {
    const isFreshMultiMerge = wantsMerge || (resolvedSources.length >= 2 && !wantsCompare && !wantsLookup);

    if (wantsCompare && !wantsMerge) {
      const sources = ensureSources(2);
      const groupCols = extractGroupByColumns(prompt, availableColumns);
      steps.push({
        action: 'compare_diff',
        label: 'Membandingkan dua sumber data & mendeteksi perbedaan',
        sources: sources.slice(0, 2),
        keyColumn: groupCols[0],
        onlyDifferences: wantsOnlyDifferences,
      });
    } else if (wantsLookup && !wantsMerge) {
      const sources = ensureSources(2);
      const groupCols = extractGroupByColumns(prompt, availableColumns);
      const valueColumns = extractLookupValueColumns(prompt);
      const lookupMode = /index\s*[\+&]?\s*match/i.test(lower)
        ? 'INDEX_MATCH'
        : /vlookup/i.test(lower)
          ? 'VLOOKUP'
          : 'XLOOKUP';
      steps.push({
        action: 'join_lookup',
        label: `Menjalankan ${lookupMode} antar sumber data`,
        sources: sources.slice(0, 2),
        keyColumn: groupCols[0],
        valueColumns,
        lookupMode,
      });
    } else if (isFreshMultiMerge) {
      const minSources = needsThree ? 3 : Math.max(2, resolvedSources.length);
      const sources = ensureSources(minSources);
      steps.push({
        action: 'merge_append',
        label: `Menggabungkan ${sources.length} sumber data dengan penyelarasan kolom otomatis`,
        sources,
        includeSourceColumn: wantsSourceColumn,
      });
    } else if (resolvedSources.length === 1 && !refersToActive) {
      steps.push({
        action: 'select_source',
        label: 'Memuat sumber data pilihan',
        sources: [resolvedSources[0]],
      });
    } else if (ctx.activeDataset) {
      steps.push({
        action: 'select_source',
        label: 'Melanjutkan dari hasil kerja aktif sebelumnya',
        sources: ['__ACTIVE__'],
      });
    } else if (!wantsLetter && !wantsFillWordTemplate) {
      steps.push({
        action: 'select_source',
        label: 'Memuat Template 1 (ITR) sebagai sumber awal',
        sources: ['tpl-itr'],
      });
    }
  }

  // Apply persistent user preference rules automatically on fresh datasets (unless user explicitly requested otherwise)
  const prefExcludesInactive =
    memory?.preferences.some(
      (p) => p.enabled && /\b(tidak aktif|nonaktif|inactive)\b/i.test(`${p.label} ${p.instruction}`)
    ) ?? false;
  const prefAddsTotal =
    memory?.preferences.some(
      (p) => p.enabled && /\b(grand total|baris total|selalu total)\b/i.test(`${p.label} ${p.instruction}`)
    ) ?? false;

  // STEP 2: Exclude inactive items
  const isFreshMergeStep = steps.some((s) => s.action === 'merge_append');
  if (wantsExcludeInactive || (prefExcludesInactive && isFreshMergeStep && !/\btermasuk.*tidak aktif\b/i.test(lower))) {
    steps.push({
      action: 'exclude_inactive',
      label: 'Menyaring & mengeluarkan barang berstatus tidak aktif',
    });
  }

  // STEP 3: Split rows (no-code separation OR threshold split like "Qty > 100")
  const parsedFilters = parseFilterExpression(prompt, availableColumns);
  if (wantsSplitNoCode) {
    steps.push({
      action: 'split_rows',
      label: 'Memisahkan barang yang tidak memiliki kode barang',
      filters: [{ column: 'Kode Barang', operator: 'is_not_empty', value: '' }],
      splitSecondaryLabel: 'Barang Tanpa Kode',
    });
  } else if (wantsSplitCondition && parsedFilters.length > 0) {
    const condDesc = parsedFilters
      .map((f) => `${f.column} ${f.operator === 'gt' ? '>' : f.operator === 'lt' ? '<' : f.operator} ${f.value}`)
      .join(' & ');
    steps.push({
      action: 'split_rows',
      label: `Memisahkan data berdasarkan kriteria (${condDesc})`,
      filters: parsedFilters,
      splitSecondaryLabel: `Data Lainnya (Di Luar ${condDesc})`,
    });
  }

  // STEP 4: Deduplication (only when NOT summing duplicates)
  if (wantsDedup) {
    const groupCols = extractGroupByColumns(prompt, availableColumns);
    steps.push({
      action: 'deduplicate',
      label: 'Mendeteksi dan menghapus data duplikat',
      groupBy: groupCols.length > 0 ? groupCols : undefined,
    });
  }

  // STEP 5: Filtering (keep ALL original columns of the file!)
  if (wantsFilter && parsedFilters.length > 0 && !wantsSumOrGroup && !wantsRecap && !requestedColSpec) {
    steps.push({
      action: 'filter_rows',
      label: 'Menyaring data sesuai kriteria',
      filters: parsedFilters,
    });
  }

  // STEP 6: Conditional IF / IFS column
  if (wantsConditional) {
    const condSpec = extractConditionalSpec(prompt);
    if (condSpec) {
      steps.push({
        action: 'conditional_column',
        label: 'Menghitung kolom bersyarat (IF / IFS)',
        outputColumn: condSpec.outputColumn,
        conditionalRules: condSpec.rules,
        defaultLabel: condSpec.defaultLabel,
      });
    }
  }

  // STEP 7: Exact Custom Table / Example Template Replication / Advanced Excel Ops / Recap / SUM
  if (exampleFormatFile && exampleFormatFile.kind === 'spreadsheet') {
    steps.push({
      action: 'apply_example_format',
      label: `Mengikuti format & struktur file contoh "${exampleFormatFile.name}"`,
      exampleFileId: exampleFormatFile.id,
    });
  } else if (requestedColSpec) {
    if (requestedColSpec.isProjectionOnly && !requestedColSpec.columns.some((c) => /^(total|jumlah|rata|persen|kontribusi)/i.test(c))) {
      if (!wantsSplitCondition && parsedFilters.length > 0) {
        steps.push({
          action: 'filter_rows',
          label: 'Menyaring data sesuai kriteria',
          filters: parsedFilters,
        });
      }
      steps.push({
        action: 'project_columns',
        label: `Menampilkan tepat ${requestedColSpec.columns.length} kolom (${requestedColSpec.columns.join(', ')})`,
        requestedColumns: requestedColSpec.columns,
      });
    } else {
      steps.push({
        action: 'build_custom_table',
        label: `Membuat tabel tepat ${requestedColSpec.columns.length} kolom (${requestedColSpec.columns.join(', ')})`,
        requestedColumns: requestedColSpec.columns,
        groupBy: requestedColSpec.forceGrouped ? [requestedColSpec.columns[0]] : undefined,
        filters: !wantsSplitCondition && parsedFilters.length > 0 ? parsedFilters : undefined,
        includeTotalRow: wantsTotalRow,
      });
    }
  } else if (wantsPivotTable) {
    const groupCols = extractGroupByColumns(prompt, availableColumns);
    const pivotValCols = extractValueColumnsFromPrompt(prompt, availableNumericColumns, groupCols);
    const pivotAgg: AiPlanStep['pivotAgg'] = /\b(rata-rata|average|avg)\b/i.test(lower)
      ? 'AVG'
      : /\b(jumlah\s+baris|count|hitung\s+berapa)\b/i.test(lower)
        ? 'COUNT'
        : /\b(maks|max|tertinggi)\b/i.test(lower)
          ? 'MAX'
          : /\b(min|terendah)\b/i.test(lower)
            ? 'MIN'
            : 'SUM';
    steps.push({
      action: 'pivot_table',
      label: `Membuat Pivot Table (${pivotAgg}) berdasarkan ${groupCols[0] || 'kolom kategori utama'}`,
      pivotRowColumn: groupCols[0],
      pivotColColumn: groupCols[1],
      pivotValueColumn: pivotValCols[0],
      pivotAgg,
      includeRowCount: wantsRowCount,
      includePercentage: wantsPercentage,
      includeChart: wantsChart,
    });
  } else if (wantsWorkdays) {
    steps.push({
      action: 'workdays_calc',
      label: 'Menghitung jumlah hari kerja dengan rumus Excel =NETWORKDAYS()',
      outputColumn: 'Hari Kerja (NETWORKDAYS)',
    });
  } else if (wantsFindExtreme) {
    const isMin = /\b(paling\s+rendah|terendah|paling\s+kecil|paling\s+sedikit)\b/i.test(lower);
    const topMatch = prompt.match(/\btop\s+(\d{1,2})\b/i);
    const valCols = extractValueColumnsFromPrompt(prompt, availableNumericColumns);
    steps.push({
      action: 'find_extreme',
      label: `Menemukan data dengan nilai ${isMin ? 'terendah' : 'tertinggi'} (rumus Excel =RANK)`,
      valueColumns: valCols.length > 0 ? valCols : undefined,
      extremeMode: isMin ? 'min' : 'max',
      extremeTopN: topMatch ? Number(topMatch[1]) : 5,
    });
  } else if (wantsTextToColumns) {
    const colM = prompt.match(/\bkolom\s+["']?([a-zA-Z0-9\s/_-]{2,28}?)["']?(?=\s+(?:berdasarkan|dengan|pemisah|delimiter|$))/i);
    const delM = prompt.match(/\b(?:pemisah|delimiter|berdasarkan|tanda)\s+["']([^"']+)["']/i);
    steps.push({
      action: 'text_to_columns',
      label: 'Memisahkan teks menjadi beberapa kolom (Text to Columns)',
      sourceColumn: colM?.[1]?.trim(),
      delimiter: delM?.[1],
    });
  } else if (wantsFlashFill) {
    const pattern: AiPlanStep['flashFillPattern'] = /\b(kapital|upper|huruf\s*besar)\b/i.test(lower)
      ? 'upper'
      : /\b(proper|rapi|title)\b/i.test(lower)
        ? 'proper'
        : /\b(inisial|initial)\b/i.test(lower)
          ? 'initials'
          : /\b(tahun|year)\b/i.test(lower)
            ? 'year'
            : /\b(angka|digit|nomor)\b/i.test(lower)
              ? 'digits'
              : /\b(sufiks|suffix|belakang|akhir)\b/i.test(lower)
                ? 'suffix'
                : 'prefix';
    steps.push({
      action: 'flash_fill',
      label: `Menjalankan Flash Fill otomatis (pola ${pattern})`,
      flashFillPattern: pattern,
    });
  } else if (explicitFormulaMatch && explicitFormulaMatch[1]) {
    const rawFormula = explicitFormulaMatch[1].trim().replace(/[.,;]+$/, '');
    const outColM = prompt.match(/\b(?:kolom|bernama|sebagai)\s+["']?([a-zA-Z0-9\s/_()-]{2,30})["']?(?=\s*(?:dengan|=|$))/i);
    steps.push({
      action: 'apply_formula_column',
      label: `Menerapkan rumus Excel ${rawFormula} ke seluruh baris`,
      outputColumn: outColM?.[1]?.trim() || 'Hasil Rumus',
      formulaTemplate: rawFormula,
    });
  } else if (wantsRecap && !wantsSumOrGroup) {
    const groupCols = extractGroupByColumns(prompt, availableColumns);
    const valueColumns = extractValueColumnsFromPrompt(prompt, availableNumericColumns, groupCols);
    steps.push({
      action: 'recap_summary',
      label: `Membuat rekap berdasarkan ${groupCols.join(', ') || 'kolom utama file'}`,
      groupBy: groupCols.length > 0 ? groupCols : undefined,
      valueColumns: valueColumns.length > 0 ? valueColumns : undefined,
      filters: !wantsSplitCondition && parsedFilters.length > 0 ? parsedFilters : undefined,
      includePercentage: wantsPercentage,
      includeRowCount: wantsRowCount,
      includeTotalRow: wantsTotalRow,
    });
  } else if (wantsSumOrGroup) {
    const groupCols = extractGroupByColumns(prompt, availableColumns);
    let aggregation: AiPlanStep['aggregation'] = 'SUM';
    if (/\bcountifs\b/i.test(lower)) aggregation = 'COUNTIFS';
    else if (wantsCountIf) aggregation = 'COUNTIF';
    else if (/\bsumifs\b/i.test(lower)) aggregation = 'SUMIFS';
    else if (/\b(rata-rata|average|avg)\b/i.test(lower)) aggregation = 'AVG';
    else if (/\bsumif\b/i.test(lower) || (!wantsSplitCondition && parsedFilters.length > 0)) aggregation = 'SUMIF';

    const valueColumns = extractValueColumnsFromPrompt(prompt, availableNumericColumns, groupCols);

    steps.push({
      action: 'group_sum',
      label: `Menghitung ${aggregation} berdasarkan ${groupCols.join(', ') || 'kelompok utama'}`,
      groupBy: groupCols.length > 0 ? groupCols : undefined,
      valueColumns: valueColumns.length > 0 ? valueColumns : undefined,
      aggregation,
      filters: !wantsSplitCondition && parsedFilters.length > 0 ? parsedFilters : undefined,
      includeRowCount: wantsRowCount,
    });
  } else if (
    parsedFilters.length > 0 &&
    !wantsConditional &&
    !wantsFilter &&
    !wantsSplitCondition &&
    !wantsSplitNoCode &&
    !wantsExcelFeatures
  ) {
    steps.push({
      action: 'filter_rows',
      label: 'Menerapkan filter kriteria pada data',
      filters: parsedFilters,
    });
  }

  // STEP 7a: In-place Percentage Column addition ("Tambahkan persentase" on active table)
  if (addPctIntent && !wantsPivotTable) {
    steps.push({
      action: 'add_percentage_column',
      label: `Menambahkan kolom "${addPctIntent.outputColumn}" pada tabel aktif`,
      outputColumn: addPctIntent.outputColumn,
    });
  }

  // STEP 7a-2: Explicit column exclusion ("Jangan masukkan kolom nama supplier", "Hapus kolom Status")
  const excludedCols = extractExcludedColumns(prompt);
  if (excludedCols.length > 0) {
    steps.push({
      action: 'exclude_columns',
      label: `Mengecualikan kolom ${excludedCols.join(', ')}`,
      excludedColumns: excludedCols,
    });
  }

  // STEP 7a-3: Convert DD.MM.YY dates into Indonesian words ("tulisan huruf", e.g. 10.04.19 -> "10 April 2019")
  if (dateFormatStyleIntent) {
    steps.push({
      action: 'format_dates',
      label: `Mengubah format tanggal (DD.MM.YY) menjadi ${describeDateFormatStyle(dateFormatStyleIntent)}`,
      dateFormatStyle: dateFormatStyleIntent,
    });
  }

  // STEP 7b: Advanced Excel Workbook Features (Conditional Formatting, Validation, Named Range, Freeze, Protect, Format)
  if (wantsExcelFeatures) {
    const featStep: AiPlanStep = {
      action: 'configure_excel_features',
      label: 'Menerapkan fitur profesional Excel (.xlsx)',
    };
    if (/\b(conditional\s*formatting|format\s*bersyarat|sorot|highlight)\b/i.test(lower)) {
      const f = parsedFilters[0];
      featStep.conditionalFormatRule = {
        column: f?.column || 'qty',
        operator:
          f?.operator === 'gt' || f?.operator === 'gte' || f?.operator === 'lt' || f?.operator === 'lte' || f?.operator === 'eq'
            ? f.operator
            : 'gt',
        value: f ? Number(f.value) || f.value : 50,
        style: f?.operator === 'lt' || f?.operator === 'lte' ? 'danger' : 'positive',
        label: f ? `${f.column} ${f.operator} ${f.value}` : 'Nilai Tinggi (> 50)',
      };
    }
    if (/\b(data\s*validation|dropdown\s*list|validasi\s*data)\b/i.test(lower)) {
      const colM = prompt.match(/\bkolom\s+["']?([a-zA-Z0-9\s/_-]{2,26})["']?/i);
      featStep.dataValidationRule = {
        column: colM?.[1]?.trim() || 'Status',
        type: 'list',
        promptTitle: 'Pilihan Valid',
        promptMessage: 'Pilih nilai dari daftar dropdown.',
      };
    }
    if (/\b(named\s*range|rentang\s*bernama)\b/i.test(lower)) {
      const nrM = prompt.match(/\b(?:named\s*range|rentang\s*bernama)\s+["']?([A-Za-z_][A-Za-z0-9_]{1,28})["']?/i);
      featStep.namedRangeName = nrM?.[1] || 'DataQtyRange';
    }
    if (/\b(freeze\s*panes?|bekukan\s*(?:baris|header|kolom))\b/i.test(lower)) {
      featStep.freezePanes = {
        rows: 1,
        cols: /\bkolom\b/i.test(lower) ? 1 : 0,
      };
    }
    if (/\b(sheet\s*protection|lindungi\s*sheet|proteksi\s*sheet|kunci\s*sheet)\b/i.test(lower)) {
      featStep.protectSheet = true;
    }
    if (/\b(excel\s*table|tabel\s*excel)\b/i.test(lower)) {
      featStep.asExcelTable = true;
    }
    if (/\bformat\s*(?:rupiah|mata\s*uang|currency)\b/i.test(lower)) {
      featStep.numberFormat = { column: 'harga', format: 'currency' };
    } else if (/\bformat\s*(?:persen|percent)\b/i.test(lower)) {
      featStep.numberFormat = { column: 'kontribusi', format: 'percent' };
    } else if (/\bformat\s*tanggal\b/i.test(lower)) {
      featStep.numberFormat = { column: 'date', format: 'date' };
    }
    steps.push(featStep);
  }

  // STEP 7c: Interactive Chart / Graph
  if (wantsChart) {
    const chartType: 'bar' | 'line' | 'pie' = /\b(pie|lingkaran|donat)\b/i.test(lower)
      ? 'pie'
      : /\b(garis|line|tren|trend)\b/i.test(lower)
        ? 'line'
        : 'bar';
    const groupCols = extractGroupByColumns(prompt, availableColumns);
    steps.push({
      action: 'generate_chart',
      label: `Membuat visualisasi grafik (${chartType.toUpperCase()})`,
      chartType,
      groupBy: groupCols.length > 0 ? groupCols : undefined,
    });
  }

  // STEP 8: Sorting
  if (wantsSort) {
    const sortSpec = extractSortSpec(prompt, availableColumns, availableNumericColumns);
    steps.push({
      action: 'sort_rows',
      label: `Mengurutkan data ${sortSpec.sortBy ? `berdasarkan ${sortSpec.sortBy} ` : ''}(${
        sortSpec.direction === 'desc' ? 'terbesar ke terkecil' : 'terkecil ke terbesar / A-Z'
      })`,
      sortBy: sortSpec.sortBy,
      sortDirection: sortSpec.direction,
    });
  }

  // STEP 9: Bottom Grand Total Row or In-place Word Document update
  // Only add TOTAL row when explicitly requested, via saved user preference, or explicit "laporan akhir"
  const alreadyAddedTotalInCustom = steps.some(
    (s) => (s.action === 'build_custom_table' || s.action === 'recap_summary') && s.includeTotalRow
  );
  if (wantsUpdateWordWithTotals) {
    steps.push({
      action: 'update_word_doc',
      label: 'Menambahkan tabel total keseluruhan ke dokumen Word aktif',
    });
  } else if (
    !alreadyAddedTotalInCustom &&
    (wantsTotalRow ||
      (prefAddsTotal && !wantsUpdateWordWithTotals && (wantsMerge || wantsSumOrGroup)) ||
      (wantsFinalExecutiveReport && (wantsMerge || wantsSumOrGroup || wantsSort)))
  ) {
    steps.push({
      action: 'add_total_row',
      label: 'Menambahkan baris Grand Total di bagian bawah',
    });
  }

  // STEP 10: Word / Letter / Report generation (can co-exist with Excel output!)
  if (wantsFillWordTemplate) {
    steps.push({
      action: 'fill_word_template',
      label: 'Mengisi template dokumen Word dengan data aktif',
      docBodyNotes: prompt,
    });
  } else if (wantsLetter) {
    const recipientMatch = prompt.match(
      /\b(?:kepada|untuk|ke)\s+([A-Za-z0-9\s.&,-]{3,48}?)(?=\s+(?:tentang|perihal|mengenai|terkait|dengan|dari|menggunakan)|$)/i
    );
    const subjectMatch = prompt.match(
      /\b(?:tentang|perihal|mengenai|terkait)\s+([A-Za-z0-9\s.&,-]{3,70}?)(?=\s+(?:menggunakan|dari|download)|$)/i
    );
    steps.push({
      action: 'generate_letter',
      label: 'Menyusun dokumen Surat Resmi PT. YUNA ASIA',
      docRecipient: recipientMatch?.[1]?.trim(),
      docSubject: subjectMatch?.[1]?.trim(),
    });
  } else if (wantsReport) {
    steps.push({
      action: 'generate_report',
      label: wantsConclusion
        ? 'Menyusun laporan Word lengkap dengan tabel & kesimpulan'
        : 'Menyusun laporan operasional akhir (Word & Excel siap unduh)',
      includeConclusion: true,
      exampleFileId: exampleFormatFile?.kind === 'document' ? exampleFormatFile.id : undefined,
    });
  } else if (wantsExcelToWord) {
    steps.push({
      action: 'excel_to_word',
      label: wantsConclusion
        ? 'Mengonversi data ke laporan Word dengan tabel & kesimpulan'
        : 'Mengonversi data tabel ke dokumen Word (.docx)',
      includeConclusion: wantsConclusion,
      exampleFileId: exampleFormatFile?.kind === 'document' ? exampleFormatFile.id : undefined,
    });
  }

  // STEP 11: Save workflow format OR custom template
  if (saveFormatName) {
    steps.push({
      action: 'save_format',
      label: `Menyimpan alur ini sebagai "${saveFormatName}"`,
      formatName: saveFormatName,
    });
  }
  if (wantsSaveTemplate) {
    const nameMatch = prompt.match(
      /\btemplate\s+(?:baru\s+)?(?:bernama\s+|dengan nama\s+)?["']?([A-Za-z0-9\s._-]{2,40})["']?$/i
    );
    steps.push({
      action: 'save_template',
      label: 'Menyimpan hasil pekerjaan sebagai template baru',
      saveTemplateName: nameMatch?.[1]?.trim(),
    });
  }

  // STEP 12: Explicit download request
  let requestedFileFormat: 'xlsx' | 'xls' | 'docx' | 'pdf' | undefined;
  if (wantsDownloadXlsLegacy) {
    requestedFileFormat = 'xls';
    steps.push({
      action: 'export_file',
      label: 'Menyiapkan unduhan file Excel 97–2003 (.xls)',
      exportFormat: 'xls',
    });
  } else if (wantsDownloadExcel) {
    requestedFileFormat = 'xlsx';
    steps.push({
      action: 'export_file',
      label: 'Menyiapkan unduhan file Excel (.xlsx)',
      exportFormat: 'xlsx',
    });
  } else if (wantsDownloadWord) {
    requestedFileFormat = 'docx';
    steps.push({
      action: 'export_file',
      label: 'Menyiapkan unduhan dokumen Word (.docx)',
      exportFormat: 'docx',
    });
  } else if (wantsDownloadPdf) {
    requestedFileFormat = 'pdf';
    steps.push({
      action: 'export_file',
      label: 'Menyiapkan unduhan dokumen PDF (.pdf)',
      exportFormat: 'pdf',
    });
  }

  // IMPORTANT: Zero-assumption rule! Do NOT inject unrequested recap_summary if user only loaded/merged/exported data.
  const outputSpec = buildOutputSpec({
    prompt,
    steps,
    requestedColumns: requestedColSpec?.columns,
    strictColumnMode: Boolean(requestedColSpec && !addPctIntent),
    includePercentage: wantsPercentage,
    includeRowCount: wantsRowCount,
    includeTotalRow:
      wantsTotalRow ||
      wantsFinalExecutiveReport ||
      steps.some(
        (s) =>
          s.action === 'add_total_row' ||
          s.action === 'pivot_table' ||
          (s.action === 'recap_summary' && Boolean(s.includeTotalRow))
      ),
    includeChart: wantsChart,
    includeConclusion: wantsConclusion || wantsReport,
    includeSourceColumn: wantsSourceColumn,
    exampleFileId: exampleFormatFile?.id,
    requestedFileFormat,
  });

  return {
    intentSummary: steps.map((s) => s.label).join(' → '),
    engineUsed: 'local',
    steps,
    outputSpec,
  };
}

/**
 * Calls server-side Gemini API (/api/ai/interpret) sending ONLY compact metadata + memory summary (never raw rows).
 * Propagates genuine server/API errors clearly (never fakes Gemini output).
 */
export async function interpretCommandWithGemini(
  ctx: InterpretContext,
  model: Exclude<AiEngineMode, 'local'>
): Promise<AiCommandPlan> {
  const payload = {
    prompt: ctx.prompt,
    model,
    selectedTemplateIds: ctx.selectedTemplateIds,
    templates: ctx.catalog.descriptors.map((d) => ({
      id: d.id,
      index: d.index,
      name: d.name,
      description: d.description,
      rowCount: d.rowCount,
      columns: d.columns.slice(0, 35),
    })),
    uploadedFiles: ctx.uploadedFiles.map((f) => ({
      id: f.id,
      name: f.name,
      kind: f.kind,
      columns: f.dataset?.columns.slice(0, 30) ?? [],
      rowCount: f.dataset?.rows.length ?? 0,
    })),
    activeResult: ctx.activeDataset
      ? {
          name: ctx.activeDataset.name,
          columns: ctx.activeDataset.columns.slice(0, 30),
          rowCount: ctx.activeDataset.rows.length,
          hasActiveWordDocument: Boolean(ctx.activeDocument || ctx.activeDocumentTitle),
        }
      : null,
    memoryContext: ctx.memory ? buildCompactMemoryContextForPrompt(ctx.memory) : null,
    recentHistory: (ctx.recentHistory ?? []).slice(-6),
  };

  const res = await fetch('/api/ai/interpret', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify(payload),
  });

  const data = (await res.json().catch(() => ({}))) as {
    error?: string;
    plan?: {
      intentSummary?: string;
      steps?: AiPlanStep[];
      outputSpec?: AiOutputSpecification;
      suggestedFollowUps?: string[];
      clarification?: AiClarificationPrompt;
    };
  };

  if (!res.ok) {
    throw new Error(
      data.error ||
        `Gagal menghubungi Gemini (${res.status}). Silakan coba lagi atau gunakan Mode Lokal (Gratis).`
    );
  }

  if (data.plan?.clarification?.question) {
    return {
      intentSummary: data.plan.intentSummary || 'Memerlukan klarifikasi sebelum eksekusi',
      engineUsed: model,
      steps: [],
      clarification: data.plan.clarification,
    };
  }

  if (!data.plan || !Array.isArray(data.plan.steps) || data.plan.steps.length === 0) {
    throw new Error(
      'Gemini tidak mengembalikan langkah eksekusi yang valid. Coba perjelas instruksi Anda.'
    );
  }

  const localFallbackSpec = buildOutputSpec({
    prompt: ctx.prompt,
    steps: data.plan.steps,
    requestedColumns: data.plan.outputSpec?.requestedColumns,
    strictColumnMode: data.plan.outputSpec?.strictColumnMode,
    includePercentage: data.plan.outputSpec?.includePercentage,
    includeRowCount: data.plan.outputSpec?.includeRowCount,
    includeTotalRow: data.plan.outputSpec?.includeTotalRow,
    includeChart: data.plan.outputSpec?.includeChart,
    includeConclusion: data.plan.outputSpec?.includeConclusion,
    includeSourceColumn: data.plan.outputSpec?.includeSourceColumn,
    exampleFileId: data.plan.outputSpec?.exampleFileId,
    requestedFileFormat: data.plan.outputSpec?.requestedFileFormat,
  });

  return {
    intentSummary: data.plan.intentSummary || 'Rencana eksekusi disusun oleh Gemini AI',
    engineUsed: model,
    steps: data.plan.steps,
    outputSpec: data.plan.outputSpec
      ? { ...localFallbackSpec, ...data.plan.outputSpec, originalPrompt: ctx.prompt }
      : localFallbackSpec,
    suggestedFollowUps: data.plan.suggestedFollowUps,
  };
}
