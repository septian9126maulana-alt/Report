import type { ColumnFilterValue, DateFilterMode } from '../types/transfer';

export const EMPTY_CELL_TOKEN = '__EMPTY__';

const MONTH_NAMES_SHORT = [
  'Jan',
  'Feb',
  'Mar',
  'Apr',
  'May',
  'Jun',
  'Jul',
  'Aug',
  'Sep',
  'Oct',
  'Nov',
  'Dec',
];

export interface ParsedDateParts {
  year: number;
  month: number; // 1-12
  day: number; // 1-31
  monthKey: string; // e.g. "2019-04"
  monthLabel: string; // e.g. "Apr 2019"
  yearKey: string; // e.g. "2019"
}

const DATE_PARSE_CACHE_LIMIT = 5000;
const dateParseCache = new Map<string, ParsedDateParts | null>();

export function isDateColumnKey(key: string, label?: string): boolean {
  const k = key.toLowerCase();
  const l = (label ?? '').toLowerCase();
  return (
    k.includes('date') ||
    l.includes('date') ||
    k === 'openstore' ||
    l === 'open store'
  );
}

/**
 * Parses DD.MM.YY, DD/MM/YYYY, DD-MM-YYYY, YYYY-MM-DD, or ISO timestamps.
 * Memoized for repeated tabular date values across tens of thousands of rows.
 */
export function parseFlexibleDate(raw: string): ParsedDateParts | null {
  const s = raw.trim();
  if (!s) return null;

  const cached = dateParseCache.get(s);
  if (cached !== undefined) return cached;

  let result: ParsedDateParts | null = null;

  // YYYY-MM-DD or YYYY/MM/DD (optionally with time)
  const isoMatch = /^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})/.exec(s);
  if (isoMatch) {
    const year = Number(isoMatch[1]);
    const month = Number(isoMatch[2]);
    const day = Number(isoMatch[3]);
    if (month >= 1 && month <= 12 && day >= 1 && day <= 31) {
      result = buildDateParts(year, month, day);
    }
  }

  if (!result) {
    // DD.MM.YY or DD/MM/YYYY or DD-MM-YY
    const dmyMatch = /^(\d{1,2})[./-](\d{1,2})[./-](\d{2,4})(?:\s.*)?$/.exec(s);
    if (dmyMatch) {
      const day = Number(dmyMatch[1]);
      const month = Number(dmyMatch[2]);
      let year = Number(dmyMatch[3]);
      if (year < 100) {
        year += year >= 70 ? 1900 : 2000;
      }
      if (month >= 1 && month <= 12 && day >= 1 && day <= 31) {
        result = buildDateParts(year, month, day);
      }
    }
  }

  if (dateParseCache.size >= DATE_PARSE_CACHE_LIMIT) {
    dateParseCache.clear();
  }
  dateParseCache.set(s, result);
  return result;
}

function buildDateParts(year: number, month: number, day: number): ParsedDateParts {
  const mm = month < 10 ? `0${month}` : String(month);
  const monthName = MONTH_NAMES_SHORT[month - 1] ?? mm;
  return {
    year,
    month,
    day,
    monthKey: `${year}-${mm}`,
    monthLabel: `${monthName} ${year}`,
    yearKey: String(year),
  };
}

const DATE_SORT_CACHE_LIMIT = 8000;
const dateSortKeyCache = new Map<string, number>();

/**
 * Fast chronological sort key (`YYYYMMDD` integer, e.g. 20261214, or 0 if empty/invalid).
 * Handles DD.MM.YY, DD/MM/YYYY, DD-MM-YYYY, YYYY-MM-DD, and ISO timestamps.
 */
export function parseDateToSortKey(raw: string | null | undefined): number {
  if (!raw) return 0;
  const s = raw.trim();
  if (!s) return 0;

  const cached = dateSortKeyCache.get(s);
  if (cached !== undefined) return cached;

  let key = 0;
  const len = s.length;

  // Fast path: DD.MM.YY or DD/MM/YY or DD-MM-YY (8 chars, e.g. "13.12.26")
  if (
    len === 8 &&
    (s.charCodeAt(2) === 46 || s.charCodeAt(2) === 47 || s.charCodeAt(2) === 45) &&
    s.charCodeAt(5) === s.charCodeAt(2)
  ) {
    const d1 = s.charCodeAt(0) - 48;
    const d2 = s.charCodeAt(1) - 48;
    const m1 = s.charCodeAt(3) - 48;
    const m2 = s.charCodeAt(4) - 48;
    const y1 = s.charCodeAt(6) - 48;
    const y2 = s.charCodeAt(7) - 48;
    if (
      d1 >= 0 && d1 <= 9 && d2 >= 0 && d2 <= 9 &&
      m1 >= 0 && m1 <= 9 && m2 >= 0 && m2 <= 9 &&
      y1 >= 0 && y1 <= 9 && y2 >= 0 && y2 <= 9
    ) {
      const day = d1 * 10 + d2;
      const month = m1 * 10 + m2;
      const yy = y1 * 10 + y2;
      const year = yy >= 70 ? 1900 + yy : 2000 + yy;
      if (month >= 1 && month <= 12 && day >= 1 && day <= 31) {
        key = year * 10000 + month * 100 + day;
      }
    }
  } else if (
    len >= 10 &&
    (s.charCodeAt(4) === 45 || s.charCodeAt(4) === 47 || s.charCodeAt(4) === 46) &&
    s.charCodeAt(7) === s.charCodeAt(4)
  ) {
    // Fast path: YYYY-MM-DD (or ISO timestamp starting with YYYY-MM-DD)
    const year = Number(s.slice(0, 4));
    const month = Number(s.slice(5, 7));
    const day = Number(s.slice(8, 10));
    if (
      Number.isInteger(year) &&
      year >= 1900 &&
      year <= 2999 &&
      month >= 1 &&
      month <= 12 &&
      day >= 1 &&
      day <= 31
    ) {
      key = year * 10000 + month * 100 + day;
    }
  }

  if (key === 0) {
    const parsed = parseFlexibleDate(s);
    if (parsed) {
      key = parsed.year * 10000 + parsed.month * 100 + parsed.day;
    }
  }

  if (dateSortKeyCache.size >= DATE_SORT_CACHE_LIMIT) {
    dateSortKeyCache.clear();
  }
  dateSortKeyCache.set(s, key);
  return key;
}

const FAST_COLLATOR = new Intl.Collator('id-ID', { numeric: true, sensitivity: 'base' });
const FAST_SORT_COLLATOR_THRESHOLD = 2500;

function trimFast(s: string): string {
  const len = s.length;
  if (len === 0) return '';
  if (s.charCodeAt(0) > 32 && s.charCodeAt(len - 1) > 32) return s;
  return s.trim();
}

export function extractFilterBucket(
  rawValue: unknown,
  mode: DateFilterMode
): { key: string; label: string } {
  const str =
    rawValue == null
      ? ''
      : typeof rawValue === 'string'
        ? trimFast(rawValue)
        : trimFast(String(rawValue));
  if (!str) {
    return { key: EMPTY_CELL_TOKEN, label: '(Kosong)' };
  }
  if (mode === 'date') {
    return { key: str, label: str };
  }
  const parsed = parseFlexibleDate(str);
  if (!parsed) {
    return { key: str, label: str };
  }
  if (mode === 'month') {
    return { key: parsed.monthKey, label: parsed.monthLabel };
  }
  return { key: parsed.yearKey, label: parsed.yearKey };
}

export function extractFilterBucketKey(rawValue: unknown, mode: DateFilterMode): string {
  const str =
    rawValue == null
      ? ''
      : typeof rawValue === 'string'
        ? trimFast(rawValue)
        : trimFast(String(rawValue));
  if (!str) return EMPTY_CELL_TOKEN;
  if (mode === 'date') return str;
  const parsed = parseFlexibleDate(str);
  if (!parsed) return str;
  return mode === 'month' ? parsed.monthKey : parsed.yearKey;
}

/**
 * Splits a filter search query into one or more normalized lowercase search tokens.
 * Supports pasting multiple codes separated by newline, tab, comma, or semicolon,
 * while preserving internal spaces for multi-word store/brand names.
 */
export function parseFilterSearchTerms(raw: string): string[] {
  const trimmed = raw.trim();
  if (!trimmed) return [];
  if (
    trimmed.includes('\n') ||
    trimmed.includes('\r') ||
    trimmed.includes('\t') ||
    trimmed.includes(',') ||
    trimmed.includes(';')
  ) {
    const parts = trimmed.split(/[\r\n\t,;]+/);
    const out: string[] = [];
    const seen = new Set<string>();
    for (let i = 0; i < parts.length; i += 1) {
      const token = parts[i].trim().toLowerCase();
      if (token && !seen.has(token)) {
        seen.add(token);
        out.push(token);
      }
    }
    return out;
  }
  return [trimmed.toLowerCase()];
}

const ASCII_LETTER_RE = /[a-z]/i;

export interface CompiledColumnFilter {
  colKey: string;
  mode: DateFilterMode;
  selectedSet: Set<string> | null;
  excludedSet: Set<string> | null;
  stringQueryLower: string | null;
  stringQueryCaseSensitiveFast: boolean;
  multiTermExactSet: Set<string> | null;
  multiTermsLower: string[] | null;
  matchesEmptyByQuery: boolean;
  emptySelection: boolean;
}

function buildQueryCompiledFilter(
  colKey: string,
  mode: DateFilterMode,
  rawQuery: string
): CompiledColumnFilter | null {
  const terms = parseFilterSearchTerms(rawQuery);
  if (terms.length === 0) return null;

  const matchesEmptyByQuery = terms.some(
    (t) => t === '(kosong)' || t === 'kosong' || t === '(blank)'
  );

  if (terms.length === 1) {
    const q = terms[0];
    return {
      colKey,
      mode,
      selectedSet: null,
      excludedSet: null,
      stringQueryLower: q,
      stringQueryCaseSensitiveFast: !ASCII_LETTER_RE.test(q),
      multiTermExactSet: null,
      multiTermsLower: null,
      matchesEmptyByQuery,
      emptySelection: false,
    };
  }

  return {
    colKey,
    mode,
    selectedSet: null,
    excludedSet: null,
    stringQueryLower: null,
    stringQueryCaseSensitiveFast: false,
    multiTermExactSet: new Set(terms),
    multiTermsLower: terms,
    matchesEmptyByQuery,
    emptySelection: false,
  };
}

export function compileColumnFilters(
  columnFilters?: Partial<Record<string, ColumnFilterValue | string>>
): CompiledColumnFilter[] {
  if (!columnFilters) return [];
  const compiled: CompiledColumnFilter[] = [];
  for (const colKey of Object.keys(columnFilters)) {
    const filterVal = columnFilters[colKey];
    if (!filterVal) continue;
    if (typeof filterVal === 'string') {
      const qcf = buildQueryCompiledFilter(colKey, 'date', filterVal);
      if (qcf) compiled.push(qcf);
    } else if (filterVal.searchQuery && filterVal.searchQuery.trim().length > 0) {
      const qcf = buildQueryCompiledFilter(colKey, filterVal.mode, filterVal.searchQuery);
      if (qcf) compiled.push(qcf);
    } else if (filterVal.excluded && filterVal.excluded.length > 0) {
      compiled.push({
        colKey,
        mode: filterVal.mode,
        selectedSet: null,
        excludedSet: new Set(filterVal.excluded),
        stringQueryLower: null,
        stringQueryCaseSensitiveFast: false,
        multiTermExactSet: null,
        multiTermsLower: null,
        matchesEmptyByQuery: false,
        emptySelection: false,
      });
    } else if (filterVal.selected.length === 0) {
      compiled.push({
        colKey,
        mode: filterVal.mode,
        selectedSet: null,
        excludedSet: null,
        stringQueryLower: null,
        stringQueryCaseSensitiveFast: false,
        multiTermExactSet: null,
        multiTermsLower: null,
        matchesEmptyByQuery: false,
        emptySelection: true,
      });
    } else {
      compiled.push({
        colKey,
        mode: filterVal.mode,
        selectedSet: new Set(filterVal.selected),
        excludedSet: null,
        stringQueryLower: null,
        stringQueryCaseSensitiveFast: false,
        multiTermExactSet: null,
        multiTermsLower: null,
        matchesEmptyByQuery: false,
        emptySelection: false,
      });
    }
  }
  return compiled;
}

export function matchesCompiledColumnFilter(
  rawValue: unknown,
  compiled: CompiledColumnFilter
): boolean {
  if (compiled.emptySelection) return false;

  if (compiled.stringQueryLower !== null) {
    if (rawValue == null || rawValue === '') {
      return compiled.matchesEmptyByQuery;
    }
    if (compiled.mode !== 'date') {
      const bucket = extractFilterBucket(rawValue, compiled.mode);
      if (bucket.key === EMPTY_CELL_TOKEN) return compiled.matchesEmptyByQuery;
      return bucket.label.toLowerCase().includes(compiled.stringQueryLower);
    }
    const str = typeof rawValue === 'string' ? rawValue : String(rawValue);
    if (str.length === 0) return compiled.matchesEmptyByQuery;
    if (compiled.stringQueryCaseSensitiveFast) {
      return str.includes(compiled.stringQueryLower);
    }
    return str.toLowerCase().includes(compiled.stringQueryLower);
  }

  if (compiled.multiTermsLower !== null) {
    if (rawValue == null || rawValue === '') {
      return compiled.matchesEmptyByQuery;
    }
    const labelStr =
      compiled.mode !== 'date'
        ? extractFilterBucket(rawValue, compiled.mode).label
        : typeof rawValue === 'string'
          ? trimFast(rawValue)
          : trimFast(String(rawValue));
    if (!labelStr) return compiled.matchesEmptyByQuery;
    const lower = labelStr.toLowerCase();
    if (compiled.multiTermExactSet?.has(lower)) return true;
    for (let i = 0; i < compiled.multiTermsLower.length; i += 1) {
      if (lower.includes(compiled.multiTermsLower[i])) return true;
    }
    return false;
  }

  if (compiled.excludedSet) {
    const key = extractFilterBucketKey(rawValue, compiled.mode);
    return !compiled.excludedSet.has(key);
  }

  if (compiled.selectedSet) {
    const key = extractFilterBucketKey(rawValue, compiled.mode);
    return compiled.selectedSet.has(key);
  }

  return true;
}

export function matchesColumnFilter(
  rawValue: unknown,
  filterValue: ColumnFilterValue | string | undefined
): boolean {
  if (!filterValue) return true;

  // Backward-compatible string substring check
  if (typeof filterValue === 'string') {
    const compiled = buildQueryCompiledFilter('_', 'date', filterValue);
    return compiled ? matchesCompiledColumnFilter(rawValue, compiled) : true;
  }

  if (filterValue.searchQuery && filterValue.searchQuery.trim().length > 0) {
    const compiled = buildQueryCompiledFilter('_', filterValue.mode, filterValue.searchQuery);
    return compiled ? matchesCompiledColumnFilter(rawValue, compiled) : true;
  }

  if (filterValue.excluded && filterValue.excluded.length > 0) {
    const key = extractFilterBucketKey(rawValue, filterValue.mode);
    return !filterValue.excluded.includes(key);
  }

  if (filterValue.selected.length === 0) {
    // Empty selected list with active filter object means user unchecked everything -> matches nothing
    return false;
  }

  const key = extractFilterBucketKey(rawValue, filterValue.mode);
  return filterValue.selected.includes(key);
}

// ============================================================================
// High-Speed Cached Column Bucket Index & Ranked Search (for 77k+ row tables)
// ============================================================================

export interface IndexedFilterBucket {
  key: string;
  label: string;
  labelLower: string;
  count: number;
}

export interface ColumnBucketIndex {
  buckets: IndexedFilterBucket[];
  totalRows: number;
  exactByLower: Map<string, IndexedFilterBucket>;
}

const columnBucketCache = new WeakMap<readonly unknown[], Map<string, ColumnBucketIndex>>();

/**
 * Builds (and caches per rows array reference) a pre-lowercased, O(1)-lookup unique value
 * index for a column. Scanning 77,110 rows takes ~10-25ms on first open and 0ms thereafter.
 */
export function getColumnBucketIndex<T extends Record<string, unknown>>(
  rows: readonly T[],
  colKey: string,
  mode: DateFilterMode
): ColumnBucketIndex {
  let perRowsMap = columnBucketCache.get(rows);
  const cacheKey = `${colKey}\u0000${mode}`;
  if (perRowsMap) {
    const hit = perRowsMap.get(cacheKey);
    if (hit) return hit;
  } else {
    perRowsMap = new Map<string, ColumnBucketIndex>();
    columnBucketCache.set(rows, perRowsMap);
  }

  const buckets: IndexedFilterBucket[] = [];
  const exactByLower = new Map<string, IndexedFilterBucket>();

  if (mode === 'date') {
    // Ultra-fast zero-allocation counting path for standard text / number / exact-date columns
    const counts = new Map<string, number>();
    let emptyCount = 0;
    for (let i = 0; i < rows.length; i += 1) {
      const raw = rows[i][colKey];
      if (raw == null || raw === '') {
        emptyCount += 1;
        continue;
      }
      const str = typeof raw === 'string' ? trimFast(raw) : trimFast(String(raw));
      if (str.length === 0) {
        emptyCount += 1;
        continue;
      }
      const prev = counts.get(str);
      counts.set(str, prev === undefined ? 1 : prev + 1);
    }

    if (emptyCount > 0) {
      const emptyBucket: IndexedFilterBucket = {
        key: EMPTY_CELL_TOKEN,
        label: '(Kosong)',
        labelLower: '(kosong)',
        count: emptyCount,
      };
      buckets.push(emptyBucket);
      exactByLower.set('(kosong)', emptyBucket);
    }

    counts.forEach((count, key) => {
      const labelLower = key.toLowerCase();
      const b: IndexedFilterBucket = { key, label: key, labelLower, count };
      buckets.push(b);
      if (!exactByLower.has(labelLower)) {
        exactByLower.set(labelLower, b);
      }
    });
  } else {
    // Month / Year aggregation mode for date columns
    const bucketMap = new Map<string, IndexedFilterBucket>();
    for (let i = 0; i < rows.length; i += 1) {
      const { key, label } = extractFilterBucket(rows[i][colKey], mode);
      const existing = bucketMap.get(key);
      if (existing) {
        existing.count += 1;
      } else {
        const labelLower = label.toLowerCase();
        const b: IndexedFilterBucket = { key, label, labelLower, count: 1 };
        bucketMap.set(key, b);
      }
    }
    bucketMap.forEach((b) => {
      buckets.push(b);
      if (!exactByLower.has(b.labelLower)) {
        exactByLower.set(b.labelLower, b);
      }
    });
  }

  // Sort: keep (Kosong) pinned at top; use collator for moderate cardinality and fast compare for 2.5k+ unique codes
  if (buckets.length <= FAST_SORT_COLLATOR_THRESHOLD) {
    buckets.sort((a, b) => {
      if (a.key === EMPTY_CELL_TOKEN) return -1;
      if (b.key === EMPTY_CELL_TOKEN) return 1;
      return FAST_COLLATOR.compare(a.label, b.label);
    });
  } else {
    buckets.sort((a, b) => {
      if (a.key === EMPTY_CELL_TOKEN) return -1;
      if (b.key === EMPTY_CELL_TOKEN) return 1;
      return a.label < b.label ? -1 : a.label > b.label ? 1 : 0;
    });
  }

  const result: ColumnBucketIndex = {
    buckets,
    totalRows: rows.length,
    exactByLower,
  };
  perRowsMap.set(cacheKey, result);
  return result;
}

export interface BucketSearchResult {
  matches: IndexedFilterBucket[];
  matchedRowCount: number;
  exactMatch: IndexedFilterBucket | null;
}

/**
 * Ranked ultra-fast search over a pre-indexed column:
 * - O(1) exact match lookup first
 * - Prefix (startsWith) matches second
 * - Substring (includes) matches third
 * - Supports multi-term paste (comma / newline / tab / semicolon)
 */
export function searchColumnBuckets(
  index: ColumnBucketIndex,
  rawQuery: string
): BucketSearchResult {
  const terms = parseFilterSearchTerms(rawQuery);
  if (terms.length === 0) {
    return {
      matches: index.buckets,
      matchedRowCount: index.totalRows,
      exactMatch: null,
    };
  }

  const all = index.buckets;
  if (terms.length === 1) {
    const q = terms[0];
    const exact = index.exactByLower.get(q) ?? null;
    const prefixMatches: IndexedFilterBucket[] = [];
    const containsMatches: IndexedFilterBucket[] = [];
    let matchedRowCount = exact ? exact.count : 0;

    for (let i = 0; i < all.length; i += 1) {
      const b = all[i];
      if (b === exact) continue;
      const idx = b.labelLower.indexOf(q);
      if (idx === 0) {
        prefixMatches.push(b);
        matchedRowCount += b.count;
      } else if (idx > 0) {
        containsMatches.push(b);
        matchedRowCount += b.count;
      }
    }

    const matches = exact
      ? [exact, ...prefixMatches, ...containsMatches]
      : prefixMatches.length > 0 && containsMatches.length > 0
        ? [...prefixMatches, ...containsMatches]
        : prefixMatches.length > 0
          ? prefixMatches
          : containsMatches;

    return { matches, matchedRowCount, exactMatch: exact };
  }

  // Multi-term search (e.g. user pasted multiple ITR/SO numbers)
  const exactHits: IndexedFilterBucket[] = [];
  const seenKeys = new Set<string>();
  const unresolvedTerms: string[] = [];
  let matchedRowCount = 0;

  for (let i = 0; i < terms.length; i += 1) {
    const hit = index.exactByLower.get(terms[i]);
    if (hit && !seenKeys.has(hit.key)) {
      seenKeys.add(hit.key);
      exactHits.push(hit);
      matchedRowCount += hit.count;
    } else if (!hit) {
      unresolvedTerms.push(terms[i]);
    }
  }

  if (unresolvedTerms.length === 0) {
    return {
      matches: exactHits,
      matchedRowCount,
      exactMatch: exactHits.length === 1 ? exactHits[0] : null,
    };
  }

  const subHits: IndexedFilterBucket[] = [];
  for (let i = 0; i < all.length; i += 1) {
    const b = all[i];
    if (seenKeys.has(b.key)) continue;
    for (let t = 0; t < unresolvedTerms.length; t += 1) {
      if (b.labelLower.includes(unresolvedTerms[t])) {
        seenKeys.add(b.key);
        subHits.push(b);
        matchedRowCount += b.count;
        break;
      }
    }
  }

  const matches = exactHits.length > 0 ? [...exactHits, ...subHits] : subHits;
  return {
    matches,
    matchedRowCount,
    exactMatch: matches.length === 1 ? matches[0] : null,
  };
}
