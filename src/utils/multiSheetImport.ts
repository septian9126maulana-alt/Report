import * as XLSX from 'xlsx';
import { readXlsxFast, type FastXlsxProgress } from './fastXlsxReader';
import type {
  BuiltinTab,
  ITRRecord,
  ITRReportRecord,
  ItrListRecord,
  PoReportRecord,
  SoWholesaleRecord,
  StoreItem,
} from '../types/transfer';
import type {
  CustomNavItemOverride,
  CustomTableDef,
  CustomTableRow,
} from '../types/customization';
import {
  INTERCOMPANY_COLUMNS,
  ITR_COLUMNS,
  ITR_GPS_COLUMNS,
  ITR_LIST_COLUMNS,
  ITR_REPORT_COLUMNS,
  PO_REPORT_COLUMNS,
  SO_WHOLESALE_COLUMNS,
  SO_WHOLESALE_GPS_COLUMNS,
  STORE_COLUMNS,
  mapParsedRowsToITR,
  mapParsedRowsToITRReport,
  mapParsedRowsToItrList,
  mapParsedRowsToPoReport,
  mapParsedRowsToSoWholesale,
  mapParsedRowsToStores,
} from './transferLogic';

export type BuiltinImportTargetId = Extract<
  BuiltinTab,
  | 'itr'
  | 'itr-gps'
  | 'report'
  | 'report-gps'
  | 'so'
  | 'so-gps'
  | 'so-wholesale-yuna'
  | 'so-wholesale-gps'
  | 'intercompany'
  | 'so-itr-list'
  | 'store-name'
>;

export type ImportTargetId = BuiltinImportTargetId | `custom:${string}`;

export type SheetMatchConfidence = 'exact' | 'alias' | 'fuzzy';

export interface ImportTargetOption {
  id: ImportTargetId;
  defaultLabel: string;
  displayLabel: string;
  excelSheetName: string;
  group: string;
  columnCount: number;
  headers: string[];
  aliases: string[];
  isCustom: boolean;
  /** Execution priority (lower runs first so master/source sheets populate before dependent sheets). */
  executionOrder: number;
}

export interface SheetMatchResult {
  targetId: ImportTargetId;
  confidence: SheetMatchConfidence;
  matchedLabel: string;
  score: number;
}

export interface ParsedExcelSheetSummary {
  sheetIndex: number;
  sheetName: string;
  /** Detected header row labels for preview (falls back to Kolom 1..N when headerless). */
  previewHeaders: string[];
  /** First few data rows for inline UI preview. */
  previewRows: string[][];
  /** Whether a 2-row app export group header was automatically stripped. */
  strippedGroupHeader: boolean;
  /** Whether row 0 looks like a column header row. */
  hasHeaderRow: boolean;
  /** Estimated number of data rows to be imported. */
  dataRowCount: number;
  columnCount: number;
  autoMatch: SheetMatchResult | null;
}

export interface ParsedExcelSheet extends ParsedExcelSheetSummary {
  /** Cleaned 2D string matrix ready for the target template mapper (group header / `#` stripped when present). */
  rows: string[][];
}

export interface ParsedWorkbookResult {
  fileName: string;
  fileSize: number;
  sheets: ParsedExcelSheet[];
  engine?: 'fast-xlsx' | 'sheetjs';
  elapsedMs?: number;
}

export const BUILTIN_IMPORT_TARGETS: ReadonlyArray<
  Omit<ImportTargetOption, 'displayLabel' | 'isCustom'>
> = [
  {
    id: 'itr',
    defaultLabel: 'ITR YUNA',
    excelSheetName: 'ITR YUNA',
    group: 'Operasional',
    columnCount: ITR_COLUMNS.length,
    headers: ITR_COLUMNS.map((c) => c.label),
    aliases: [
      'itr',
      'itr yuna',
      'itr regular',
      'itr master',
      'itr yuna master',
      'inventory transfer request',
      'inventory transfer request yuna',
    ],
    executionOrder: 40,
  },
  {
    id: 'itr-gps',
    defaultLabel: 'ITR GPS',
    excelSheetName: 'ITR GPS',
    group: 'Operasional',
    columnCount: ITR_GPS_COLUMNS.length,
    headers: ITR_GPS_COLUMNS.map((c) => c.label),
    aliases: ['itr gps', 'itr gps master', 'inventory transfer request gps'],
    executionOrder: 41,
  },
  {
    id: 'report',
    defaultLabel: 'ITR - TOut - TIn Report YUNA',
    excelSheetName: 'ITR - TOut - TIn Report YUNA',
    group: 'Laporan',
    columnCount: ITR_REPORT_COLUMNS.length,
    headers: ITR_REPORT_COLUMNS.map((c) => c.label),
    aliases: [
      'itr tout tin report',
      'itr - tout - tin report',
      'itr tout tin report yuna',
      'itr t out t in report',
      'itr t out t in report yuna',
      'itr tout tin yuna',
      'itr report yuna',
      'itr report',
      'tout tin report',
      'tout tin report yuna',
    ],
    executionOrder: 30,
  },
  {
    id: 'report-gps',
    defaultLabel: 'ITR - TOut - TIn Report GPS',
    excelSheetName: 'ITR - TOut - TIn Report GPS',
    group: 'Laporan',
    columnCount: ITR_REPORT_COLUMNS.length,
    headers: ITR_REPORT_COLUMNS.map((c) => c.label),
    aliases: [
      'itr tout tin report gps',
      'itr-tout-tin report gps',
      'itr t out t in report gps',
      'itr tout tin gps',
      'itr report gps',
      'tout tin report gps',
    ],
    executionOrder: 31,
  },
  {
    id: 'so',
    defaultLabel: 'SO YUNA',
    excelSheetName: 'SO YUNA',
    group: 'Laporan',
    columnCount: PO_REPORT_COLUMNS.length,
    headers: PO_REPORT_COLUMNS.map((c) => c.label),
    aliases: ['so', 'so yuna', 'so regular', 'po report', 'po report yuna', 'sales order yuna'],
    executionOrder: 42,
  },
  {
    id: 'so-gps',
    defaultLabel: 'SO GPS',
    excelSheetName: 'SO GPS',
    group: 'Laporan',
    columnCount: PO_REPORT_COLUMNS.length,
    headers: PO_REPORT_COLUMNS.map((c) => c.label),
    aliases: ['so gps', 'po report gps', 'sales order gps'],
    executionOrder: 43,
  },
  {
    id: 'so-wholesale-yuna',
    defaultLabel: 'SO WHOLESALE YUNA',
    excelSheetName: 'SO WHOLESALE YUNA',
    group: 'Laporan',
    columnCount: SO_WHOLESALE_COLUMNS.length,
    headers: SO_WHOLESALE_COLUMNS.map((c) => c.label),
    aliases: [
      'so wholesale yuna',
      'so ws yuna',
      'wholesale yuna',
      'so wholesales yuna',
      'so wholesale',
    ],
    executionOrder: 33,
  },
  {
    id: 'so-wholesale-gps',
    defaultLabel: 'SO WHOLESALE GPS',
    excelSheetName: 'SO WHOLESALE GPS',
    group: 'Laporan',
    columnCount: SO_WHOLESALE_GPS_COLUMNS.length,
    headers: SO_WHOLESALE_GPS_COLUMNS.map((c) => c.label),
    aliases: ['so wholesale gps', 'so ws gps', 'wholesale gps', 'so wholesales gps'],
    executionOrder: 34,
  },
  {
    id: 'intercompany',
    defaultLabel: 'Intercompany Report',
    excelSheetName: 'Intercompany Report',
    group: 'Laporan',
    columnCount: INTERCOMPANY_COLUMNS.length,
    headers: INTERCOMPANY_COLUMNS.map((c) => c.label),
    aliases: [
      'intercompany report',
      'intercompany',
      'inter company report',
      'inter company',
      'ic report',
      'intercomp report',
    ],
    executionOrder: 32,
  },
  {
    id: 'so-itr-list',
    defaultLabel: 'List of SO / ITR',
    excelSheetName: 'List of SO - ITR',
    group: 'Master Data',
    columnCount: ITR_LIST_COLUMNS.length,
    headers: ITR_LIST_COLUMNS.map((c) => c.label),
    aliases: [
      'list of so itr',
      'list so itr',
      'so itr list',
      'list of itr so',
      'list itr so',
      'list of itr',
      'list of so',
      'daftar so itr',
      'list so dan itr',
    ],
    executionOrder: 20,
  },
  {
    id: 'store-name',
    defaultLabel: 'Store Name',
    excelSheetName: 'Store Name',
    group: 'Master Data',
    columnCount: STORE_COLUMNS.length,
    headers: STORE_COLUMNS.map((c) => c.label),
    aliases: [
      'store name',
      'master store',
      'store',
      'stores',
      'store list',
      'daftar store',
      'nama toko',
      'master warehouse',
      'warehouse',
      'warehouse list',
    ],
    executionOrder: 10,
  },
];

const NON_IMPORTABLE_NORMALIZED_NAMES = new Set([
  'report all',
  'reportall',
  'report all open',
  'reportallopen',
  'ringkasan gudang',
  'ringkasan',
  'sj keluar',
  'sj keluar tout',
  'sj masuk',
  'sj masuk tin',
  'asisten ai',
  'import multi sheet',
  'import excel',
  'import excel multi sheet',
]);

export function sanitizeExcelSheetName(name: string): string {
  const cleaned = name
    .replace(/[\\/?*[\]:]/g, '-')
    .replace(/\s+/g, ' ')
    .trim();
  const base = cleaned || 'Sheet';
  return base.length > 31 ? base.slice(0, 31).trim() : base;
}

export function normalizeSheetName(name: string): string {
  return String(name ?? '')
    .toLowerCase()
    .replace(/[/\\\-–—_.,:;()[\]+&]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function compactSheetName(name: string): string {
  return normalizeSheetName(name).replace(/\s+/g, '');
}

function tokenizeName(name: string): string[] {
  const norm = normalizeSheetName(name);
  return norm ? norm.split(' ').filter(Boolean) : [];
}

/**
 * Build the complete catalog of importable templates (built-in + custom tables),
 * respecting any user-customized sidebar display labels from `navOverrides`.
 */
export function buildImportTargetCatalog(
  customTables: CustomTableDef[] = [],
  navOverrides: Record<string, CustomNavItemOverride> = {}
): ImportTargetOption[] {
  const builtins: ImportTargetOption[] = BUILTIN_IMPORT_TARGETS.map((item) => {
    const customLabel = navOverrides[item.id]?.label?.trim();
    const displayLabel = customLabel || item.defaultLabel;
    return {
      ...item,
      displayLabel,
      excelSheetName: sanitizeExcelSheetName(displayLabel),
      isCustom: false,
    };
  });

  const customs: ImportTargetOption[] = customTables.map((table, idx) => {
    const customLabel = navOverrides[table.id]?.label?.trim();
    const displayLabel = customLabel || table.label;
    return {
      id: table.id as ImportTargetId,
      defaultLabel: table.label,
      displayLabel,
      excelSheetName: sanitizeExcelSheetName(displayLabel),
      group: table.groupId || 'Tabel Kustom',
      columnCount: table.columns.length,
      headers: table.columns.map((c) => c.label),
      aliases: [normalizeSheetName(table.label), normalizeSheetName(displayLabel)],
      isCustom: true,
      executionOrder: 60 + idx,
    };
  });

  return [...builtins, ...customs];
}

function hasIncompatibleDomainModifier(sheetTokens: Set<string>, targetId: ImportTargetId): boolean {
  if (targetId.startsWith('custom:')) return false;

  const sheetIsGps = sheetTokens.has('gps');
  const sheetIsYuna = sheetTokens.has('yuna');
  const sheetIsWholesale =
    sheetTokens.has('wholesale') || sheetTokens.has('wholesales') || sheetTokens.has('ws');
  const sheetIsReport =
    sheetTokens.has('report') ||
    sheetTokens.has('tout') ||
    sheetTokens.has('tin') ||
    sheetTokens.has('out');

  const targetIsGps =
    targetId === 'itr-gps' ||
    targetId === 'report-gps' ||
    targetId === 'so-gps' ||
    targetId === 'so-wholesale-gps';

  const targetIsYuna =
    targetId === 'itr' ||
    targetId === 'report' ||
    targetId === 'so' ||
    targetId === 'so-wholesale-yuna';

  const targetIsWholesale =
    targetId === 'so-wholesale-yuna' || targetId === 'so-wholesale-gps';

  const targetIsItrReport = targetId === 'report' || targetId === 'report-gps';
  const targetIsOperationalItr = targetId === 'itr' || targetId === 'itr-gps';

  // Strict GPS vs non-GPS separation
  if (sheetIsGps && !targetIsGps) return true;
  if (!sheetIsGps && targetIsGps) return true;

  // Strict YUNA vs GPS separation
  if (sheetIsYuna && targetIsGps) return true;
  if (sheetIsYuna && !targetIsYuna) return true;

  // Strict Wholesale vs regular SO separation
  if (sheetIsWholesale && !targetIsWholesale) return true;
  if (!sheetIsWholesale && targetIsWholesale) return true;

  // Strict ITR Report vs operational ITR separation
  if (sheetIsReport && targetIsOperationalItr) return true;
  if (!sheetIsReport && targetIsItrReport) return true;

  return false;
}

/**
 * Automatically match an Excel sheet name to the closest Template in this application.
 * Handles Excel's 31-character sheet name limit, forbidden `/` characters, spacing/punctuation
 * differences, user-renamed sidebar labels, and user-created custom tables.
 */
export function matchSheetNameToTemplate(
  sheetName: string,
  catalog: ImportTargetOption[]
): SheetMatchResult | null {
  const normSheet = normalizeSheetName(sheetName);
  const compactSheet = compactSheetName(sheetName);
  if (!normSheet || !compactSheet) return null;

  // Explicitly skip read-only / non-importable views like "Report All" or "Ringkasan Gudang"
  if (
    NON_IMPORTABLE_NORMALIZED_NAMES.has(normSheet) ||
    NON_IMPORTABLE_NORMALIZED_NAMES.has(compactSheet)
  ) {
    return null;
  }

  // Tier 1: Exact match against current display label or default label (including renamed labels & custom tables)
  for (const target of catalog) {
    const labelCandidates = [target.displayLabel, target.defaultLabel, target.excelSheetName];
    for (const candidate of labelCandidates) {
      if (
        normalizeSheetName(candidate) === normSheet ||
        compactSheetName(candidate) === compactSheet
      ) {
        return {
          targetId: target.id,
          confidence: 'exact',
          matchedLabel: target.displayLabel,
          score: 100,
        };
      }
    }
  }

  // Tier 2: Exact match against known aliases
  for (const target of catalog) {
    for (const alias of target.aliases) {
      if (normalizeSheetName(alias) === normSheet || compactSheetName(alias) === compactSheet) {
        return {
          targetId: target.id,
          confidence: 'alias',
          matchedLabel: target.displayLabel,
          score: 92,
        };
      }
    }
  }

  // Tier 3: Excel 31-char truncation or token similarity with strict domain modifier guards
  const sheetTokens = new Set(tokenizeName(sheetName));
  let best: SheetMatchResult | null = null;

  for (const target of catalog) {
    if (hasIncompatibleDomainModifier(sheetTokens, target.id)) continue;

    const candidates = [
      target.displayLabel,
      target.defaultLabel,
      target.excelSheetName,
      ...target.aliases,
    ];

    for (const candidate of candidates) {
      const normCand = normalizeSheetName(candidate);
      const compactCand = compactSheetName(candidate);
      if (!normCand) continue;

      let score = 0;

      // Excel 31-char truncation prefix match (when sheet name was cut off at 25..31 chars)
      if (
        (compactSheet.length >= 16 && compactCand.startsWith(compactSheet)) ||
        (compactCand.length >= 16 && compactSheet.startsWith(compactCand))
      ) {
        score = 86;
      } else {
        const candTokens = new Set(tokenizeName(candidate));
        if (candTokens.size === 0 || sheetTokens.size === 0) continue;

        let shared = 0;
        for (const token of sheetTokens) {
          if (candTokens.has(token)) shared += 1;
        }
        const union = new Set([...sheetTokens, ...candTokens]).size;
        const jaccard = union > 0 ? shared / union : 0;

        // Require strong overlap (at least 0.65 Jaccard and >= 2 shared tokens, or full containment of a multi-word template)
        const allCandInSheet = candTokens.size >= 2 && shared === candTokens.size;
        const allSheetInCand = sheetTokens.size >= 2 && shared === sheetTokens.size;

        if (jaccard >= 0.72 || allCandInSheet || (allSheetInCand && jaccard >= 0.6)) {
          score = Math.round(70 + jaccard * 20);
        }
      }

      if (score > 0 && (!best || score > best.score)) {
        best = {
          targetId: target.id,
          confidence: 'fuzzy',
          matchedLabel: target.displayLabel,
          score,
        };
      }
    }
  }

  return best;
}

const KNOWN_GROUP_BANNER_PHRASES = [
  'inventory transfer request',
  'transfer out',
  'transfer in',
  'status & remarks',
  'preparation & tracking',
  'delivery tracking',
  'sales order',
  'purchase order',
  'delivery order',
  'intercompany',
  'master store',
  'identitas',
  'sumber',
];

const KNOWN_COLUMN_HEADER_TOKENS = new Set([
  'brand',
  'itr number',
  'itr status',
  'itr date',
  'from wh',
  'to wh',
  'reason',
  'itr qty',
  'to number',
  'document number',
  'posting date',
  'date of update',
  'due date',
  'generation time',
  'filter',
  'to warehouse code',
  'store name',
  'customer code',
  'customer name',
  'so number',
  'so status',
  'so qty',
  'qty so',
  'do number',
  'do qty',
  'qty delivery',
  'store code',
  'po gps',
  'so yuna',
  'do yuna',
  'warehouse code',
  'warehouse name',
  'city',
  'region',
  'remarks',
  'document status',
]);

function countRecognizedHeaders(row: string[]): number {
  let count = 0;
  for (const cell of row) {
    const clean = cell.trim().toLowerCase();
    if (clean && KNOWN_COLUMN_HEADER_TOKENS.has(clean)) count += 1;
  }
  return count;
}

function isGroupBannerRow(row0: string[], row1: string[]): boolean {
  if (row0.length === 0 || row1.length === 0) return false;
  const nonEmpty0 = row0.filter((c) => c.trim().length > 0);
  const nonEmpty1 = row1.filter((c) => c.trim().length > 0);
  if (nonEmpty1.length < 2) return false;

  const row0Recog = countRecognizedHeaders(row0);
  const row1Recog = countRecognizedHeaders(row1);

  // If row 1 clearly contains real column headers while row 0 has fewer/merged banner labels
  if (row1Recog >= 2 && row0Recog === 0) return true;

  // Or if row 0 contains known group banner titles and row 1 starts with '#' or has many more populated cells
  const row0Joined = nonEmpty0.join(' ').toLowerCase();
  const hasBannerPhrase = KNOWN_GROUP_BANNER_PHRASES.some((p) => row0Joined.includes(p));
  const row1First = (row1[0] ?? '').trim().toLowerCase();
  if (
    hasBannerPhrase &&
    (row1First === '#' || row1First === 'no' || nonEmpty1.length >= nonEmpty0.length * 2)
  ) {
    return true;
  }

  return false;
}

function looksLikeHeaderRow(row: string[], target?: ImportTargetOption): boolean {
  if (row.length === 0) return false;
  if (countRecognizedHeaders(row) >= 2) return true;

  if (target) {
    const targetHeaderSet = new Set(target.headers.map((h) => h.trim().toLowerCase()));
    let hits = 0;
    for (const cell of row) {
      const clean = cell.trim().toLowerCase();
      if (clean && targetHeaderSet.has(clean)) hits += 1;
    }
    if (hits >= Math.min(2, targetHeaderSet.size)) return true;
  }

  // Fallback heuristic for custom tables: mostly non-numeric text labels
  const nonEmpty = row.filter((c) => c.trim().length > 0);
  if (nonEmpty.length === 0) return false;
  const numericCount = nonEmpty.filter((c) => /^-?\d+([.,]\d+)?$/.test(c.trim())).length;
  return numericCount === 0 && nonEmpty.length >= 2;
}

function finalizeCleanedMatrix(
  matrix: string[][],
  matchedTarget?: ImportTargetOption
): {
  rows: string[][];
  strippedGroupHeader: boolean;
  hasHeaderRow: boolean;
  columnCount: number;
} {
  if (matrix.length === 0) {
    return { rows: [], strippedGroupHeader: false, hasHeaderRow: false, columnCount: 0 };
  }

  let rows = matrix;
  let strippedGroupHeader = false;
  if (rows.length >= 2 && isGroupBannerRow(rows[0], rows[1])) {
    rows = rows.slice(1);
    strippedGroupHeader = true;
  }

  const hasHeaderRow = looksLikeHeaderRow(rows[0], matchedTarget);

  // Strip leading `#` or `NO` index column if header row clearly has it and table has other columns
  if (hasHeaderRow && rows[0].length >= 3) {
    const firstHeader = rows[0][0].trim().toLowerCase();
    const firstRealTargetHeader = matchedTarget?.headers[0]?.trim().toLowerCase() ?? '';
    if (
      (firstHeader === '#' || firstHeader === 'no' || firstHeader === 'no.') &&
      firstRealTargetHeader !== '#' &&
      firstRealTargetHeader !== 'no'
    ) {
      for (let i = 0; i < rows.length; i += 1) {
        rows[i] = rows[i].slice(1);
      }
    }
  }

  // Sample first 64 rows + last 16 rows + header to compute columnCount in O(1) without scanning 300k rows
  let columnCount = rows[0]?.length ?? 0;
  const headLimit = Math.min(rows.length, 64);
  for (let i = 1; i < headLimit; i += 1) {
    if (rows[i].length > columnCount) columnCount = rows[i].length;
  }
  const tailStart = Math.max(headLimit, rows.length - 16);
  for (let i = tailStart; i < rows.length; i += 1) {
    if (rows[i].length > columnCount) columnCount = rows[i].length;
  }

  return { rows, strippedGroupHeader, hasHeaderRow, columnCount };
}

/**
 * Clean a raw 2D matrix from a worksheet:
 * - normalizes cells to trimmed strings
 * - drops completely empty rows
 * - strips optional app-export group header banner row (Row 1)
 * - strips optional leading `#` / `No` index column when present in header row
 */
export function cleanWorksheetMatrix(
  rawRows: unknown[][],
  matchedTarget?: ImportTargetOption
): {
  rows: string[][];
  strippedGroupHeader: boolean;
  hasHeaderRow: boolean;
  columnCount: number;
} {
  const matrix: string[][] = [];
  for (let i = 0; i < rawRows.length; i += 1) {
    const rawRow = rawRows[i];
    if (!Array.isArray(rawRow) || rawRow.length === 0) continue;
    let end = rawRow.length;
    while (end > 0) {
      const v = rawRow[end - 1];
      if (v !== undefined && v !== null && String(v).trim() !== '') break;
      end -= 1;
    }
    if (end === 0) continue;
    const cells = new Array<string>(end);
    for (let c = 0; c < end; c += 1) {
      const v = rawRow[c];
      cells[c] = v === undefined || v === null ? '' : typeof v === 'string' ? v.trim() : String(v).trim();
    }
    matrix.push(cells);
  }

  return finalizeCleanedMatrix(matrix, matchedTarget);
}

function extractDenseSheetRows(ws: XLSX.WorkSheet | undefined): string[][] {
  if (!ws) return [];
  const denseGrid: unknown[][] | undefined = Array.isArray(ws)
    ? (ws as unknown as unknown[][])
    : Array.isArray((ws as Record<string, unknown>)['!data'])
      ? ((ws as Record<string, unknown>)['!data'] as unknown[][])
      : undefined;

  if (!denseGrid) {
    const rawRows = XLSX.utils.sheet_to_json<unknown[]>(ws, {
      header: 1,
      raw: false,
      defval: '',
      blankrows: false,
    });
    const out: string[][] = [];
    for (let i = 0; i < rawRows.length; i += 1) {
      const r = rawRows[i];
      if (!Array.isArray(r) || r.length === 0) continue;
      let end = r.length;
      while (end > 0 && (r[end - 1] === undefined || r[end - 1] === null || String(r[end - 1]).trim() === '')) {
        end -= 1;
      }
      if (end === 0) continue;
      const arr = new Array<string>(end);
      for (let c = 0; c < end; c += 1) {
        const v = r[c];
        arr[c] = v === undefined || v === null ? '' : typeof v === 'string' ? v.trim() : String(v).trim();
      }
      out.push(arr);
    }
    return out;
  }

  const out: string[][] = [];
  for (let r = 0; r < denseGrid.length; r += 1) {
    const row = denseGrid[r] as Array<XLSX.CellObject | undefined> | undefined;
    if (!row || row.length === 0) continue;
    let end = row.length;
    while (end > 0) {
      const cell = row[end - 1];
      if (cell) {
        const raw = cell.t === 's' ? cell.v : cell.w !== undefined ? cell.w : cell.v;
        if (raw !== undefined && raw !== null && String(raw).trim() !== '') break;
      }
      end -= 1;
    }
    if (end === 0) continue;
    const arr = new Array<string>(end);
    for (let c = 0; c < end; c += 1) {
      const cell = row[c];
      if (!cell) {
        arr[c] = '';
        continue;
      }
      const raw = cell.t === 's' ? cell.v : cell.w !== undefined ? cell.w : cell.v;
      arr[c] =
        raw === undefined || raw === null
          ? ''
          : typeof raw === 'string'
            ? raw.trim()
            : String(raw).trim();
    }
    out.push(arr);
  }
  return out;
}

function buildParsedSheetFromCleanRows(
  sheetIndex: number,
  sheetName: string,
  preCleanedRows: string[][],
  catalog: ImportTargetOption[],
  catalogById: Map<ImportTargetId, ImportTargetOption>
): ParsedExcelSheet {
  const autoMatch = matchSheetNameToTemplate(sheetName, catalog);
  const matchedTarget = autoMatch ? catalogById.get(autoMatch.targetId) : undefined;
  const { rows, strippedGroupHeader, hasHeaderRow, columnCount } = finalizeCleanedMatrix(
    preCleanedRows,
    matchedTarget
  );

  const previewHeaders =
    rows.length > 0 && hasHeaderRow
      ? rows[0]
      : Array.from({ length: columnCount }, (_, i) => `Kolom ${i + 1}`);
  const dataRowCount = rows.length > 0 && hasHeaderRow ? rows.length - 1 : rows.length;
  const previewStart = rows.length > 0 && hasHeaderRow ? 1 : 0;
  const previewRows = rows.slice(previewStart, previewStart + 8);

  return {
    sheetIndex,
    sheetName,
    rows,
    previewHeaders,
    previewRows,
    strippedGroupHeader,
    hasHeaderRow,
    dataRowCount,
    columnCount,
    autoMatch,
  };
}

/**
 * Synchronous multi-sheet Excel parser using optimized dense SheetJS mode.
 * Kept for synchronous callers and unit tests.
 */
export function parseExcelWorkbookSheets(
  data: ArrayBuffer | Uint8Array,
  fileName: string,
  catalog: ImportTargetOption[]
): ParsedWorkbookResult {
  const t0 = performance.now();
  const bytes = data instanceof Uint8Array ? data : new Uint8Array(data);
  const workbook = XLSX.read(bytes, {
    type: 'array',
    dense: true,
    cellDates: false,
    cellFormula: false,
    cellHTML: false,
    cellStyles: false,
    cellNF: false,
    cellText: true,
  });

  const catalogById = new Map<ImportTargetId, ImportTargetOption>(
    catalog.map((item) => [item.id, item])
  );

  const sheets: ParsedExcelSheet[] = workbook.SheetNames.map((sheetName, sheetIndex) => {
    const cleanRows = extractDenseSheetRows(workbook.Sheets[sheetName]);
    return buildParsedSheetFromCleanRows(sheetIndex, sheetName, cleanRows, catalog, catalogById);
  });

  return {
    fileName,
    fileSize: bytes.byteLength,
    sheets,
    engine: 'sheetjs',
    elapsedMs: Math.round(performance.now() - t0),
  };
}

/**
 * Ultra-fast async multi-sheet Excel parser:
 * 1) Uses zero-object native ZIP + streaming XML scanner (`readXlsxFast`, ~10x-15x faster than SheetJS)
 *    for standard `.xlsx` / `.xlsm` workbooks.
 * 2) Automatically falls back to dense SheetJS for legacy `.xls`, `.xlsb`, `.ods`, or non-standard files.
 */
export async function parseExcelWorkbookSheetsAsync(
  data: ArrayBuffer | Uint8Array,
  fileName: string,
  catalog: ImportTargetOption[],
  onProgress?: (progress: FastXlsxProgress) => void
): Promise<ParsedWorkbookResult> {
  const t0 = performance.now();
  const bytes = data instanceof Uint8Array ? data : new Uint8Array(data);
  const catalogById = new Map<ImportTargetId, ImportTargetOption>(
    catalog.map((item) => [item.id, item])
  );

  try {
    const fastSheets = await readXlsxFast(bytes, onProgress);
    if (fastSheets && fastSheets.length > 0) {
      const sheets: ParsedExcelSheet[] = fastSheets.map((s, sheetIndex) =>
        buildParsedSheetFromCleanRows(sheetIndex, s.name, s.rows, catalog, catalogById)
      );
      return {
        fileName,
        fileSize: bytes.byteLength,
        sheets,
        engine: 'fast-xlsx',
        elapsedMs: Math.round(performance.now() - t0),
      };
    }
  } catch {
    // Seamless fallback to SheetJS below
  }

  onProgress?.({ phase: 'unzip', sheetIndex: 0, totalSheets: 0, sheetName: '' });
  return parseExcelWorkbookSheets(bytes, fileName, catalog);
}

/**
 * Map a parsed sheet's 2D string rows into CustomTableRow items matching CustomTableGrid's semantics.
 */
export function mapParsedRowsToCustomTable(
  parsedRows: string[][],
  table: CustomTableDef,
  nowIso: string = new Date().toISOString()
): Array<Omit<CustomTableRow, 'id'>> {
  if (parsedRows.length === 0) return [];
  const colLabelsLower = table.columns.map((c) => c.label.toLowerCase().trim());
  const firstRowLower = parsedRows[0].map((v) => String(v ?? '').toLowerCase().trim());

  // Map by column header match if header row matches any column label; otherwise positional
  const headerToColIndex: Array<number | undefined> = firstRowLower.map((cell) => {
    if (!cell) return undefined;
    const idx = colLabelsLower.indexOf(cell);
    return idx >= 0 ? idx : undefined;
  });
  const headerMatchCount = headerToColIndex.filter((idx) => idx !== undefined).length;
  const hasHeader = headerMatchCount >= 1;
  const dataRows = hasHeader ? parsedRows.slice(1) : parsedRows;

  return dataRows
    .filter((r) => r.some((cell) => String(cell ?? '').trim() !== ''))
    .map((r, idx) => {
      const item: Omit<CustomTableRow, 'id'> = {
        rowNo: idx + 1,
        updatedAt: nowIso,
      };
      // Initialize defaults
      for (const col of table.columns) {
        item[col.key] = col.type === 'number' || col.type === 'decimal' ? 0 : '';
      }
      if (hasHeader) {
        for (let cIdx = 0; cIdx < r.length; cIdx += 1) {
          const targetColIdx = headerToColIndex[cIdx];
          if (targetColIdx === undefined) continue;
          const col = table.columns[targetColIdx];
          const raw = r[cIdx] ?? '';
          if (col.type === 'number' || col.type === 'decimal') {
            const num = Number.parseFloat(String(raw).replace(/,/g, ''));
            item[col.key] = Number.isFinite(num) ? num : 0;
          } else {
            item[col.key] = String(raw);
          }
        }
      } else {
        table.columns.forEach((col, cIdx) => {
          const raw = r[cIdx] ?? '';
          if (col.type === 'number' || col.type === 'decimal') {
            const num = Number.parseFloat(String(raw).replace(/,/g, ''));
            item[col.key] = Number.isFinite(num) ? num : 0;
          } else {
            item[col.key] = String(raw);
          }
        });
      }
      return item;
    });
}

export interface MultiSheetImportHandlers {
  importItrRows: (rows: Array<Omit<ITRRecord, 'id'>>, mode: 'append' | 'replace') => Promise<number>;
  importItrGpsRows: (rows: Array<Omit<ITRRecord, 'id'>>, mode: 'append' | 'replace') => Promise<number>;
  importItrReportRows: (
    rows: Array<Omit<ITRReportRecord, 'id'>>,
    mode: 'append' | 'replace'
  ) => Promise<number>;
  importItrReportGpsRows: (
    rows: Array<Omit<ITRReportRecord, 'id'>>,
    mode: 'append' | 'replace'
  ) => Promise<number>;
  importSoReportRows: (
    rows: Array<Omit<PoReportRecord, 'id'>>,
    mode: 'append' | 'replace'
  ) => Promise<number>;
  importSoGpsReportRows: (
    rows: Array<Omit<PoReportRecord, 'id'>>,
    mode: 'append' | 'replace'
  ) => Promise<number>;
  importSoWholesaleYunaRows: (
    rows: Array<Omit<SoWholesaleRecord, 'id'>>,
    mode: 'append' | 'replace'
  ) => Promise<number>;
  importSoWholesaleGpsRows: (
    rows: Array<Omit<SoWholesaleRecord, 'id'>>,
    mode: 'append' | 'replace'
  ) => Promise<number>;
  importIntercompanyRows: (
    rows: Array<Omit<PoReportRecord, 'id'>>,
    mode: 'append' | 'replace'
  ) => Promise<number>;
  importItrListRows: (
    rows: Array<Omit<ItrListRecord, 'id'>>,
    mode: 'append' | 'replace'
  ) => Promise<number>;
  importStores: (rows: Array<Omit<StoreItem, 'id'>>, mode: 'append' | 'replace') => Promise<number>;
  importCustomTableRows: (
    tableId: string,
    rows: Array<Record<string, unknown>>,
    mode: 'append' | 'replace'
  ) => Promise<number>;
}

export interface CurrentTemplateRowCounts {
  itr: number;
  'itr-gps': number;
  report: number;
  'report-gps': number;
  so: number;
  'so-gps': number;
  'so-wholesale-yuna': number;
  'so-wholesale-gps': number;
  intercompany: number;
  'so-itr-list': number;
  'store-name': number;
}

/**
 * Pure mapper converting a sheet's 2D string rows into typed records for `targetId`.
 * Safe to run inside a Web Worker off the UI main thread.
 */
export function mapSheetRowsForTarget(
  targetId: ImportTargetId,
  rows: string[][],
  startRowNo: number,
  customTables: CustomTableDef[],
  nowIso: string = new Date().toISOString()
): unknown[] {
  if (rows.length === 0) return [];

  if (targetId.startsWith('custom:')) {
    const table = customTables.find((t) => t.id === targetId);
    if (!table) {
      throw new Error(`Tabel kustom "${targetId}" tidak ditemukan.`);
    }
    return mapParsedRowsToCustomTable(rows, table, nowIso);
  }

  switch (targetId) {
    case 'itr':
      return mapParsedRowsToITR(rows, startRowNo, nowIso, ITR_COLUMNS);
    case 'itr-gps':
      return mapParsedRowsToITR(rows, startRowNo, nowIso, ITR_GPS_COLUMNS);
    case 'report':
    case 'report-gps':
      return mapParsedRowsToITRReport(rows, startRowNo, nowIso);
    case 'so':
    case 'so-gps':
      return mapParsedRowsToPoReport(rows, startRowNo, false, nowIso);
    case 'so-wholesale-yuna':
    case 'so-wholesale-gps':
      return mapParsedRowsToSoWholesale(rows, startRowNo, nowIso);
    case 'intercompany':
      return mapParsedRowsToPoReport(rows, startRowNo, true, nowIso);
    case 'so-itr-list':
      return mapParsedRowsToItrList(rows, startRowNo, nowIso);
    case 'store-name':
      return mapParsedRowsToStores(rows);
    default:
      return [];
  }
}

/**
 * Dispatch already-mapped records (e.g., produced by the background Web Worker)
 * into the corresponding app import handler.
 */
export async function dispatchMappedRowsToTarget(
  targetId: ImportTargetId,
  mapped: unknown[],
  mode: 'append' | 'replace',
  handlers: MultiSheetImportHandlers
): Promise<number> {
  if (mapped.length === 0) return 0;

  if (targetId.startsWith('custom:')) {
    return handlers.importCustomTableRows(
      targetId,
      mapped as Array<Record<string, unknown>>,
      mode
    );
  }

  switch (targetId) {
    case 'itr':
      return handlers.importItrRows(mapped as Array<Omit<ITRRecord, 'id'>>, mode);
    case 'itr-gps':
      return handlers.importItrGpsRows(mapped as Array<Omit<ITRRecord, 'id'>>, mode);
    case 'report':
      return handlers.importItrReportRows(mapped as Array<Omit<ITRReportRecord, 'id'>>, mode);
    case 'report-gps':
      return handlers.importItrReportGpsRows(mapped as Array<Omit<ITRReportRecord, 'id'>>, mode);
    case 'so':
      return handlers.importSoReportRows(mapped as Array<Omit<PoReportRecord, 'id'>>, mode);
    case 'so-gps':
      return handlers.importSoGpsReportRows(mapped as Array<Omit<PoReportRecord, 'id'>>, mode);
    case 'so-wholesale-yuna':
      return handlers.importSoWholesaleYunaRows(
        mapped as Array<Omit<SoWholesaleRecord, 'id'>>,
        mode
      );
    case 'so-wholesale-gps':
      return handlers.importSoWholesaleGpsRows(
        mapped as Array<Omit<SoWholesaleRecord, 'id'>>,
        mode
      );
    case 'intercompany':
      return handlers.importIntercompanyRows(mapped as Array<Omit<PoReportRecord, 'id'>>, mode);
    case 'so-itr-list':
      return handlers.importItrListRows(mapped as Array<Omit<ItrListRecord, 'id'>>, mode);
    case 'store-name':
      return handlers.importStores(mapped as Array<Omit<StoreItem, 'id'>>, mode);
    default:
      return 0;
  }
}

/**
 * Map a single sheet's 2D rows and invoke the corresponding app import handler.
 */
export async function executeSheetImportToTarget(
  targetId: ImportTargetId,
  rows: string[][],
  mode: 'append' | 'replace',
  handlers: MultiSheetImportHandlers,
  currentCounts: CurrentTemplateRowCounts,
  customTables: CustomTableDef[]
): Promise<number> {
  if (rows.length === 0) return 0;
  const startRowNo =
    mode === 'replace' || targetId.startsWith('custom:')
      ? 1
      : (currentCounts[targetId as keyof CurrentTemplateRowCounts] ?? 0) + 1;
  const mapped = mapSheetRowsForTarget(targetId, rows, startRowNo, customTables);
  if (mapped.length === 0) return 0;
  return dispatchMappedRowsToTarget(targetId, mapped, mode, handlers);
}

/**
 * Generate a ready-to-fill multi-sheet .xlsx workbook containing one properly named sheet
 * per importable template (with exact column headers) so users can fill & re-upload effortlessly.
 */
export function buildSampleMultiSheetWorkbookBytes(catalog: ImportTargetOption[]): Uint8Array {
  const wb = XLSX.utils.book_new();
  const usedNames = new Set<string>();

  for (const target of catalog) {
    let sheetName = sanitizeExcelSheetName(target.excelSheetName);
    let suffix = 2;
    while (usedNames.has(sheetName.toLowerCase())) {
      const tag = ` ${suffix}`;
      sheetName = `${sheetName.slice(0, Math.max(1, 31 - tag.length))}${tag}`;
      suffix += 1;
    }
    usedNames.add(sheetName.toLowerCase());

    const ws = XLSX.utils.aoa_to_sheet([target.headers]);
    ws['!cols'] = target.headers.map((h) => ({ wch: Math.max(14, Math.min(34, h.length + 4)) }));
    XLSX.utils.book_append_sheet(wb, ws, sheetName);
  }

  const out = XLSX.write(wb, { bookType: 'xlsx', type: 'array' }) as ArrayBuffer;
  return new Uint8Array(out);
}
