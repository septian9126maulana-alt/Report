import type { CellScalar, FilterCondition, FilterOperator } from './types';

export type AiDateFormatStyle =
  | 'long_id' // 10 April 2019
  | 'full_weekday_id' // Rabu, 10 April 2019
  | 'short_id' // 10 Apr 2019
  | 'month_year_id' // April 2019
  | 'month_only_id' // April
  | 'dmy_dot' // 10.04.19
  | 'dmy_slash' // 10/04/2019
  | 'iso'; // 2019-04-10

export interface ParsedDmyDate {
  year: number;
  month: number; // 1..12
  day: number; // 1..31
  sortKey: number; // YYYYMMDD integer for chronological comparison
  isoKey: string; // 2019-04-10
  dmyShort: string; // 10.04.19
  monthKey: string; // 2019-04
  idLong: string; // 10 April 2019
  idShort: string; // 10 Apr 2019
  idMonthYear: string; // April 2019
  idMonthName: string; // April
  idFullWithWeekday: string; // Rabu, 10 April 2019
}

export interface NaturalDateQuery {
  precision: 'day' | 'day_month' | 'month_year' | 'month' | 'year';
  year?: number;
  month?: number; // 1..12
  day?: number; // 1..31
  label: string;
}

export const ID_MONTH_NAMES = [
  'Januari',
  'Februari',
  'Maret',
  'April',
  'Mei',
  'Juni',
  'Juli',
  'Agustus',
  'September',
  'Oktober',
  'November',
  'Desember',
] as const;

export const ID_MONTH_SHORT = [
  'Jan',
  'Feb',
  'Mar',
  'Apr',
  'Mei',
  'Jun',
  'Jul',
  'Agu',
  'Sep',
  'Okt',
  'Nov',
  'Des',
] as const;

const ID_WEEKDAYS = [
  'Minggu',
  'Senin',
  'Selasa',
  'Rabu',
  'Kamis',
  'Jumat',
  'Sabtu',
] as const;

const MONTH_ALIAS_MAP: Record<string, number> = {
  januari: 1,
  january: 1,
  jan: 1,
  februari: 2,
  pebruari: 2,
  february: 2,
  feb: 2,
  peb: 2,
  maret: 3,
  march: 3,
  mar: 3,
  april: 4,
  apr: 4,
  mei: 5,
  may: 5,
  juni: 6,
  june: 6,
  jun: 6,
  juli: 7,
  july: 7,
  jul: 7,
  agustus: 8,
  august: 8,
  agu: 8,
  ags: 8,
  agst: 8,
  aug: 8,
  september: 9,
  sept: 9,
  sep: 9,
  oktober: 10,
  october: 10,
  okt: 10,
  oct: 10,
  november: 11,
  nopember: 11,
  nov: 11,
  nop: 11,
  desember: 12,
  december: 12,
  des: 12,
  dec: 12,
};

const MONTH_REGEX_PART = Object.keys(MONTH_ALIAS_MAP)
  .sort((a, b) => b.length - a.length)
  .join('|');

const ID_UNITS: Record<string, number> = {
  nol: 0,
  satu: 1,
  se: 1,
  dua: 2,
  tiga: 3,
  empat: 4,
  lima: 5,
  enam: 6,
  tujuh: 7,
  delapan: 8,
  sembilan: 9,
  sepuluh: 10,
  sebelas: 11,
};

function expandTwoDigitYear(y: number): number {
  if (y >= 100) return y;
  return y >= 70 ? 1900 + y : 2000 + y;
}

function isValidCalendarDate(year: number, month: number, day: number): boolean {
  if (!Number.isInteger(year) || !Number.isInteger(month) || !Number.isInteger(day)) return false;
  if (year < 1900 || year > 2199 || month < 1 || month > 12 || day < 1 || day > 31) return false;
  const d = new Date(Date.UTC(year, month - 1, day));
  return d.getUTCFullYear() === year && d.getUTCMonth() === month - 1 && d.getUTCDate() === day;
}

function buildParsedDate(year: number, month: number, day: number): ParsedDmyDate | null {
  if (!isValidCalendarDate(year, month, day)) return null;
  const dd = String(day).padStart(2, '0');
  const mm = String(month).padStart(2, '0');
  const yy = String(year % 100).padStart(2, '0');
  const monthName = ID_MONTH_NAMES[month - 1];
  const monthShort = ID_MONTH_SHORT[month - 1];
  const weekdayIdx = new Date(Date.UTC(year, month - 1, day)).getUTCDay();
  const weekday = ID_WEEKDAYS[weekdayIdx];

  return {
    year,
    month,
    day,
    sortKey: year * 10000 + month * 100 + day,
    isoKey: `${year}-${mm}-${dd}`,
    dmyShort: `${dd}.${mm}.${yy}`,
    monthKey: `${year}-${mm}`,
    idLong: `${day} ${monthName} ${year}`,
    idShort: `${day} ${monthShort} ${year}`,
    idMonthYear: `${monthName} ${year}`,
    idMonthName: monthName,
    idFullWithWeekday: `${weekday}, ${day} ${monthName} ${year}`,
  };
}

/**
 * Parses Indonesian spelled-out numbers commonly used in dates/years:
 * - Days: "satu" -> 1, "sepuluh" -> 10, "lima belas" -> 15, "dua puluh lima" -> 25, "tiga puluh satu" -> 31
 * - Years: "dua ribu sembilan belas" -> 2019, "dua ribu dua puluh lima" -> 2025, "sembilan belas" -> 19
 */
export function parseIndonesianSpelledNumber(raw: string): number | null {
  const cleaned = raw.trim().toLowerCase().replace(/[^a-z0-9\s]/g, ' ').replace(/\s+/g, ' ');
  if (!cleaned) return null;
  if (/^\d{1,4}$/.test(cleaned)) return Number(cleaned);

  const tokens = cleaned.split(' ');
  let total = 0;
  let current = 0;
  let matchedAny = false;

  for (let i = 0; i < tokens.length; i += 1) {
    const tok = tokens[i];
    if (tok in ID_UNITS) {
      current += ID_UNITS[tok];
      matchedAny = true;
    } else if (tok === 'belas') {
      current = (current === 0 ? 1 : current) + 10;
      matchedAny = true;
    } else if (tok === 'puluh') {
      current = (current === 0 ? 1 : current) * 10;
      matchedAny = true;
    } else if (tok === 'seratus') {
      current += 100;
      matchedAny = true;
    } else if (tok === 'ratus') {
      current = (current === 0 ? 1 : current) * 100;
      matchedAny = true;
    } else if (tok === 'seribu') {
      total += 1000;
      current = 0;
      matchedAny = true;
    } else if (tok === 'ribu') {
      total += (current === 0 ? 1 : current) * 1000;
      current = 0;
      matchedAny = true;
    } else {
      return null;
    }
  }

  if (!matchedAny) return null;
  return total + current;
}

export function lookupMonthNumber(rawMonth: string): number | null {
  const key = rawMonth.trim().toLowerCase().replace(/\.$/, '');
  if (key in MONTH_ALIAS_MAP) return MONTH_ALIAS_MAP[key];
  const num = parseIndonesianSpelledNumber(key);
  if (num !== null && num >= 1 && num <= 12) return num;
  return null;
}

/**
 * Parses any cell or text date using the workspace convention:
 * - DD.MM.YY (left = day, middle = month, right = year, e.g. "10.04.19" -> 10 April 2019)
 * - DD/MM/YY, DD-MM-YY, DD.MM.YYYY, DD/MM/YYYY, DD-MM-YYYY
 * - ISO YYYY-MM-DD / YYYY/MM/DD
 * - Excel serial date numbers (30000..65000)
 * - Indonesian & English spelled-out dates ("10 April 2019", "sepuluh April 2019", "10-Apr-19", "April 10, 2019")
 */
export function parseDmyFlexibleDate(raw: CellScalar | undefined): ParsedDmyDate | null {
  if (raw === undefined || raw === null) return null;

  // Excel serial number (days since 1899-12-30)
  if (typeof raw === 'number' && Number.isFinite(raw) && raw >= 25000 && raw <= 75000) {
    const utcMs = Date.UTC(1899, 11, 30) + Math.floor(raw) * 86400000;
    const d = new Date(utcMs);
    return buildParsedDate(d.getUTCFullYear(), d.getUTCMonth() + 1, d.getUTCDate());
  }

  const s = String(raw).trim();
  if (!s) return null;

  // Strip optional leading Indonesian weekday ("Rabu, 10 April 2019")
  const noWeekday = s.replace(
    /^(?:minggu|senin|selasa|rabu|kamis|jumat|jum'at|sabtu|sun|mon|tue|wed|thu|fri|sat)[a-z]*\s*,?\s+/i,
    ''
  );

  // 1. ISO YYYY-MM-DD or YYYY/MM/DD (4-digit year first)
  const isoMatch = /^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})(?:[T\s].*)?$/.exec(noWeekday);
  if (isoMatch) {
    return buildParsedDate(Number(isoMatch[1]), Number(isoMatch[2]), Number(isoMatch[3]));
  }

  // 2. DD.MM.YY / DD.MM.YYYY / DD/MM/YY / DD-MM-YYYY (Day LEFT, Month MIDDLE, Year RIGHT)
  const dmyMatch = /^(\d{1,2})[./-](\d{1,2})[./-](\d{2,4})(?:\s.*)?$/.exec(noWeekday);
  if (dmyMatch) {
    const day = Number(dmyMatch[1]);
    const month = Number(dmyMatch[2]);
    const year = expandTwoDigitYear(Number(dmyMatch[3]));
    return buildParsedDate(year, month, day);
  }

  // 3. Spelled month with day first: "10 April 2019", "10-Apr-19", "sepuluh April 2019", "sepuluh april dua ribu sembilan belas"
  const dayFirstRx = new RegExp(
    `^([\\da-z\\s]{1,28}?)[\\s./-]+(${MONTH_REGEX_PART})[\\s.,/-]+'?(?:tahun\\s+)?([\\da-z\\s]{2,36})$`,
    'i'
  );
  const dfm = dayFirstRx.exec(noWeekday);
  if (dfm) {
    const day = parseIndonesianSpelledNumber(dfm[1]);
    const month = lookupMonthNumber(dfm[2]);
    const rawYear = parseIndonesianSpelledNumber(dfm[3]);
    if (day !== null && month !== null && rawYear !== null) {
      return buildParsedDate(expandTwoDigitYear(rawYear), month, day);
    }
  }

  // 4. English month-first: "April 10, 2019"
  const monthFirstRx = new RegExp(
    `^(${MONTH_REGEX_PART})\\s+(\\d{1,2})(?:st|nd|rd|th)?\\s*,\\s*'?(\\d{2,4})$`,
    'i'
  );
  const mfm = monthFirstRx.exec(noWeekday);
  if (mfm) {
    const month = lookupMonthNumber(mfm[1]);
    const day = Number(mfm[2]);
    const year = expandTwoDigitYear(Number(mfm[3]));
    if (month !== null) return buildParsedDate(year, month, day);
  }

  return null;
}

/**
 * Parses a natural date query from Indonesian/English text or numbers into a structured query:
 * - "10 April 2019" / "sepuluh April 2019" / "10.04.19" -> precision: 'day'
 * - "10 April" / "sepuluh April" -> precision: 'day_month'
 * - "April 2019" / "Apr 19" -> precision: 'month_year'
 * - "April" / "Apr" -> precision: 'month'
 * - "2019" / "tahun 2019" -> precision: 'year'
 */
export function parseNaturalDateQuery(raw: string): NaturalDateQuery | null {
  const cleaned = raw
    .trim()
    .replace(/^(?:tanggal|tgl|bulan|bln|tahun|thn)\s+/i, '')
    .replace(/[.,!?]+$/g, '')
    .trim();
  if (!cleaned) return null;

  // Exact full date first
  const full = parseDmyFlexibleDate(cleaned);
  if (full) {
    return {
      precision: 'day',
      year: full.year,
      month: full.month,
      day: full.day,
      label: full.idLong,
    };
  }

  // Day + Month without year: "10 April" or "sepuluh April"
  const dayMonthRx = new RegExp(`^([\\da-z\\s]{1,24}?)[\\s/-]+(${MONTH_REGEX_PART})$`, 'i');
  const dm = dayMonthRx.exec(cleaned);
  if (dm) {
    const day = parseIndonesianSpelledNumber(dm[1]);
    const month = lookupMonthNumber(dm[2]);
    if (day !== null && day >= 1 && day <= 31 && month !== null) {
      return {
        precision: 'day_month',
        month,
        day,
        label: `${day} ${ID_MONTH_NAMES[month - 1]}`,
      };
    }
  }

  // Month + Year: "April 2019", "Apr '19", "April dua ribu sembilan belas"
  const monthYearRx = new RegExp(
    `^(${MONTH_REGEX_PART})[\\s./-]+'?(?:tahun\\s+)?([\\da-z\\s]{2,36})$`,
    'i'
  );
  const my = monthYearRx.exec(cleaned);
  if (my) {
    const month = lookupMonthNumber(my[1]);
    const rawYear = parseIndonesianSpelledNumber(my[2]);
    if (month !== null && rawYear !== null) {
      const year = expandTwoDigitYear(rawYear);
      if (year >= 1900 && year <= 2199) {
        return {
          precision: 'month_year',
          year,
          month,
          label: `${ID_MONTH_NAMES[month - 1]} ${year}`,
        };
      }
    }
  }

  // Month only: "April", "Januari", "Apr"
  const monthOnly = lookupMonthNumber(cleaned);
  if (monthOnly !== null && !/^\d+$/.test(cleaned)) {
    return {
      precision: 'month',
      month: monthOnly,
      label: ID_MONTH_NAMES[monthOnly - 1],
    };
  }

  // Year only: "2019" or "dua ribu sembilan belas"
  const rawYear = parseIndonesianSpelledNumber(cleaned);
  if (rawYear !== null && rawYear >= 1990 && rawYear <= 2099) {
    return {
      precision: 'year',
      year: rawYear,
      label: `Tahun ${rawYear}`,
    };
  }

  return null;
}

function queryBounds(q: NaturalDateQuery): { startKey: number; endKey: number } | null {
  if (q.precision === 'day' && q.year && q.month && q.day) {
    const k = q.year * 10000 + q.month * 100 + q.day;
    return { startKey: k, endKey: k };
  }
  if (q.precision === 'month_year' && q.year && q.month) {
    return {
      startKey: q.year * 10000 + q.month * 100 + 1,
      endKey: q.year * 10000 + q.month * 100 + 31,
    };
  }
  if (q.precision === 'year' && q.year) {
    return {
      startKey: q.year * 10000 + 101,
      endKey: q.year * 10000 + 1231,
    };
  }
  return null;
}

/**
 * Evaluates a date filter condition when `targetValue` represents a spelled-out or formatted date
 * and `cellValue` is a DD.MM.YY (or any valid) date. Returns null if targetValue is not a date query
 * so normal string/numeric filtering continues untouched.
 */
export function evaluateDateCondition(
  cellValue: CellScalar | undefined,
  operator: FilterOperator,
  targetValue: string
): boolean | null {
  // Never hijack plain numeric thresholds like Qty > 100 or Year-less numbers unless 4-digit year 1990..2099 or month/date string
  const trimmedTarget = targetValue.trim();
  if (/^\d{1,3}$/.test(trimmedTarget)) return null;

  const query = parseNaturalDateQuery(trimmedTarget);
  if (!query) return null;

  // Plain 4-digit year string (e.g. "2019") should only evaluate as date if cellValue itself looks like a date!
  const cellDate = parseDmyFlexibleDate(cellValue);
  if (!cellDate) {
    // If target was explicitly a month/date (contains letters or dots/slashes), a non-date cell doesn't match
    if (query.precision !== 'year') {
      return operator === 'neq' || operator === 'not_contains';
    }
    return null;
  }

  const matchesExactBucket = (): boolean => {
    switch (query.precision) {
      case 'day':
        return (
          cellDate.year === query.year &&
          cellDate.month === query.month &&
          cellDate.day === query.day
        );
      case 'day_month':
        return cellDate.month === query.month && cellDate.day === query.day;
      case 'month_year':
        return cellDate.year === query.year && cellDate.month === query.month;
      case 'month':
        return cellDate.month === query.month;
      case 'year':
        return cellDate.year === query.year;
    }
  };

  if (operator === 'eq' || operator === 'contains') {
    return matchesExactBucket();
  }
  if (operator === 'neq' || operator === 'not_contains') {
    return !matchesExactBucket();
  }

  const bounds = queryBounds(query);
  if (!bounds) {
    // Month-only ordering fallback
    if (query.month !== undefined) {
      if (operator === 'gt') return cellDate.month > query.month;
      if (operator === 'gte') return cellDate.month >= query.month;
      if (operator === 'lt') return cellDate.month < query.month;
      if (operator === 'lte') return cellDate.month <= query.month;
    }
    return false;
  }

  if (operator === 'gt') return cellDate.sortKey > bounds.endKey;
  if (operator === 'gte') return cellDate.sortKey >= bounds.startKey;
  if (operator === 'lt') return cellDate.sortKey < bounds.startKey;
  if (operator === 'lte') return cellDate.sortKey <= bounds.endKey;

  return false;
}

/**
 * Formats a DD.MM.YY (or any flexible date) cell into Indonesian words ("tulisan huruf") or target date format.
 */
export function formatDateValue(raw: CellScalar | undefined, style: AiDateFormatStyle): CellScalar {
  if (raw === undefined || raw === null) return '';
  const parsed = parseDmyFlexibleDate(raw);
  if (!parsed) return raw;

  switch (style) {
    case 'long_id':
      return parsed.idLong; // 10 April 2019
    case 'full_weekday_id':
      return parsed.idFullWithWeekday; // Rabu, 10 April 2019
    case 'short_id':
      return parsed.idShort; // 10 Apr 2019
    case 'month_year_id':
      return parsed.idMonthYear; // April 2019
    case 'month_only_id':
      return parsed.idMonthName; // April
    case 'dmy_dot':
      return parsed.dmyShort; // 10.04.19
    case 'dmy_slash': {
      const dd = String(parsed.day).padStart(2, '0');
      const mm = String(parsed.month).padStart(2, '0');
      return `${dd}/${mm}/${parsed.year}`; // 10/04/2019
    }
    case 'iso':
      return parsed.isoKey; // 2019-04-10
  }
}

export function describeDateFormatStyle(style: AiDateFormatStyle): string {
  switch (style) {
    case 'long_id':
      return 'Tulisan huruf lengkap (contoh: 10 April 2019)';
    case 'full_weekday_id':
      return 'Tulisan huruf dengan nama hari (contoh: Rabu, 10 April 2019)';
    case 'short_id':
      return 'Tulisan huruf bulan singkat (contoh: 10 Apr 2019)';
    case 'month_year_id':
      return 'Bulan dan tahun huruf (contoh: April 2019)';
    case 'month_only_id':
      return 'Nama bulan huruf (contoh: April)';
    case 'dmy_dot':
      return 'Format DD.MM.YY (contoh: 10.04.19)';
    case 'dmy_slash':
      return 'Format DD/MM/YYYY (contoh: 10/04/2019)';
    case 'iso':
      return 'Format ISO YYYY-MM-DD (contoh: 2019-04-10)';
  }
}

/**
 * Detects whether a column in a dataset holds date values (by header name or DD.MM.YY cell values).
 */
export function isDatasetDateColumn(
  colName: string,
  rows: Array<Record<string, CellScalar>>
): boolean {
  if (/\b(date|tanggal|tgl|open\s*store|posting|due)\b/i.test(colName)) {
    return true;
  }
  const sample = rows
    .slice(0, 40)
    .map((r) => r[colName])
    .filter((v) => v !== undefined && v !== null && String(v).trim() !== '');
  if (sample.length === 0) return false;
  const dateHits = sample.filter((v) => {
    if (typeof v === 'number') return false;
    return parseDmyFlexibleDate(v) !== null;
  }).length;
  return dateHits / sample.length >= 0.7;
}

/**
 * Extracts explicit date column hint near a date expression if user named a specific date column
 * (e.g. "TO Date bulan April 2019", "TIn Date 10 April 2019", "ITR Date", "SO Date", "PO Date").
 */
function detectTargetDateColumnHint(prompt: string): string {
  const explicitCols: Array<{ rx: RegExp; col: string }> = [
    { rx: /\b(itr\s*date|tanggal\s*itr|tgl\s*itr)\b/i, col: 'ITR Date' },
    { rx: /\b(to\s*date|tout\s*date|tanggal\s*tout|tanggal\s*to)\b/i, col: 'TO Date' },
    { rx: /\b(tin\s*date|tanggal\s*tin|tgl\s*tin)\b/i, col: 'TIn Date' },
    { rx: /\b(po\s*date|tanggal\s*po)\b/i, col: 'PO Date' },
    { rx: /\b(so\s*date|tanggal\s*so)\b/i, col: 'SO Date' },
    { rx: /\b(posting\s*date|tanggal\s*posting)\b/i, col: 'Posting Date' },
    { rx: /\b(date\s*copy)\b/i, col: 'Date Copy' },
  ];
  for (const item of explicitCols) {
    if (item.rx.test(prompt)) return item.col;
  }
  return 'Tanggal';
}

const SPELLED_DAY_PART =
  '(?:\\d{1,2}|sepuluh|sebelas|dua\\s+puluh\\s+(?:satu|dua|tiga|empat|lima|enam|tujuh|delapan|sembilan)|tiga\\s+puluh\\s+satu|tiga\\s+puluh|dua\\s+puluh|(?:dua|tiga|empat|lima|enam|tujuh|delapan|sembilan)\\s+belas|satu|dua|tiga|empat|lima|enam|tujuh|delapan|sembilan)';

const SPELLED_YEAR_PART =
  "(?:'?\\d{2,4}|dua\\s+ribu(?:\\s+(?:sepuluh|sebelas|dua\\s+puluh\\s+(?:satu|dua|tiga|empat|lima|enam|tujuh|delapan|sembilan)|dua\\s+puluh|(?:dua|tiga|empat|lima|enam|tujuh|delapan|sembilan)\\s+belas|satu|dua|tiga|empat|lima|enam|tujuh|delapan|sembilan))?)";

/**
 * Extracts natural-language Indonesian/English date filters from a user prompt:
 * - Date range: "dari tanggal 1 April 2019 sampai 15 April 2019", "bulan Januari sampai Maret 2025"
 * - Comparison: "setelah 10 April 2019", "sebelum 10 April 2019", "mulai 1 April 2019"
 * - Exact day: "tanggal 10 April 2019", "tanggal sepuluh April 2019", "10.04.19"
 * - Month + Year or Month only: "bulan April 2019", "April 2019", "bulan April"
 * - Year only: "tahun 2019"
 *
 * Skips phrases that are clearly format examples (e.g. "ubah ke format 10 April 2019").
 */
export function extractDateFiltersFromPrompt(prompt: string): FilterCondition[] {
  // Remove format-example clauses like "ke format 10 April 2019" / "seperti 10 April 2019" so they aren't treated as filters
  const sanitized = prompt.replace(
    /\b(?:menjadi|jadi|ke|berupa|seperti|contoh(?:nya)?)\s+(?:format\s+)?(?:tulisan\s+huruf\s+)?(?:seperti\s+|misalnya\s+|mis\.\s*)?(?:(?:rabu|senin|selasa|kamis|jumat|sabtu|minggu)\s*,?\s*)?(?:\d{1,2}[./-]\d{1,2}[./-]\d{2,4}|\d{1,2}\s+(?:januari|februari|maret|april|mei|juni|juli|agustus|september|oktober|november|desember|jan|feb|mar|apr|jun|jul|agu|sep|okt|nov|des)\s+\d{2,4})/gi,
    ' '
  );

  const dateCol = detectTargetDateColumnHint(sanitized);
  const filters: FilterCondition[] = [];

  const dateExprToken = `(?:${SPELLED_DAY_PART}\\s+(?:${MONTH_REGEX_PART})(?:\\s+${SPELLED_YEAR_PART})?|(?:${MONTH_REGEX_PART})(?:\\s+${SPELLED_YEAR_PART})?|\\d{1,2}[./-]\\d{1,2}[./-]\\d{2,4}|\\d{4}-\\d{1,2}-\\d{1,2})`;

  // 1. Date range: "dari (tanggal|bulan)? X sampai/hingga/s.d./- Y" or "antara X dan Y"
  const rangeRx = new RegExp(
    `\\b(?:dari|mulai|antara)\\s+(?:tanggal\\s+|tgl\\s+|bulan\\s+)?(${dateExprToken})\\s+(?:sampai(?:\\s+dengan)?|hingga|s\\.?d\\.?|ke|dan|-)\\s+(?:tanggal\\s+|tgl\\s+|bulan\\s+)?(${dateExprToken})\\b`,
    'i'
  );
  const rangeM = rangeRx.exec(sanitized);
  if (rangeM) {
    let qStart = parseNaturalDateQuery(rangeM[1]);
    const qEnd = parseNaturalDateQuery(rangeM[2]);
    if (qStart && qEnd) {
      // Inherit year from qEnd when user writes "dari 1 April sampai 15 April 2019" or "dari Januari sampai Maret 2025"
      if (!qStart.year && qEnd.year) {
        if (qStart.precision === 'day_month' && qStart.day && qStart.month) {
          qStart = {
            precision: 'day',
            year: qEnd.year,
            month: qStart.month,
            day: qStart.day,
            label: `${qStart.day} ${ID_MONTH_NAMES[qStart.month - 1]} ${qEnd.year}`,
          };
        } else if (qStart.precision === 'month' && qStart.month) {
          qStart = {
            precision: 'month_year',
            year: qEnd.year,
            month: qStart.month,
            label: `${ID_MONTH_NAMES[qStart.month - 1]} ${qEnd.year}`,
          };
        }
      }
      filters.push({ column: dateCol, operator: 'gte', value: qStart.label });
      filters.push({ column: dateCol, operator: 'lte', value: qEnd.label });
      return filters;
    }
  }

  // 2. Relative comparison: "setelah/sesudah/sebelum/mulai/sejak <date>"
  const cmpRx = new RegExp(
    `\\b(setelah|sesudah|lewat|mulai|sejak|sebelum|maksimal|hingga|sampai)\\s+(?:tanggal\\s+|tgl\\s+|bulan\\s+)?(${dateExprToken})\\b`,
    'i'
  );
  const cmpM = cmpRx.exec(sanitized);
  if (cmpM) {
    const kw = cmpM[1].toLowerCase();
    const q = parseNaturalDateQuery(cmpM[2]);
    if (q) {
      const op: FilterOperator =
        kw === 'setelah' || kw === 'sesudah' || kw === 'lewat'
          ? 'gt'
          : kw === 'mulai' || kw === 'sejak'
            ? 'gte'
            : kw === 'sebelum'
              ? 'lt'
              : 'lte';
      filters.push({ column: dateCol, operator: op, value: q.label });
      return filters;
    }
  }

  // 3. Exact day + spelled month + optional year: "10 April 2019", "sepuluh April 2019", "10 April"
  const exactDayMonthRx = new RegExp(
    `\\b(?:tanggal\\s+|tgl\\s+)?(${SPELLED_DAY_PART})\\s+(${MONTH_REGEX_PART})(?:\\s+(?:tahun\\s+)?(${SPELLED_YEAR_PART}))?\\b`,
    'i'
  );
  const edm = exactDayMonthRx.exec(sanitized);
  if (edm) {
    const candidate = [edm[1], edm[2], edm[3]].filter(Boolean).join(' ');
    const q = parseNaturalDateQuery(candidate);
    if (q) {
      filters.push({ column: dateCol, operator: 'eq', value: q.label });
      return filters;
    }
  }

  // 4. Numeric DD.MM.YY / DD/MM/YYYY / YYYY-MM-DD mentioned as filter
  const numericDateRx = /\b(?:tanggal\s+|tgl\s+)?(\d{1,2}[./-]\d{1,2}[./-]\d{2,4}|\d{4}-\d{1,2}-\d{1,2})\b/i;
  const ndm = numericDateRx.exec(sanitized);
  if (ndm) {
    const q = parseNaturalDateQuery(ndm[1]);
    if (q) {
      filters.push({ column: dateCol, operator: 'eq', value: q.label });
      return filters;
    }
  }

  // 5. Month + Year or Month only: "bulan April 2019", "April 2019", "bulan April"
  const monthYearFilterRx = new RegExp(
    `\\b(?:bulan\\s+|bln\\s+)?(${MONTH_REGEX_PART})\\s+(?:tahun\\s+)?(${SPELLED_YEAR_PART})\\b`,
    'i'
  );
  const mym = monthYearFilterRx.exec(sanitized);
  if (mym) {
    const q = parseNaturalDateQuery(`${mym[1]} ${mym[2]}`);
    if (q) {
      filters.push({ column: dateCol, operator: 'eq', value: q.label });
      return filters;
    }
  }

  // Month-only (requires "bulan/bln/pada/di/untuk/filter/saring/data" OR full Indonesian month name so "May" doesn't misfire)
  const monthOnlyRx = new RegExp(
    `\\b(?:bulan|bln|pada|di|untuk|filter|saring|data|khusus|hanya)\\s+(${MONTH_REGEX_PART})\\b|\\b(januari|februari|pebruari|maret|april|juni|juli|agustus|september|oktober|november|nopember|desember)\\b`,
    'i'
  );
  const mom = monthOnlyRx.exec(sanitized);
  if (mom) {
    const rawM = mom[1] ?? mom[2];
    const q = parseNaturalDateQuery(rawM);
    if (q) {
      filters.push({ column: dateCol, operator: 'eq', value: q.label });
      return filters;
    }
  }

  // 6. Year only: "tahun 2019" / "tahun dua ribu sembilan belas"
  const yearOnlyRx = new RegExp(`\\b(?:tahun|thn)\\s+(${SPELLED_YEAR_PART})\\b`, 'i');
  const yom = yearOnlyRx.exec(sanitized);
  if (yom) {
    const q = parseNaturalDateQuery(yom[1]);
    if (q && q.precision === 'year') {
      filters.push({ column: dateCol, operator: 'eq', value: String(q.year) });
      return filters;
    }
  }

  return filters;
}

/**
 * Detects when the user asks to convert/format date values into Indonesian words ("tulisan huruf")
 * or a specific date format (e.g. "ubah tanggal menjadi tulisan huruf", "ubah format tanggal jadi 10 April 2019").
 */
export function detectDateFormatStyleIntent(prompt: string): AiDateFormatStyle | null {
  const lower = prompt.toLowerCase();
  const mentionsDate = /\b(tanggal|tgl|date|bulan)\b/i.test(lower);
  if (!mentionsDate) return null;

  const wantsConvert =
    /\b(ubah|ganti|konversi|format(?:kan)?|tampilkan|tulis(?:kan)?|jadikan|rubah|buat(?:kan)?)\b/i.test(
      lower
    );
  if (!wantsConvert) return null;

  // Check explicit non-word numeric targets first
  if (/\b(dd\.mm\.yy|titik|angka\s+titik)\b/i.test(lower)) return 'dmy_dot';
  if (/\b(dd\/mm\/yyyy|garis\s+miring)\b/i.test(lower)) return 'dmy_slash';
  if (/\b(yyyy-mm-dd|format\s+iso)\b/i.test(lower)) return 'iso';

  // Spelled-out / word-based Indonesian date formats ("tulisan huruf", "nama bulan", "10 April 2019")
  const wantsWords =
    /\b(tulisan\s*huruf|format\s*huruf|bentuk\s*huruf|pakai\s*huruf|dengan\s*huruf|jadi\s*huruf|menjadi\s*huruf|ke\s*huruf|nama\s*bulan|bulan\s*huruf|huruf\s*bulan|bahasa\s*indonesia|teks\s*tanggal|teks\s*bulan)\b/i.test(
      lower
    ) ||
    new RegExp(
      `\\b(?:menjadi|jadi|ke|format|seperti|contoh)\\s+(?:(?:rabu|senin|selasa|kamis|jumat|sabtu|minggu)\\s*,?\\s*)?\\d{1,2}\\s+(?:${MONTH_REGEX_PART})\\s+\\d{2,4}\\b`,
      'i'
    ).test(lower);

  if (!wantsWords) return null;

  if (/\b(nama\s*hari|dengan\s*hari|rabu|senin|selasa|kamis|jumat|sabtu|minggu)\b/i.test(lower)) {
    return 'full_weekday_id';
  }
  if (/\b(singkat|singkatan|3\s*huruf|tiga\s*huruf)\b/i.test(lower)) {
    return 'short_id';
  }
  if (/\b(bulan\s+dan\s+tahun\s+saja|hanya\s+bulan\s+dan\s+tahun)\b/i.test(lower)) {
    return 'month_year_id';
  }
  if (/\b(nama\s+bulan\s+saja|hanya\s+nama\s+bulan|bulan\s+saja)\b/i.test(lower)) {
    return 'month_only_id';
  }

  return 'long_id';
}
