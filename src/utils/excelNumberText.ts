const SCIENTIFIC_RE = /^[+-]?\d+(?:\.\d+)?[eE][+-]?\d+$/;
const LONG_DIGIT_RE = /\d{12,}/g;

export function isScientificNotation(raw: string): boolean {
  return SCIENTIFIC_RE.test(raw.trim());
}

function stripTrailingFractionZeros(value: string): string {
  if (!value.includes('.')) return value;
  return value.replace(/\.?0+$/, '');
}

/** Expand Excel scientific text into a plain decimal string without using Number. */
export function expandScientificNotation(raw: string): string | null {
  const text = raw.trim();
  const match = /^([+-])?(\d+)(?:\.(\d+))?[eE]([+-]?\d+)$/.exec(text);
  if (!match) return null;

  const negative = match[1] === '-';
  const fraction = match[3] ?? '';
  const exponent = Number(match[4]);
  if (!Number.isInteger(exponent)) return null;

  let digits = `${match[2]}${fraction}`.replace(/^0+(?=\d)/, '');
  if (!digits) digits = '0';
  const decimalIndex = match[2].length + exponent;

  let plain: string;
  if (decimalIndex <= 0) {
    plain = `0.${'0'.repeat(-decimalIndex)}${digits}`;
  } else if (decimalIndex >= digits.length) {
    plain = `${digits}${'0'.repeat(decimalIndex - digits.length)}`;
  } else {
    plain = `${digits.slice(0, decimalIndex)}.${digits.slice(decimalIndex)}`;
  }

  plain = stripTrailingFractionZeros(plain.replace(/^0+(?=\d)/, ''));
  if (plain.startsWith('.')) plain = `0${plain}`;
  if (!plain) plain = '0';
  return negative && plain !== '0' ? `-${plain}` : plain;
}

export function plainExcelNumber(value: number): string {
  if (!Number.isFinite(value)) return String(value);
  if (Number.isInteger(value) && Math.abs(value) <= Number.MAX_SAFE_INTEGER) {
    return String(value);
  }
  const raw = String(value);
  if (!/[eE]/.test(raw)) return raw;
  return expandScientificNotation(raw) ?? raw;
}

function scientificKey(raw: string): string | null {
  const text = raw.trim().toUpperCase().replace('E+', 'E+').replace('E-', 'E-');
  const match = /^([+-])?(\d+)(?:\.(\d+))?[E]([+-]?\d+)$/.exec(text);
  if (!match) return null;
  const decimals = match[3]?.length ?? 0;
  const sign = match[1] === '-' ? '-' : '';
  const mantissa = match[3] ? `${match[2]}.${match[3]}` : match[2];
  const exponent = Number(match[4]);
  if (!Number.isInteger(exponent)) return null;
  const expSign = exponent < 0 ? '-' : '+';
  return `${sign}${mantissa}E${expSign}${Math.abs(exponent)}|${decimals}`;
}

function fullNumberMatchesScientific(fullDigits: string, scientific: string): boolean {
  const key = scientificKey(scientific);
  if (!key) return false;
  const decimals = Number(key.split('|')[1]);
  const numeric = Number(fullDigits);
  if (!Number.isFinite(numeric)) return false;
  const rendered = numeric.toExponential(decimals).toUpperCase();
  const renderedKey = scientificKey(rendered);
  return renderedKey === key;
}

function collectLongDigitCandidates(contexts: readonly string[]): string[] {
  const found = new Set<string>();
  for (const context of contexts) {
    if (!context) continue;
    const matches = context.match(LONG_DIGIT_RE);
    if (!matches) continue;
    for (const candidate of matches) found.add(candidate);
  }
  return [...found];
}

/**
 * Turn an Excel scientific value into the full digit string.
 * When the same row still has the original long number, that number is restored.
 */
export function correctScientificNotation(raw: string, contexts: readonly string[] = []): string {
  const text = raw.trim();
  if (!isScientificNotation(text)) return raw;

  const candidates = collectLongDigitCandidates(contexts).filter((candidate) =>
    fullNumberMatchesScientific(candidate, text)
  );
  if (candidates.length === 1) return candidates[0];

  return expandScientificNotation(text) ?? raw;
}

function candidateRoundsToPlain(candidate: string, plain: string): boolean {
  const numeric = Number(candidate);
  if (!Number.isFinite(numeric)) return false;
  for (let decimals = 0; decimals <= 10; decimals += 1) {
    const expanded = expandScientificNotation(numeric.toExponential(decimals));
    if (expanded === plain) return true;
  }
  return false;
}

/** If a pasted scientific value was already expanded to trailing zeros, restore the full number from the same row. */
export function restoreLongNumberFromContext(raw: string, contexts: readonly string[] = []): string {
  const text = raw.trim();
  if (isScientificNotation(text)) return correctScientificNotation(text, contexts);
  if (!/^\d{12,}$/.test(text)) return raw;
  const matches = collectLongDigitCandidates(contexts).filter(
    (candidate) => candidate !== text && candidateRoundsToPlain(candidate, text)
  );
  return matches.length === 1 ? matches[0] : raw;
}

export function normalizeScientificMatrix(rows: string[][]): string[][] {
  for (let r = 0; r < rows.length; r += 1) {
    const row = rows[r];
    for (let c = 0; c < row.length; c += 1) {
      row[c] = restoreLongNumberFromContext(row[c], row);
    }
  }
  return rows;
}

export function normalizeRecordScientificNumbers<T extends Record<string, unknown>>(record: T): boolean {
  const contexts = Object.values(record).filter((value): value is string => typeof value === 'string');
  let changed = false;
  for (const key of Object.keys(record)) {
    const value = record[key];
    if (typeof value !== 'string' || !isScientificNotation(value)) continue;
    const corrected = restoreLongNumberFromContext(value, contexts);
    if (corrected !== value) {
      (record as Record<string, unknown>)[key] = corrected;
      changed = true;
    }
  }
  return changed;
}

export function normalizeRecordsScientificNumbers<T extends Record<string, unknown>>(records: T[]): boolean {
  let changed = false;
  for (const record of records) {
    if (normalizeRecordScientificNumbers(record)) changed = true;
  }
  return changed;
}

function looksLikeDateFormat(format: string | number | undefined, formatted: string | undefined): boolean {
  if (typeof format === 'string' && /[dmyhs]/i.test(format) && !/e\+/i.test(format)) return true;
  if (!formatted) return false;
  return /^\d{1,2}[./-]\d{1,2}[./-]\d{2,4}/.test(formatted) || /^\d{1,2}:\d{2}/.test(formatted);
}

export function plainExcelCellText(cell: {
  t?: string;
  v?: unknown;
  w?: string;
  z?: string | number;
}): string {
  if (!cell) return '';
  if (cell.t === 's' || cell.t === 'str' || cell.t === 'inlineStr') {
    const text = cell.v == null ? '' : String(cell.v).trim();
    return isScientificNotation(text) ? correctScientificNotation(text) : text;
  }
  if (cell.t === 'n' && typeof cell.v === 'number') {
    if (looksLikeDateFormat(cell.z, cell.w) && cell.w) return cell.w.trim();
    if (cell.w && isScientificNotation(cell.w)) return plainExcelNumber(cell.v);
    if (cell.w && !/[eE][+-]?\d+/.test(cell.w)) return cell.w.trim();
    return plainExcelNumber(cell.v);
  }
  if (cell.w != null && String(cell.w).trim()) {
    const formatted = String(cell.w).trim();
    return isScientificNotation(formatted) ? correctScientificNotation(formatted) : formatted;
  }
  if (cell.v == null) return '';
  const fallback = String(cell.v).trim();
  return isScientificNotation(fallback) ? correctScientificNotation(fallback) : fallback;
}

function decodeHtml(text: string): string {
  return text
    .replace(/<[^>]+>/g, '')
    .replace(/&nbsp;/gi, ' ')
    .replace(/&amp;/gi, '&')
    .replace(/&lt;/gi, '<')
    .replace(/&gt;/gi, '>')
    .replace(/&#(\d+);/g, (_, code: string) => String.fromCharCode(Number(code)))
    .trim();
}

/** Prefer Excel's full `x:num` value over the scientific text shown in a narrow column. */
export function tsvFromExcelHtml(html: string): string | null {
  if (!html || !/<t[dh]\b/i.test(html)) return null;

  const rows: string[][] = [];
  let sawFullNumber = false;
  const rowMatches = html.match(/<tr\b[\s\S]*?<\/tr>/gi) ?? [];
  for (const rowHtml of rowMatches) {
    const cells: string[] = [];
    const cellRe = /<t[dh]\b([^>]*)>([\s\S]*?)<\/t[dh]>/gi;
    let cellMatch: RegExpExecArray | null;
    while ((cellMatch = cellRe.exec(rowHtml))) {
      const attrs = cellMatch[1] ?? '';
      const inner = decodeHtml(cellMatch[2] ?? '');
      const numMatch = /\bx:num(?:=(?:"([^"]*)"|'([^']*)'|([^\s>]+)))?/i.exec(attrs);
      const numeric = numMatch?.[1] ?? numMatch?.[2] ?? numMatch?.[3] ?? '';
      if (numeric) {
        sawFullNumber = true;
        const plain = isScientificNotation(numeric)
          ? plainExcelNumber(Number(numeric))
          : numeric.trim();
        cells.push(plain);
      } else {
        cells.push(isScientificNotation(inner) ? correctScientificNotation(inner) : inner);
      }
    }
    if (cells.length > 0) rows.push(cells);
  }

  if (!sawFullNumber || rows.length === 0) return null;
  return normalizeScientificMatrix(rows)
    .map((row) => row.join('\t'))
    .join('\n');
}
