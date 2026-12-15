import {
  CellError,
  DetailedCellError,
  ErrorType,
  FunctionArgumentType,
  FunctionPlugin,
  HyperFormula,
  SimpleRangeValue,
} from 'hyperformula';
import type { FunctionPluginDefinition } from 'hyperformula';
import type {
  AiDataset,
  CellScalar,
  FormulaAuditReport,
  FormulaCellEntry,
  FormulaCompatibilityReport,
  FormulaCompatibilityTestItem,
} from './types';

// ---------------------------------------------------------------------------
// Helper utilities for Excel A1 addresses & HyperFormula interoperability
// ---------------------------------------------------------------------------

export function colIndexToLetter(index: number): string {
  let col = '';
  let n = index + 1;
  while (n > 0) {
    const rem = (n - 1) % 26;
    col = String.fromCharCode(65 + rem) + col;
    n = Math.floor((n - 1) / 26);
  }
  return col;
}

export function letterToColIndex(letters: string): number {
  let result = 0;
  const upper = letters.toUpperCase();
  for (let i = 0; i < upper.length; i += 1) {
    result = result * 26 + (upper.charCodeAt(i) - 64);
  }
  return result - 1;
}

export function sanitizeExcelSheetName(raw: string, fallback = 'Sheet1'): string {
  const cleaned = (raw || fallback)
    .replace(/[\\/?*[\]:']/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .slice(0, 31);
  return cleaned || fallback;
}

/**
 * Normalizes bare Excel TRUE / FALSE keywords outside string literals into TRUE() / FALSE()
 * for HyperFormula 2.7.0 compatibility while leaving Excel export formulas untouched.
 */
export function normalizeFormulaForHyperFormula(formula: string): string {
  if (!formula.startsWith('=')) return formula;
  let out = '';
  let inQuotes = false;
  let token = '';

  const flushToken = () => {
    if (!token) return;
    out += token;
    token = '';
  };

  for (let i = 0; i < formula.length; i += 1) {
    const ch = formula[i];
    if (ch === '"') {
      flushToken();
      inQuotes = !inQuotes;
      out += ch;
      continue;
    }
    if (inQuotes) {
      out += ch;
      continue;
    }
    if (/[A-Za-z0-9_.]/.test(ch)) {
      token += ch;
    } else {
      if (
        (token.toUpperCase() === 'TRUE' || token.toUpperCase() === 'FALSE') &&
        ch !== '(' &&
        ch !== '!'
      ) {
        out += `${token.toUpperCase()}()`;
      } else {
        out += token;
      }
      token = '';
      out += ch;
    }
  }
  if (token) {
    if (token.toUpperCase() === 'TRUE' || token.toUpperCase() === 'FALSE') {
      out += `${token.toUpperCase()}()`;
    } else {
      out += token;
    }
  }
  return out;
}

export function extractFormulaFunctions(formula: string): string[] {
  if (!formula.startsWith('=')) return [];
  // Strip quoted strings so text literals aren't mistaken for function names
  const stripped = formula.replace(/"(?:[^"]|"")*"/g, '""');
  const found = new Set<string>();
  const regex = /\b([A-Z][A-Z0-9_.]*)\s*\(/gi;
  let m: RegExpExecArray | null;
  while ((m = regex.exec(stripped)) !== null) {
    found.add(m[1].toUpperCase());
  }
  return Array.from(found);
}

const UNSUPPORTED_FUNCTION_ALTERNATIVES: Record<string, string> = {
  LAMBDA: 'Gunakan rumus kolom standar (mis. =IF(...), =SUMIFS(...)) atau simpan alur kerja ke Memori AI.',
  LET: 'Pecah perhitungan ke kolom bantu atau gunakan rumus bersarang standar Excel.',
  REDUCE: 'Gunakan SUM, SUMPRODUCT, atau agregasi kelompok (group_sum) di Asisten AI.',
  SCAN: 'Gunakan rumus saldo berjalan (=SUM($B$2:B2)) yang kompatibel dengan semua versi Excel.',
  MAP: 'Gunakan autofill rumus baris per baris di seluruh tabel.',
  STOCKHISTORY: 'Upload file harga historis (.xlsx/.csv) lalu cocokkan dengan XLOOKUP / VLOOKUP.',
  WEBSERVICE: 'Upload data sumber secara lokal agar perhitungan tetap deterministik dan offline.',
  PIVOTBY: 'Gunakan perintah "Buat Pivot Table" di Asisten AI untuk membuat sheet Pivot Table otomatis.',
  GROUPBY: 'Gunakan perintah "Jumlahkan / Rata-rata berdasarkan <Kolom>" (SUMIFS / AVERAGEIFS).',
  REGEXEXTRACT: 'Gunakan Text to Columns, Flash Fill, atau TEXTBEFORE / TEXTAFTER / MID.',
  IMAGE: 'Gunakan ekspor Word (.docx) atau PDF untuk laporan visual.',
};

// ---------------------------------------------------------------------------
// Custom HyperFormula Plugin: Excel 365 + Database + Engineering Extensions
// ---------------------------------------------------------------------------

function flattenRangeOrScalar(arg: unknown): unknown[] {
  if (arg instanceof SimpleRangeValue) {
    const out: unknown[] = [];
    for (const row of arg.data) {
      for (const cell of row) out.push(cell);
    }
    return out;
  }
  return [arg];
}

function scalarMatches(a: unknown, b: unknown): boolean {
  if (a === b) return true;
  if (typeof a === 'string' && typeof b === 'string') {
    return a.trim().toLowerCase() === b.trim().toLowerCase();
  }
  if (typeof a === 'number' && typeof b === 'number') {
    return Math.abs(a - b) < 1e-9;
  }
  return String(a ?? '').trim().toLowerCase() === String(b ?? '').trim().toLowerCase();
}

function evaluateCriteriaCell(cellVal: unknown, criteria: unknown): boolean {
  if (criteria === null || criteria === undefined || criteria === '') return true;
  const critStr = String(criteria).trim();
  if (!critStr) return true;

  const opMatch = critStr.match(/^(>=|<=|<>|!=|>|<|=)(.*)$/);
  if (opMatch) {
    const op = opMatch[1];
    const rhsRaw = opMatch[2].trim();
    const rhsNum = Number(rhsRaw);
    const lhsNum = typeof cellVal === 'number' ? cellVal : Number(cellVal);
    const bothNumeric = rhsRaw !== '' && !Number.isNaN(rhsNum) && !Number.isNaN(lhsNum);

    if (op === '>') return bothNumeric ? lhsNum > rhsNum : String(cellVal ?? '') > rhsRaw;
    if (op === '>=') return bothNumeric ? lhsNum >= rhsNum : String(cellVal ?? '') >= rhsRaw;
    if (op === '<') return bothNumeric ? lhsNum < rhsNum : String(cellVal ?? '') < rhsRaw;
    if (op === '<=') return bothNumeric ? lhsNum <= rhsNum : String(cellVal ?? '') <= rhsRaw;
    if (op === '<>' || op === '!=') return !scalarMatches(cellVal, bothNumeric ? rhsNum : rhsRaw);
    if (op === '=') return scalarMatches(cellVal, bothNumeric ? rhsNum : rhsRaw);
  }
  return scalarMatches(cellVal, criteria);
}

function filterDatabaseRecords(
  dbRange: SimpleRangeValue,
  fieldArg: unknown,
  criteriaRange: SimpleRangeValue
): { values: unknown[]; error?: CellError } {
  const db = dbRange.data;
  const crit = criteriaRange.data;
  if (db.length < 2 || crit.length < 2) {
    return { values: [], error: new CellError(ErrorType.VALUE, 'Database atau kriteria tidak lengkap') };
  }
  const headers = db[0].map((h) => String(h ?? '').trim().toLowerCase());
  let fieldIdx = -1;
  if (typeof fieldArg === 'number') {
    fieldIdx = Math.floor(fieldArg) - 1;
  } else {
    fieldIdx = headers.indexOf(String(fieldArg ?? '').trim().toLowerCase());
  }
  if (fieldIdx < 0 || fieldIdx >= headers.length) {
    return { values: [], error: new CellError(ErrorType.VALUE, 'Kolom field database tidak ditemukan') };
  }

  const critHeaders = crit[0].map((h) => String(h ?? '').trim().toLowerCase());
  const critRows = crit.slice(1);
  const values: unknown[] = [];

  for (let r = 1; r < db.length; r += 1) {
    const row = db[r];
    // Multiple criteria rows act as OR; columns within a criteria row act as AND
    const matchesAnyCriteriaRow = critRows.some((cRow) =>
      critHeaders.every((ch, ci) => {
        if (!ch) return true;
        const colIdx = headers.indexOf(ch);
        if (colIdx < 0) return false;
        return evaluateCriteriaCell(row[colIdx], cRow[ci]);
      })
    );
    if (matchesAnyCriteriaRow) {
      values.push(row[fieldIdx]);
    }
  }
  return { values };
}

const CONVERT_MASS_TO_G: Record<string, number> = {
  g: 1,
  kg: 1000,
  mg: 0.001,
  lbm: 453.59237,
  lb: 453.59237,
  ozm: 28.349523125,
  oz: 28.349523125,
  ton: 1000000,
};

const CONVERT_LENGTH_TO_M: Record<string, number> = {
  m: 1,
  km: 1000,
  cm: 0.01,
  mm: 0.001,
  in: 0.0254,
  ft: 0.3048,
  yd: 0.9144,
  mi: 1609.344,
};

const CONVERT_TIME_TO_SEC: Record<string, number> = {
  sec: 1,
  s: 1,
  mn: 60,
  min: 60,
  hr: 3600,
  h: 3600,
  day: 86400,
  d: 86400,
  yr: 31557600,
};

const CONVERT_VOL_TO_L: Record<string, number> = {
  l: 1,
  L: 1,
  ml: 0.001,
  gal: 3.785411784,
  qt: 0.946352946,
  pt: 0.473176473,
  cup: 0.2365882365,
};

export const CUSTOM_PLUGIN_FUNCTIONS = [
  'XLOOKUP',
  'XMATCH',
  'TEXTJOIN',
  'CONCAT',
  'TEXTBEFORE',
  'TEXTAFTER',
  'DSUM',
  'DAVERAGE',
  'DCOUNT',
  'DCOUNTA',
  'DMAX',
  'DMIN',
  'CONVERT',
  'UNIQUE',
  'SORT',
  'RANK',
  'PERCENTILE',
  'QUARTILE',
] as const;

class YunaExcelExtensionsPlugin extends FunctionPlugin {
  xlookup(ast: any, state: any) {
    return this.runFunction(ast.args, state, this.metadata('XLOOKUP'), (
      lookupVal: unknown,
      lookupRange: SimpleRangeValue,
      returnRange: SimpleRangeValue,
      ifNotFound?: unknown,
      matchMode?: number
    ) => {
      const keys = flattenRangeOrScalar(lookupRange);
      const returns = flattenRangeOrScalar(returnRange);
      const mode = typeof matchMode === 'number' ? matchMode : 0;

      let matchIdx = -1;
      if (mode === 0) {
        matchIdx = keys.findIndex((k) => scalarMatches(k, lookupVal));
      } else if (mode === -1) {
        // Exact or next smaller
        const target = Number(lookupVal);
        let best = -Infinity;
        keys.forEach((k, idx) => {
          const n = Number(k);
          if (!Number.isNaN(n) && n <= target && n >= best) {
            best = n;
            matchIdx = idx;
          }
        });
      } else if (mode === 1) {
        // Exact or next larger
        const target = Number(lookupVal);
        let best = Infinity;
        keys.forEach((k, idx) => {
          const n = Number(k);
          if (!Number.isNaN(n) && n >= target && n <= best) {
            best = n;
            matchIdx = idx;
          }
        });
      } else if (mode === 2) {
        // Wildcard match (* and ?)
        const pattern = String(lookupVal ?? '')
          .replace(/[.+^${}()|[\]\\]/g, '\\$&')
          .replace(/\*/g, '.*')
          .replace(/\?/g, '.');
        const re = new RegExp(`^${pattern}$`, 'i');
        matchIdx = keys.findIndex((k) => re.test(String(k ?? '')));
      }

      if (matchIdx < 0) {
        if (ifNotFound !== undefined) return ifNotFound as any;
        return new CellError(ErrorType.NA, 'Nilai tidak ditemukan oleh XLOOKUP');
      }
      return (returns[matchIdx] ?? '') as any;
    });
  }

  xmatch(ast: any, state: any) {
    return this.runFunction(ast.args, state, this.metadata('XMATCH'), (
      lookupVal: unknown,
      lookupRange: SimpleRangeValue
    ) => {
      const keys = flattenRangeOrScalar(lookupRange);
      const idx = keys.findIndex((k) => scalarMatches(k, lookupVal));
      if (idx < 0) return new CellError(ErrorType.NA, 'Nilai tidak ditemukan oleh XMATCH');
      return idx + 1;
    });
  }

  textjoin(ast: any, state: any) {
    return this.runFunction(ast.args, state, this.metadata('TEXTJOIN'), (
      delimiter: string,
      ignoreEmpty: boolean,
      ...rest: unknown[]
    ) => {
      const parts: string[] = [];
      for (const item of rest) {
        for (const v of flattenRangeOrScalar(item)) {
          const s = v === null || v === undefined ? '' : String(v);
          if (ignoreEmpty && s.trim() === '') continue;
          parts.push(s);
        }
      }
      return parts.join(delimiter);
    });
  }

  concat(ast: any, state: any) {
    return this.runFunction(ast.args, state, this.metadata('CONCAT'), (...args: unknown[]) => {
      const parts: string[] = [];
      for (const item of args) {
        for (const v of flattenRangeOrScalar(item)) {
          if (v !== null && v !== undefined) parts.push(String(v));
        }
      }
      return parts.join('');
    });
  }

  textbefore(ast: any, state: any) {
    return this.runFunction(ast.args, state, this.metadata('TEXTBEFORE'), (
      text: string,
      delimiter: string
    ) => {
      const idx = text.indexOf(delimiter);
      if (idx < 0) return new CellError(ErrorType.NA, 'Pemisah tidak ditemukan oleh TEXTBEFORE');
      return text.slice(0, idx);
    });
  }

  textafter(ast: any, state: any) {
    return this.runFunction(ast.args, state, this.metadata('TEXTAFTER'), (
      text: string,
      delimiter: string
    ) => {
      const idx = text.indexOf(delimiter);
      if (idx < 0) return new CellError(ErrorType.NA, 'Pemisah tidak ditemukan oleh TEXTAFTER');
      return text.slice(idx + delimiter.length);
    });
  }

  dsum(ast: any, state: any) {
    return this.runFunction(ast.args, state, this.metadata('DSUM'), (
      db: SimpleRangeValue,
      field: unknown,
      criteria: SimpleRangeValue
    ) => {
      const res = filterDatabaseRecords(db, field, criteria);
      if (res.error) return res.error;
      return res.values.reduce<number>(
        (acc, v) => acc + (typeof v === 'number' ? v : 0),
        0
      );
    });
  }

  daverage(ast: any, state: any) {
    return this.runFunction(ast.args, state, this.metadata('DAVERAGE'), (
      db: SimpleRangeValue,
      field: unknown,
      criteria: SimpleRangeValue
    ) => {
      const res = filterDatabaseRecords(db, field, criteria);
      if (res.error) return res.error;
      const nums = res.values.filter((v): v is number => typeof v === 'number');
      if (nums.length === 0) return new CellError(ErrorType.DIV_BY_ZERO);
      return nums.reduce((a, b) => a + b, 0) / nums.length;
    });
  }

  dcount(ast: any, state: any) {
    return this.runFunction(ast.args, state, this.metadata('DCOUNT'), (
      db: SimpleRangeValue,
      field: unknown,
      criteria: SimpleRangeValue
    ) => {
      const res = filterDatabaseRecords(db, field, criteria);
      if (res.error) return res.error;
      return res.values.filter((v) => typeof v === 'number').length;
    });
  }

  dcounta(ast: any, state: any) {
    return this.runFunction(ast.args, state, this.metadata('DCOUNTA'), (
      db: SimpleRangeValue,
      field: unknown,
      criteria: SimpleRangeValue
    ) => {
      const res = filterDatabaseRecords(db, field, criteria);
      if (res.error) return res.error;
      return res.values.filter((v) => v !== null && v !== undefined && String(v).trim() !== '').length;
    });
  }

  dmax(ast: any, state: any) {
    return this.runFunction(ast.args, state, this.metadata('DMAX'), (
      db: SimpleRangeValue,
      field: unknown,
      criteria: SimpleRangeValue
    ) => {
      const res = filterDatabaseRecords(db, field, criteria);
      if (res.error) return res.error;
      const nums = res.values.filter((v): v is number => typeof v === 'number');
      return nums.length > 0 ? Math.max(...nums) : 0;
    });
  }

  dmin(ast: any, state: any) {
    return this.runFunction(ast.args, state, this.metadata('DMIN'), (
      db: SimpleRangeValue,
      field: unknown,
      criteria: SimpleRangeValue
    ) => {
      const res = filterDatabaseRecords(db, field, criteria);
      if (res.error) return res.error;
      const nums = res.values.filter((v): v is number => typeof v === 'number');
      return nums.length > 0 ? Math.min(...nums) : 0;
    });
  }

  convert(ast: any, state: any) {
    return this.runFunction(ast.args, state, this.metadata('CONVERT'), (
      value: number,
      fromUnit: string,
      toUnit: string
    ) => {
      const f = fromUnit.trim();
      const t = toUnit.trim();
      if (f === t) return value;

      // Temperature
      const temps = new Set(['C', 'F', 'K']);
      if (temps.has(f) && temps.has(t)) {
        const celsius = f === 'C' ? value : f === 'F' ? ((value - 32) * 5) / 9 : value - 273.15;
        if (t === 'C') return celsius;
        if (t === 'F') return (celsius * 9) / 5 + 32;
        return celsius + 273.15;
      }
      if (f in CONVERT_MASS_TO_G && t in CONVERT_MASS_TO_G) {
        return (value * CONVERT_MASS_TO_G[f]) / CONVERT_MASS_TO_G[t];
      }
      if (f in CONVERT_LENGTH_TO_M && t in CONVERT_LENGTH_TO_M) {
        return (value * CONVERT_LENGTH_TO_M[f]) / CONVERT_LENGTH_TO_M[t];
      }
      if (f in CONVERT_TIME_TO_SEC && t in CONVERT_TIME_TO_SEC) {
        return (value * CONVERT_TIME_TO_SEC[f]) / CONVERT_TIME_TO_SEC[t];
      }
      if (f in CONVERT_VOL_TO_L && t in CONVERT_VOL_TO_L) {
        return (value * CONVERT_VOL_TO_L[f]) / CONVERT_VOL_TO_L[t];
      }
      return new CellError(ErrorType.NA, `Satuan CONVERT tidak kompatibel: ${f} → ${t}`);
    });
  }

  unique(ast: any, state: any) {
    return this.runFunction(ast.args, state, this.metadata('UNIQUE'), (range: SimpleRangeValue) => {
      const seen = new Set<string>();
      const outRows: any[][] = [];
      for (const row of range.data) {
        const sig = row.map((v) => String(v ?? '').trim().toLowerCase()).join('␟');
        if (!seen.has(sig)) {
          seen.add(sig);
          outRows.push([...row]);
        }
      }
      if (outRows.length === 0) return new CellError(ErrorType.NA);
      return SimpleRangeValue.onlyValues(outRows);
    });
  }

  sort(ast: any, state: any) {
    return this.runFunction(ast.args, state, this.metadata('SORT'), (
      range: SimpleRangeValue,
      sortIndex?: number,
      sortOrder?: number
    ) => {
      const idx = Math.max(0, (typeof sortIndex === 'number' ? Math.floor(sortIndex) : 1) - 1);
      const dir = sortOrder === -1 ? -1 : 1;
      const cloned = range.data.map((r) => [...r]);
      cloned.sort((a, b) => {
        const av = a[idx];
        const bv = b[idx];
        if (typeof av === 'number' && typeof bv === 'number') return (av - bv) * dir;
        return String(av ?? '').localeCompare(String(bv ?? ''), 'id', { numeric: true }) * dir;
      });
      return SimpleRangeValue.onlyValues(cloned);
    });
  }

  rank(ast: any, state: any) {
    return this.runFunction(ast.args, state, this.metadata('RANK'), (
      val: number,
      range: SimpleRangeValue,
      order?: number
    ) => {
      const nums = flattenRangeOrScalar(range).filter((v): v is number => typeof v === 'number');
      if (nums.length === 0) return new CellError(ErrorType.NA);
      const asc = typeof order === 'number' && order !== 0;
      const sorted = [...nums].sort((a, b) => (asc ? a - b : b - a));
      const idx = sorted.findIndex((n) => Math.abs(n - val) < 1e-9);
      return idx < 0 ? new CellError(ErrorType.NA) : idx + 1;
    });
  }

  percentile(ast: any, state: any) {
    return this.runFunction(ast.args, state, this.metadata('PERCENTILE'), (
      range: SimpleRangeValue,
      k: number
    ) => {
      if (k < 0 || k > 1) return new CellError(ErrorType.NUM);
      const nums = flattenRangeOrScalar(range)
        .filter((v): v is number => typeof v === 'number')
        .sort((a, b) => a - b);
      if (nums.length === 0) return new CellError(ErrorType.NUM);
      const pos = (nums.length - 1) * k;
      const base = Math.floor(pos);
      const rest = pos - base;
      if (base + 1 < nums.length) {
        return nums[base] + rest * (nums[base + 1] - nums[base]);
      }
      return nums[base];
    });
  }

  quartile(ast: any, state: any) {
    return this.runFunction(ast.args, state, this.metadata('QUARTILE'), (
      range: SimpleRangeValue,
      quart: number
    ) => {
      const q = Math.trunc(quart);
      if (q < 0 || q > 4) return new CellError(ErrorType.NUM);
      const nums = flattenRangeOrScalar(range)
        .filter((v): v is number => typeof v === 'number')
        .sort((a, b) => a - b);
      if (nums.length === 0) return new CellError(ErrorType.NUM);
      const pos = (nums.length - 1) * (q / 4);
      const base = Math.floor(pos);
      const rest = pos - base;
      if (base + 1 < nums.length) {
        return nums[base] + rest * (nums[base + 1] - nums[base]);
      }
      return nums[base];
    });
  }

  static implementedFunctions: Record<string, any> = {
    XLOOKUP: {
      method: 'xlookup',
      parameters: [
        { argumentType: FunctionArgumentType.ANY },
        { argumentType: FunctionArgumentType.RANGE },
        { argumentType: FunctionArgumentType.RANGE },
        { argumentType: FunctionArgumentType.ANY, optionalArg: true },
        { argumentType: FunctionArgumentType.NUMBER, optionalArg: true },
      ],
    },
    XMATCH: {
      method: 'xmatch',
      parameters: [
        { argumentType: FunctionArgumentType.ANY },
        { argumentType: FunctionArgumentType.RANGE },
      ],
    },
    TEXTJOIN: {
      method: 'textjoin',
      parameters: [
        { argumentType: FunctionArgumentType.STRING },
        { argumentType: FunctionArgumentType.BOOLEAN },
        { argumentType: FunctionArgumentType.ANY },
      ],
      repeatLastArgs: 1,
    },
    CONCAT: {
      method: 'concat',
      parameters: [{ argumentType: FunctionArgumentType.ANY }],
      repeatLastArgs: 1,
    },
    TEXTBEFORE: {
      method: 'textbefore',
      parameters: [
        { argumentType: FunctionArgumentType.STRING },
        { argumentType: FunctionArgumentType.STRING },
      ],
    },
    TEXTAFTER: {
      method: 'textafter',
      parameters: [
        { argumentType: FunctionArgumentType.STRING },
        { argumentType: FunctionArgumentType.STRING },
      ],
    },
    DSUM: {
      method: 'dsum',
      parameters: [
        { argumentType: FunctionArgumentType.RANGE },
        { argumentType: FunctionArgumentType.ANY },
        { argumentType: FunctionArgumentType.RANGE },
      ],
    },
    DAVERAGE: {
      method: 'daverage',
      parameters: [
        { argumentType: FunctionArgumentType.RANGE },
        { argumentType: FunctionArgumentType.ANY },
        { argumentType: FunctionArgumentType.RANGE },
      ],
    },
    DCOUNT: {
      method: 'dcount',
      parameters: [
        { argumentType: FunctionArgumentType.RANGE },
        { argumentType: FunctionArgumentType.ANY },
        { argumentType: FunctionArgumentType.RANGE },
      ],
    },
    DCOUNTA: {
      method: 'dcounta',
      parameters: [
        { argumentType: FunctionArgumentType.RANGE },
        { argumentType: FunctionArgumentType.ANY },
        { argumentType: FunctionArgumentType.RANGE },
      ],
    },
    DMAX: {
      method: 'dmax',
      parameters: [
        { argumentType: FunctionArgumentType.RANGE },
        { argumentType: FunctionArgumentType.ANY },
        { argumentType: FunctionArgumentType.RANGE },
      ],
    },
    DMIN: {
      method: 'dmin',
      parameters: [
        { argumentType: FunctionArgumentType.RANGE },
        { argumentType: FunctionArgumentType.ANY },
        { argumentType: FunctionArgumentType.RANGE },
      ],
    },
    CONVERT: {
      method: 'convert',
      parameters: [
        { argumentType: FunctionArgumentType.NUMBER },
        { argumentType: FunctionArgumentType.STRING },
        { argumentType: FunctionArgumentType.STRING },
      ],
    },
    UNIQUE: {
      method: 'unique',
      parameters: [{ argumentType: FunctionArgumentType.RANGE }],
      isArrayFunction: true,
    },
    SORT: {
      method: 'sort',
      parameters: [
        { argumentType: FunctionArgumentType.RANGE },
        { argumentType: FunctionArgumentType.NUMBER, optionalArg: true },
        { argumentType: FunctionArgumentType.NUMBER, optionalArg: true },
      ],
      isArrayFunction: true,
    },
    RANK: {
      method: 'rank',
      parameters: [
        { argumentType: FunctionArgumentType.NUMBER },
        { argumentType: FunctionArgumentType.RANGE },
        { argumentType: FunctionArgumentType.NUMBER, optionalArg: true },
      ],
    },
    PERCENTILE: {
      method: 'percentile',
      parameters: [
        { argumentType: FunctionArgumentType.RANGE },
        { argumentType: FunctionArgumentType.NUMBER },
      ],
    },
    QUARTILE: {
      method: 'quartile',
      parameters: [
        { argumentType: FunctionArgumentType.RANGE },
        { argumentType: FunctionArgumentType.NUMBER },
      ],
    },
  };
}

let extensionsRegistered = false;

export function ensureFormulaExtensionsRegistered(): void {
  if (extensionsRegistered) return;
  const translations: Record<string, string> = {};
  for (const fn of CUSTOM_PLUGIN_FUNCTIONS) {
    translations[fn] = fn;
  }
  try {
    HyperFormula.registerFunctionPlugin(
      YunaExcelExtensionsPlugin as unknown as FunctionPluginDefinition,
      { enGB: translations, enUS: translations }
    );
  } catch {
    // Already registered in current JS realm
  }
  extensionsRegistered = true;
}

const HF_CONFIG = {
  licenseKey: 'gpl-v3' as const,
  useArrayArithmetic: true,
  dateFormats: ['YYYY-MM-DD', 'DD/MM/YYYY', 'DD.MM.YY', 'DD/MM/YY', 'MM/DD/YYYY'],
  timeFormats: ['hh:mm:ss.sss', 'hh:mm:ss', 'hh:mm'],
  smartRounding: true,
};

export function getRegisteredExcelFunctionSet(): Set<string> {
  ensureFormulaExtensionsRegistered();
  return new Set(HyperFormula.getRegisteredFunctionNames('enGB').map((f) => f.toUpperCase()));
}

export function detectUnsupportedFunctionsInFormula(
  formula: string
): Array<{ name: string; alternative: string }> {
  const registered = getRegisteredExcelFunctionSet();
  const used = extractFormulaFunctions(formula);
  return used
    .filter((fn) => !registered.has(fn))
    .map((fn) => ({
      name: fn,
      alternative:
        UNSUPPORTED_FUNCTION_ALTERNATIVES[fn] ??
        `Fungsi ${fn} belum didukung oleh mesin perhitungan lokal; gunakan rumus Excel standar atau proses pengolahan data alternatif.`,
    }));
}

function formatHfScalar(val: unknown): { value: CellScalar; error?: string } {
  if (val instanceof DetailedCellError) {
    return { value: val.value, error: `${val.value}: ${val.message || val.type}` };
  }
  if (val === null || val === undefined) return { value: '' };
  if (typeof val === 'boolean') return { value: val ? 'TRUE' : 'FALSE' };
  if (typeof val === 'number') {
    if (!Number.isFinite(val)) return { value: '#NUM!', error: '#NUM!: Hasil tidak terhingga' };
    return { value: Math.round(val * 10000) / 10000 };
  }
  return { value: String(val) };
}

function datasetToSheetMatrix(ds: AiDataset): Array<Array<string | number | boolean | null>> {
  const header: Array<string | number | boolean | null> = [...ds.columns];
  const formulas = ds.cellFormulas ?? {};
  const body = ds.rows.map((row, rIdx) =>
    ds.columns.map((col) => {
      const fKey = `${rIdx}:${col}`;
      const rawFormula = formulas[fKey];
      if (rawFormula && rawFormula.startsWith('=')) {
        return normalizeFormulaForHyperFormula(rawFormula);
      }
      const val = row[col];
      if (val === undefined || val === null) return '';
      if (typeof val === 'string' && val.startsWith('=')) {
        return normalizeFormulaForHyperFormula(val);
      }
      return val;
    })
  );
  return [header, ...body];
}

/**
 * Evaluates all Excel formulas across a dataset (including extraSheets and namedRanges) via HyperFormula,
 * updates computed cell values, and builds a full FormulaAuditReport with dependency precedents & error checks.
 */
export function evaluateDatasetFormulas(
  dataset: AiDataset,
  contextSheets?: Record<string, AiDataset>
): AiDataset {
  ensureFormulaExtensionsRegistered();

  const primarySheetName = sanitizeExcelSheetName(dataset.name, 'Data Utama');
  const sheetsMap: Record<string, Array<Array<string | number | boolean | null>>> = {
    [primarySheetName]: datasetToSheetMatrix(dataset),
  };

  // Register extra sheets & external reference sheets
  const usedSheetNames = new Set([primarySheetName]);
  const registerExtra = (ds: AiDataset, fallback: string) => {
    let name = sanitizeExcelSheetName(ds.name, fallback);
    let suffix = 2;
    while (usedSheetNames.has(name)) {
      name = sanitizeExcelSheetName(`${ds.name}_${suffix}`, `${fallback}_${suffix}`);
      suffix += 1;
    }
    usedSheetNames.add(name);
    sheetsMap[name] = datasetToSheetMatrix(ds);
  };

  for (const extra of dataset.extraSheets ?? []) {
    registerExtra(extra, 'SheetTambahan');
  }
  if (contextSheets) {
    for (const [k, ds] of Object.entries(contextSheets)) {
      if (!usedSheetNames.has(sanitizeExcelSheetName(k, k))) {
        sheetsMap[sanitizeExcelSheetName(k, k)] = datasetToSheetMatrix(ds);
        usedSheetNames.add(sanitizeExcelSheetName(k, k));
      }
    }
  }

  const hf = HyperFormula.buildFromSheets(sheetsMap, HF_CONFIG);

  // Register Named Ranges in HyperFormula (Excel defined names use absolute references $A$1:$B$10)
  for (const nr of dataset.namedRanges ?? []) {
    try {
      const targetSheet = sanitizeExcelSheetName(nr.sheetName || primarySheetName, primarySheetName);
      const absRef = nr.ref.replace(/(\$?)([A-Z]{1,3})(\$?)(\d+)/gi, (_m, _d1, c, _d2, r) => `$${c.toUpperCase()}$${r}`);
      const safeRef = absRef.includes('!') ? absRef : `'${targetSheet}'!${absRef}`;
      hf.addNamedExpression(nr.name, `=${safeRef}`);
    } catch {
      // Skip invalid duplicate named range gracefully
    }
  }

  const sheetId = hf.getSheetId(primarySheetName) ?? 0;
  const formulas = { ...(dataset.cellFormulas ?? {}) };
  const entries: FormulaCellEntry[] = [];
  const unsupportedFunctions: Array<{ name: string; cell: string; alternative: string }> = [];

  const updatedRows = dataset.rows.map((row, rIdx) => {
    const nextRow: Record<string, CellScalar> = { ...row };
    dataset.columns.forEach((col, cIdx) => {
      const fKey = `${rIdx}:${col}`;
      const rawCell = row[col];
      const formulaStr =
        formulas[fKey] ??
        (typeof rawCell === 'string' && rawCell.trim().startsWith('=') ? rawCell.trim() : undefined);

      if (!formulaStr) return;

      formulas[fKey] = formulaStr;
      const addr = `${colIndexToLetter(cIdx)}${rIdx + 2}`;
      const unsupported = detectUnsupportedFunctionsInFormula(formulaStr);
      for (const u of unsupported) {
        unsupportedFunctions.push({ name: u.name, cell: addr, alternative: u.alternative });
      }

      const rawVal = hf.getCellValue({ sheet: sheetId, row: rIdx + 1, col: cIdx });
      const formatted = formatHfScalar(rawVal);
      nextRow[col] = formatted.value;

      // Inspect formula dependencies (precedents)
      let precedents: string[] = [];
      try {
        const rawPrec = hf.getCellPrecedents({ sheet: sheetId, row: rIdx + 1, col: cIdx });
        precedents = rawPrec.slice(0, 8).map((p: any) => {
          if (p.start && p.end) {
            return `${colIndexToLetter(p.start.col)}${p.start.row + 1}:${colIndexToLetter(p.end.col)}${p.end.row + 1}`;
          }
          if (typeof p.col === 'number' && typeof p.row === 'number') {
            return `${colIndexToLetter(p.col)}${p.row + 1}`;
          }
          return '';
        }).filter(Boolean);
      } catch {
        precedents = [];
      }

      entries.push({
        sheetName: primarySheetName,
        address: addr,
        rowIndex: rIdx,
        colName: col,
        formula: formulaStr,
        value: formatted.value,
        error: formatted.error,
        precedents,
      });
    });
    return nextRow;
  });

  hf.destroy();

  const errorCount = entries.filter((e) => Boolean(e.error)).length;
  const validFormulas = entries.length - errorCount;
  const summary =
    entries.length === 0
      ? 'Tidak ada rumus aktif pada sheet ini.'
      : errorCount === 0
        ? `Seluruh ${entries.length} rumus Excel terhitung valid oleh HyperFormula tanpa error.`
        : `Ditemukan ${errorCount} rumus error dari ${entries.length} rumus aktif${
            unsupportedFunctions.length > 0
              ? ` (${unsupportedFunctions.length} fungsi belum didukung)`
              : ''
          }.`;

  const formulaAudit: FormulaAuditReport = {
    totalFormulas: entries.length,
    validFormulas,
    errorCount,
    repairedCount: 0,
    unsupportedFunctions,
    entries,
    summary,
  };

  return {
    ...dataset,
    rows: updatedRows,
    cellFormulas: Object.keys(formulas).length > 0 ? formulas : undefined,
    formulaAudit,
  };
}

/**
 * Live recalculation when a user edits a cell value or types a formula (e.g. "=B2*C2") in the Result Viewer.
 */
export function recalculateDatasetAfterEdit(
  dataset: AiDataset,
  rowIndex: number,
  colName: string,
  rawInput: string
): AiDataset {
  const trimmed = rawInput.trim();
  const nextFormulas = { ...(dataset.cellFormulas ?? {}) };
  const fKey = `${rowIndex}:${colName}`;

  const nextRows = dataset.rows.map((r, idx) => {
    if (idx !== rowIndex) return r;
    const updated = { ...r };
    if (trimmed.startsWith('=')) {
      nextFormulas[fKey] = trimmed;
      updated[colName] = trimmed;
    } else {
      delete nextFormulas[fKey];
      const asNum = Number(trimmed.replace(/,/g, ''));
      updated[colName] = trimmed !== '' && !Number.isNaN(asNum) && !/^0\d{2,}/.test(trimmed) ? asNum : trimmed;
    }
    return updated;
  });

  const evaluated = evaluateDatasetFormulas({
    ...dataset,
    rows: nextRows,
    cellFormulas: Object.keys(nextFormulas).length > 0 ? nextFormulas : undefined,
  });

  if (
    evaluated.chart &&
    evaluated.columns.includes(evaluated.chart.labelColumn) &&
    evaluated.columns.includes(evaluated.chart.valueColumn)
  ) {
    const firstCol = evaluated.columns[0];
    const { labelColumn, valueColumn, type } = evaluated.chart;
    const grouped = new Map<string, number>();

    for (const row of evaluated.rows) {
      const firstVal = String(row[firstCol] ?? '').trim().toUpperCase();
      if (evaluated.hasTotalRow && (firstVal === 'TOTAL' || firstVal === 'GRAND TOTAL')) {
        continue;
      }
      const key = String(row[labelColumn] ?? '(Kosong)').trim() || '(Kosong)';
      const rawVal = row[valueColumn];
      const numVal =
        typeof rawVal === 'number'
          ? rawVal
          : Number(String(rawVal ?? '').replace(/[^0-9.-]/g, ''));
      const safeNum = Number.isFinite(numVal) ? numVal : 0;
      grouped.set(key, (grouped.get(key) ?? 0) + safeNum);
    }

    const refreshedEntries = Array.from(grouped.entries()).map(([label, value]) => ({
      label,
      value: Math.round(value * 100) / 100,
    }));
    if (type !== 'line') {
      refreshedEntries.sort((a, b) => b.value - a.value);
    }

    return {
      ...evaluated,
      chart: {
        ...evaluated.chart,
        data: refreshedEntries.slice(0, 12),
      },
    };
  }

  return evaluated;
}

/**
 * Expands a row-level Excel formula template across all data rows and calculates via HyperFormula.
 * Supports:
 *  - Column-name placeholders like `=[Qty] * [Harga]` or `=NETWORKDAYS([Tgl Mulai], [Tgl Selesai])`
 *  - Row-index placeholders like `=B{row}*C{row}`
 *  - Standard Row-2 Excel formulas like `=B2*C2` (auto-filled down to B3*C3, B4*C4, ...)
 */
export function applyFormulaColumn(
  dataset: AiDataset,
  outputColumn: string,
  formulaTemplate: string
): {
  dataset: AiDataset;
  detail: string;
} {
  const cleanCol = outputColumn.trim() || 'Hasil Rumus';
  const hasCol = dataset.columns.includes(cleanCol);
  const columns = hasCol ? [...dataset.columns] : [...dataset.columns, cleanCol];
  const cellFormulas = { ...(dataset.cellFormulas ?? {}) };

  // Build column name lookup for `[Column Name]` placeholder syntax
  const colLetterByNorm = new Map<string, string>();
  columns.forEach((col, idx) => {
    colLetterByNorm.set(col.toLowerCase().replace(/[^a-z0-9]+/g, ''), colIndexToLetter(idx));
  });

  const normalizedTemplate = formulaTemplate.trim().startsWith('=')
    ? formulaTemplate.trim()
    : `=${formulaTemplate.trim()}`;

  const firstCol = columns[0];
  let filledCount = 0;

  const rows = dataset.rows.map((row, idx) => {
    const firstVal = String(row[firstCol] ?? '').trim().toUpperCase();
    const isTotal = dataset.hasTotalRow && (firstVal === 'TOTAL' || firstVal === 'GRAND TOTAL');
    const excelRowNum = idx + 2;

    if (isTotal) {
      const colIdx = columns.indexOf(cleanCol);
      const letter = colIndexToLetter(colIdx);
      cellFormulas[`${idx}:${cleanCol}`] = `=SUM(${letter}2:${letter}${excelRowNum - 1})`;
      return { ...row, [cleanCol]: 0 };
    }

    let rowFormula = normalizedTemplate;
    // 1. Replace [Column Name] placeholders with Excel cell references (e.g., [Qty] -> C2)
    rowFormula = rowFormula.replace(/\[([^\]]+)\]/g, (_m, colRef: string) => {
      const norm = colRef.toLowerCase().replace(/[^a-z0-9]+/g, '');
      const letter =
        colLetterByNorm.get(norm) ??
        Array.from(colLetterByNorm.entries()).find(([k]) => k.includes(norm) || norm.includes(k))?.[1];
      return letter ? `${letter}${excelRowNum}` : colRef;
    });

    // 2. Replace explicit {row} placeholder
    if (rowFormula.includes('{row}')) {
      rowFormula = rowFormula.replace(/\{row\}/g, String(excelRowNum));
    } else if (idx > 0 && !/\[/.test(normalizedTemplate)) {
      // 3. Classic Excel fill-down: shift unanchored row "2" references (e.g. B2 -> B3, B4...) while keeping $B$2 anchored
      rowFormula = rowFormula.replace(/(\$?[A-Z]{1,3})(2)\b(?!:)/gi, (full, colPart: string) => {
        if (full.includes('$2')) return full;
        return `${colPart}${excelRowNum}`;
      });
    }

    cellFormulas[`${idx}:${cleanCol}`] = rowFormula;
    filledCount += 1;
    return { ...row, [cleanCol]: '' };
  });

  const evaluated = evaluateDatasetFormulas({
    ...dataset,
    columns,
    rows,
    cellFormulas,
  });

  const sampleFormula = cellFormulas[`0:${cleanCol}`] ?? normalizedTemplate;
  const audit = evaluated.formulaAudit;
  const unsupportedNote =
    audit && audit.unsupportedFunctions.length > 0
      ? ` Peringatan: fungsi ${audit.unsupportedFunctions.map((u) => u.name).join(', ')} belum didukung (${audit.unsupportedFunctions[0].alternative}).`
      : '';

  return {
    dataset: evaluated,
    detail: `Menerapkan rumus "${sampleFormula}" pada kolom "${cleanCol}" (${filledCount} baris terhitung via HyperFormula).${unsupportedNote}`,
  };
}

/**
 * Audits all formulas in the dataset and optionally repairs recoverable errors (#DIV/0!, #N/A, #VALUE!)
 * via IFERROR while transparently reporting unsupported functions without faking results.
 */
export function auditAndRepairDatasetFormulas(
  dataset: AiDataset,
  autoRepair = true
): {
  dataset: AiDataset;
  repairedCount: number;
  detail: string;
} {
  const evaluated = evaluateDatasetFormulas(dataset);
  const audit = evaluated.formulaAudit;
  if (!audit || audit.totalFormulas === 0) {
    return {
      dataset: evaluated,
      repairedCount: 0,
      detail: 'Audit rumus selesai: tidak ditemukan rumus Excel pada tabel aktif.',
    };
  }

  if (!autoRepair || audit.errorCount === 0) {
    return {
      dataset: evaluated,
      repairedCount: 0,
      detail: audit.summary,
    };
  }

  const nextFormulas = { ...(evaluated.cellFormulas ?? {}) };
  let repairedCount = 0;

  for (const entry of audit.entries) {
    if (!entry.error) continue;
    // Never fake/hide unsupported function errors (#NAME? caused by unsupported function)
    const unsupported = detectUnsupportedFunctionsInFormula(entry.formula);
    if (unsupported.length > 0) continue;

    if (/^#(DIV\/0!|N\/A|VALUE!|NUM!)/i.test(entry.error)) {
      const inner = entry.formula.replace(/^=/, '');
      if (!/^IFERROR\s*\(/i.test(inner)) {
        const fallbackVal = /^#N\/A/i.test(entry.error) ? '"Tidak Ditemukan"' : '0';
        nextFormulas[`${entry.rowIndex}:${entry.colName}`] = `=IFERROR(${inner},${fallbackVal})`;
        repairedCount += 1;
      }
    }
  }

  const reEvaluated = evaluateDatasetFormulas({
    ...evaluated,
    cellFormulas: nextFormulas,
  });

  if (reEvaluated.formulaAudit) {
    reEvaluated.formulaAudit = {
      ...reEvaluated.formulaAudit,
      repairedCount,
      summary:
        repairedCount > 0
          ? `Audit & perbaikan selesai: ${repairedCount} rumus error berhasil diperbaiki dengan IFERROR; ${reEvaluated.formulaAudit.validFormulas}/${reEvaluated.formulaAudit.totalFormulas} rumus valid.`
          : reEvaluated.formulaAudit.summary,
    };
  }

  return {
    dataset: reEvaluated,
    repairedCount,
    detail:
      repairedCount > 0
        ? `Audit rumus: memperbaiki ${repairedCount} sel error (IFERROR) dan menghitung ulang ${reEvaluated.formulaAudit?.totalFormulas ?? 0} rumus.`
        : reEvaluated.formulaAudit?.summary ?? 'Audit rumus selesai.',
  };
}

// ---------------------------------------------------------------------------
// Comprehensive 13-Category Live Compatibility Benchmark Suite
// ---------------------------------------------------------------------------

interface BenchCase {
  category: string;
  functionName: string;
  status: 'supported' | 'custom_plugin' | 'unsupported';
  formula: string;
  expectedSummary: string;
  check: (val: unknown) => boolean;
  limitations: string;
  alternative: string;
}

/**
 * Executes live formula tests across all 13 Excel function categories inside HyperFormula
 * and produces a truthful compatibility report (including honestly reporting unsupported functions).
 */
export function runFormulaCompatibilitySuite(): FormulaCompatibilityReport {
  ensureFormulaExtensionsRegistered();
  const registered = getRegisteredExcelFunctionSet();

  const sheetData: Array<Array<string | number | boolean | null>> = [
    ['Kode', 'Kategori', 'Qty', 'Harga', 'TglMulai', 'TglSelesai'],
    ['SKU-01', 'Minuman', 10, 50000, '2026-01-01', '2026-01-10'],
    ['SKU-02', 'Makanan', 25, 20000, '2026-01-05', '2026-01-15'],
    ['SKU-01', 'Minuman', 15, 50000, '2026-01-12', '2026-01-20'],
    ['SKU-03', 'Aksesoris', 40, 35000, '2026-02-01', '2026-02-10'],
  ];

  const criteriaSheet: Array<Array<string | number | boolean | null>> = [
    ['Kategori'],
    ['Minuman'],
  ];

  const cases: BenchCase[] = [
    // 1. Mathematical & Trigonometric
    {
      category: 'Mathematical & Trigonometric',
      functionName: 'SUM / SUMIFS / SUMPRODUCT',
      status: 'supported',
      formula: '=SUMPRODUCT(C2:C5,D2:D5)',
      expectedSummary: '3.150.000',
      check: (v) => typeof v === 'number' && Math.abs(v - 3150000) < 0.01,
      limitations: 'Mendukung referensi range multi-dimensi standar.',
      alternative: '-',
    },
    {
      category: 'Mathematical & Trigonometric',
      functionName: 'ROUND / POWER / SQRT / MOD',
      status: 'supported',
      formula: '=ROUND(SQRT(144)+POWER(2,3)+MOD(17,5),2)',
      expectedSummary: '22',
      check: (v) => typeof v === 'number' && Math.abs(v - 22) < 0.01,
      limitations: 'Presisi IEEE-754 standar.',
      alternative: '-',
    },
    // 2. Logical
    {
      category: 'Logical',
      functionName: 'IF / IFS / AND / OR / IFERROR',
      status: 'supported',
      formula: '=IFERROR(IFS(C5>30,"Tinggi",C5>10,"Sedang",TRUE(),"Rendah"),"Error")',
      expectedSummary: 'Tinggi',
      check: (v) => v === 'Tinggi',
      limitations: 'Boolean literal dinormalisasi otomatis untuk ekspor Excel.',
      alternative: '-',
    },
    {
      category: 'Logical',
      functionName: 'SWITCH',
      status: 'supported',
      formula: '=SWITCH(B2,"Minuman","Beverage","Makanan","Food","Lainnya")',
      expectedSummary: 'Beverage',
      check: (v) => v === 'Beverage',
      limitations: 'Pencocokan tepat (exact match).',
      alternative: '-',
    },
    // 3. Lookup & Reference
    {
      category: 'Lookup & Reference',
      functionName: 'VLOOKUP / INDEX / MATCH',
      status: 'supported',
      formula: '=INDEX(D2:D5,MATCH("SKU-03",A2:A5,0))',
      expectedSummary: '35.000',
      check: (v) => typeof v === 'number' && Math.abs(v - 35000) < 0.01,
      limitations: 'VLOOKUP memerlukan kolom kunci di sisi paling kiri; INDEX/MATCH fleksibel.',
      alternative: '-',
    },
    {
      category: 'Lookup & Reference',
      functionName: 'XLOOKUP / XMATCH',
      status: 'custom_plugin',
      formula: '=XLOOKUP("SKU-02",A2:A5,D2:D5,"Tidak Ada")',
      expectedSummary: '20.000',
      check: (v) => typeof v === 'number' && Math.abs(v - 20000) < 0.01,
      limitations: 'Mendukung matchMode exact/wildcard/next-smaller/next-larger; searchMode biner standar.',
      alternative: 'INDEX + MATCH untuk Excel versi lama (pra-2021).',
    },
    // 4. Text
    {
      category: 'Text',
      functionName: 'LEFT / MID / RIGHT / TRIM / UPPER',
      status: 'supported',
      formula: '=UPPER(LEFT(B2,3))&"-"&RIGHT(A2,2)',
      expectedSummary: 'MIN-01',
      check: (v) => v === 'MIN-01',
      limitations: 'Mendukung manipulasi teks Unicode dasar.',
      alternative: '-',
    },
    {
      category: 'Text',
      functionName: 'TEXTJOIN / CONCAT / TEXTBEFORE / TEXTAFTER',
      status: 'custom_plugin',
      formula: '=TEXTJOIN(", ",TRUE(),A2:A3)',
      expectedSummary: 'SKU-01, SKU-02',
      check: (v) => v === 'SKU-01, SKU-02',
      limitations: 'Dijalankan via plugin ekstensi Excel 365 lokal.',
      alternative: 'CONCATENATE atau operator & untuk Excel versi lama.',
    },
    // 5. Date & Time
    {
      category: 'Date & Time',
      functionName: 'NETWORKDAYS / WORKDAY / DATEDIF / EOMONTH',
      status: 'supported',
      formula: '=NETWORKDAYS(E2,F2)',
      expectedSummary: '7 hari kerja',
      check: (v) => typeof v === 'number' && v === 7,
      limitations: 'Mendukung format YYYY-MM-DD, DD/MM/YYYY, dan DD.MM.YY.',
      alternative: '-',
    },
    // 6. Statistical
    {
      category: 'Statistical',
      functionName: 'AVERAGEIF / MAXIFS / MINIFS / MEDIAN / STDEV.S',
      status: 'supported',
      formula: '=AVERAGEIF(B2:B5,"Minuman",C2:C5)',
      expectedSummary: '12,5',
      check: (v) => typeof v === 'number' && Math.abs(v - 12.5) < 0.01,
      limitations: 'Mendukung fungsi statistik deskriptif & bersyarat lengkap.',
      alternative: '-',
    },
    // 7. Financial
    {
      category: 'Financial',
      functionName: 'PMT / NPV / FV / PV / RATE',
      status: 'supported',
      formula: '=ROUND(PMT(0.06/12,12,-12000000),0)',
      expectedSummary: '1.032.797',
      check: (v) => typeof v === 'number' && Math.abs(v - 1032797) <= 2,
      limitations: 'Sesuai standar fungsi keuangan Microsoft Excel (PMT/NPV/FV/PV/RATE native; IRR/XIRR belum didukung).',
      alternative: '-',
    },
    // 8. Database
    {
      category: 'Database',
      functionName: 'DSUM / DAVERAGE / DCOUNT / DMAX / DMIN',
      status: 'custom_plugin',
      formula: '=DSUM(Data!A1:D5,"Qty",Criteria!A1:A2)',
      expectedSummary: '25',
      check: (v) => typeof v === 'number' && Math.abs(v - 25) < 0.01,
      limitations: 'Mendukung kriteria AND per kolom & OR per baris via plugin Database.',
      alternative: 'SUMIFS / AVERAGEIFS / COUNTIFS.',
    },
    // 9. Information
    {
      category: 'Information',
      functionName: 'ISBLANK / ISNUMBER / ISTEXT / ISERROR / ISFORMULA',
      status: 'supported',
      formula: '=AND(ISNUMBER(C2),ISTEXT(A2),NOT(ISBLANK(B2)))',
      expectedSummary: 'TRUE',
      check: (v) => v === true,
      limitations: 'Mendukung pemeriksaan tipe & status error sel.',
      alternative: '-',
    },
    // 10. Engineering
    {
      category: 'Engineering',
      functionName: 'BIN2DEC / HEX2DEC / COMPLEX / IMABS',
      status: 'supported',
      formula: '=BIN2DEC(1010)+HEX2DEC("1F")',
      expectedSummary: '41',
      check: (v) => typeof v === 'number' && v === 41,
      limitations: 'Mendukung konversi basis bilangan & bilangan kompleks.',
      alternative: '-',
    },
    {
      category: 'Engineering',
      functionName: 'CONVERT',
      status: 'custom_plugin',
      formula: '=CONVERT(2.5,"kg","g")',
      expectedSummary: '2.500',
      check: (v) => typeof v === 'number' && Math.abs(v - 2500) < 0.01,
      limitations: 'Mendukung satuan massa, panjang, suhu (C/F/K), waktu, dan volume.',
      alternative: 'Faktor pengali manual untuk satuan khusus lainnya.',
    },
    // 11. Dynamic Array
    {
      category: 'Dynamic Array',
      functionName: 'FILTER / UNIQUE / SORT / TRANSPOSE / MMULT',
      status: 'custom_plugin',
      formula: '=COUNTA(UNIQUE(A2:A5))',
      expectedSummary: '3 kode unik',
      check: (v) => typeof v === 'number' && v === 3,
      limitations: 'FILTER/TRANSPOSE/MMULT native; UNIQUE & SORT berjalan via plugin array.',
      alternative: 'Gunakan perintah "Hapus duplikat" atau "Urutkan" untuk hasil tabel statis.',
    },
    // 12. Compatibility
    {
      category: 'Compatibility',
      functionName: 'STDEV / VAR / RANK / PERCENTILE / QUARTILE',
      status: 'custom_plugin',
      formula: '=RANK(C5,C2:C5,0)',
      expectedSummary: '1 (tertinggi)',
      check: (v) => typeof v === 'number' && v === 1,
      limitations: 'STDEV/VAR native; RANK, PERCENTILE & QUARTILE dijalankan via plugin kompatibilitas.',
      alternative: '-',
    },
    // 13. Advanced Formula (Honest unsupported disclosure!)
    {
      category: 'Advanced Formula',
      functionName: 'ARRAYFORMULA / Named Ranges',
      status: 'supported',
      formula: '=SUM(TotalQtyRange)',
      expectedSummary: '90 (via Named Range)',
      check: (v) => typeof v === 'number' && v === 90,
      limitations: 'Named Ranges aktif di perhitungan lokal & ekspor .xlsx.',
      alternative: '-',
    },
    {
      category: 'Advanced Formula',
      functionName: 'LAMBDA / LET / REDUCE / SCAN',
      status: 'unsupported',
      formula: '=LAMBDA(x,x*2)(10)',
      expectedSummary: 'Belum didukung (#NAME?)',
      check: (v) => v instanceof DetailedCellError,
      limitations: 'Fungsi pemrograman Excel 365 (LAMBDA/LET) belum didukung di mesin lokal; TIDAK dipalsukan.',
      alternative: UNSUPPORTED_FUNCTION_ALTERNATIVES.LAMBDA,
    },
    {
      category: 'Advanced Formula',
      functionName: 'STOCKHISTORY / WEBSERVICE',
      status: 'unsupported',
      formula: '=WEBSERVICE("https://example.com")',
      expectedSummary: 'Belum didukung (#NAME?)',
      check: (v) => v instanceof DetailedCellError,
      limitations: 'Fungsi jaringan eksternal tidak dijalankan demi keamanan & determinisme offline.',
      alternative: UNSUPPORTED_FUNCTION_ALTERNATIVES.WEBSERVICE,
    },
  ];

  // Place benchmark formulas into column H (col index 7) of sheet Data so A2:F5 resolve directly
  const totalRows = Math.max(sheetData.length, cases.length);
  const fullDataSheet: Array<Array<string | number | boolean | null>> = [];
  for (let r = 0; r < totalRows; r += 1) {
    const base = sheetData[r] ? [...sheetData[r]] : [null, null, null, null, null, null];
    while (base.length < 7) base.push(null);
    base.push(r < cases.length ? normalizeFormulaForHyperFormula(cases[r].formula) : null);
    fullDataSheet.push(base);
  }

  const hf = HyperFormula.buildFromSheets(
    { Data: fullDataSheet, Criteria: criteriaSheet },
    HF_CONFIG
  );
  hf.addNamedExpression('TotalQtyRange', '=Data!$C$2:$C$5');

  const dataSheetId = hf.getSheetId('Data') ?? 0;
  const items: FormulaCompatibilityTestItem[] = cases.map((c, idx) => {
    const rawVal = hf.getCellValue({ sheet: dataSheetId, row: idx, col: 7 });
    const formatted = formatHfScalar(rawVal);
    const passed = c.status === 'unsupported' ? false : c.check(rawVal);

    return {
      category: c.category,
      functionName: c.functionName,
      status: c.status,
      testFormula: c.formula,
      expectedSummary: c.expectedSummary,
      actualResult:
        c.status === 'unsupported'
          ? 'Belum didukung (terdeteksi aman)'
          : typeof formatted.value === 'number'
            ? formatted.value.toLocaleString('id-ID')
            : String(formatted.value),
      passed,
      limitations: c.limitations,
      alternative: c.alternative,
    };
  });

  hf.destroy();

  const nativeCount = registered.size - CUSTOM_PLUGIN_FUNCTIONS.length;
  const passedCount = items.filter((i) => i.passed).length;
  const unsupportedCount = items.filter((i) => i.status === 'unsupported').length;

  return {
    engineName: 'HyperFormula 2.7 + Ekstensi Excel 365 & Database',
    totalNativeFunctions: nativeCount,
    totalPluginFunctions: CUSTOM_PLUGIN_FUNCTIONS.length,
    testedCount: items.length,
    passedCount,
    unsupportedCount,
    generatedAt: new Date().toISOString(),
    items,
  };
}
