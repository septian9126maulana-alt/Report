import type { GenericColumnDef, ReportAllRecord } from '../types/transfer';
import { REPORT_ALL_COLUMNS } from './reportAllLogic';

/**
 * High-performance styled OOXML (.xlsx) workbook generator for Report All and all app templates.
 *
 * Mirrors the exact on-screen visual layout:
 * - Row 1: Merged Group Headers
 * - Row 2: Color-coded Column Headers (Yellow = Kolom Sama, Blue = Kolom Gabungan, Slate = Standard)
 * - Rows 3+: Alternating zebra rows, crisp thin grid borders, blank cells for zero quantities,
 *   numeric formatting for non-zero quantities, styled Open/Closed/Cancel status cells,
 *   text-safe document numbers (no scientific notation), AutoFilter, Frozen Panes, and
 *   native Microsoft Excel Conditional Formatting ("Duplicate Values" — Light Red Fill #FFC7CE
 *   with Dark Red Text #9C0006) on SO YUNA / ITR Number / SO Number / SO GPS / Document Number columns.
 *
 * Uses a direct Shared String Table + streaming XML chunks + native deflate-raw ZIP so even
 * 77,000+ rows x 84 columns export swiftly without exhausting browser memory.
 */

const DUPLICATE_DOC_COL_KEYS = new Set([
  'summaryDocNumber',
  'docNumber',
  'itrNumber',
  'soYuna',
  'soNumber',
  'documentNumber',
]);

/**
 * Returns true if a column represents the primary SO / ITR document number column
 * where Excel "Duplicate Values" highlighting should be active (both on-screen and in .xlsx).
 */
export function isDuplicateDocColumn(col: { key: string; label?: string }): boolean {
  if (DUPLICATE_DOC_COL_KEYS.has(col.key)) return true;
  const lbl = (col.label ?? '').trim().toLowerCase();
  if (!lbl) return false;
  return (
    lbl === 'so yuna' ||
    lbl === 'itr number' ||
    lbl === 'so number' ||
    lbl === 'so gps' ||
    lbl === 'so yuna / itr number / so number / so gps' ||
    lbl === 'document number'
  );
}

function sanitizeSheetName(raw: string): string {
  const cleaned = raw.replace(/[\\/?*[\]:]/g, ' ').replace(/\s+/g, ' ').trim();
  return (cleaned || 'Sheet1').slice(0, 31);
}

// Precomputed Excel column letters for columns 0..127 (A..DX)
const COL_LETTERS: string[] = (() => {
  const out: string[] = [];
  for (let i = 0; i < 160; i += 1) {
    let n = i;
    let letters = '';
    while (n >= 0) {
      letters = String.fromCharCode((n % 26) + 65) + letters;
      n = Math.floor(n / 26) - 1;
    }
    out.push(letters);
  }
  return out;
})();

export function colIndexToLetter(zeroBasedIndex: number): string {
  if (zeroBasedIndex >= 0 && zeroBasedIndex < COL_LETTERS.length) {
    return COL_LETTERS[zeroBasedIndex];
  }
  let n = zeroBasedIndex;
  let letters = '';
  while (n >= 0) {
    letters = String.fromCharCode((n % 26) + 65) + letters;
    n = Math.floor(n / 26) - 1;
  }
  return letters;
}

// Strip illegal XML 1.0 control chars and escape XML entities
// eslint-disable-next-line no-control-regex
const ILLEGAL_XML_RE = /[\x00-\x08\x0B\x0C\x0E-\x1F\x7F]/g;

function escapeXml(raw: string): string {
  let clean = raw;
  if (ILLEGAL_XML_RE.test(clean)) {
    clean = clean.replace(ILLEGAL_XML_RE, '');
  }
  let out = '';
  let last = 0;
  for (let i = 0; i < clean.length; i += 1) {
    const c = clean.charCodeAt(i);
    let rep: string | null = null;
    if (c === 38) rep = '&amp;';
    else if (c === 60) rep = '&lt;';
    else if (c === 62) rep = '&gt;';
    else if (c === 34) rep = '&quot;';
    else if (c === 39) rep = '&apos;';
    if (rep !== null) {
      if (i > last) out += clean.slice(last, i);
      out += rep;
      last = i + 1;
    }
  }
  if (last === 0) return clean;
  if (last < clean.length) out += clean.slice(last);
  return out;
}

// Style indices matching buildStylesXml() below
const STYLE_GROUP_HEADER = 1;
const STYLE_COL_STD = 2;
const STYLE_COL_YELLOW = 3;
const STYLE_COL_BLUE = 4;
const STYLE_TEXT_ODD = 5;
const STYLE_TEXT_EVEN = 6;
const STYLE_NUM_ODD = 7;
const STYLE_NUM_EVEN = 8;
const STYLE_ROWNO_ODD = 9;
const STYLE_ROWNO_EVEN = 10;
const STYLE_STATUS_OPEN = 11;
const STYLE_STATUS_CLOSED = 12;
const STYLE_STATUS_CANCEL = 13;

function buildStylesXml(): string {
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    '<numFmts count="2">' +
    '<numFmt numFmtId="164" formatCode="#,##0.##"/>' +
    '<numFmt numFmtId="165" formatCode="#,##0"/>' +
    '</numFmts>' +
    '<fonts count="9">' +
    // 0: default data text
    '<font><sz val="10"/><color rgb="FF334155"/><name val="Calibri"/></font>' +
    // 1: group header bold slate
    '<font><b/><sz val="9"/><color rgb="FF475569"/><name val="Calibri"/></font>' +
    // 2: standard col header bold
    '<font><b/><sz val="10"/><color rgb="FF1E293B"/><name val="Calibri"/></font>' +
    // 3: yellow col header bold amber-950
    '<font><b/><sz val="10"/><color rgb="FF451A03"/><name val="Calibri"/></font>' +
    // 4: blue col header bold sky-950
    '<font><b/><sz val="10"/><color rgb="FF082F49"/><name val="Calibri"/></font>' +
    // 5: muted row number
    '<font><sz val="10"/><color rgb="FF64748B"/><name val="Calibri"/></font>' +
    // 6: status Open (blue)
    '<font><b/><sz val="9.5"/><color rgb="FF1D4ED8"/><name val="Calibri"/></font>' +
    // 7: status Closed (emerald)
    '<font><b/><sz val="9.5"/><color rgb="FF047857"/><name val="Calibri"/></font>' +
    // 8: status Cancel (rose)
    '<font><b/><sz val="9.5"/><color rgb="FFBE123C"/><name val="Calibri"/></font>' +
    '</fonts>' +
    '<fills count="10">' +
    // 0 & 1 required by OOXML spec
    '<fill><patternFill patternType="none"/></fill>' +
    '<fill><patternFill patternType="gray125"/></fill>' +
    // 2: group header (#F1F5F9)
    '<fill><patternFill patternType="solid"><fgColor rgb="FFF1F5F9"/><bgColor indexed="64"/></patternFill></fill>' +
    // 3: standard header / even zebra row (#F8FAFC)
    '<fill><patternFill patternType="solid"><fgColor rgb="FFF8FAFC"/><bgColor indexed="64"/></patternFill></fill>' +
    // 4: yellow header (#FEF3C7)
    '<fill><patternFill patternType="solid"><fgColor rgb="FFFEF3C7"/><bgColor indexed="64"/></patternFill></fill>' +
    // 5: blue header (#E0F2FE)
    '<fill><patternFill patternType="solid"><fgColor rgb="FFE0F2FE"/><bgColor indexed="64"/></patternFill></fill>' +
    // 6: odd data row (#FFFFFF)
    '<fill><patternFill patternType="solid"><fgColor rgb="FFFFFFFF"/><bgColor indexed="64"/></patternFill></fill>' +
    // 7: status Open tint (#EFF6FF)
    '<fill><patternFill patternType="solid"><fgColor rgb="FFEFF6FF"/><bgColor indexed="64"/></patternFill></fill>' +
    // 8: status Closed tint (#ECFDF5)
    '<fill><patternFill patternType="solid"><fgColor rgb="FFECFDF5"/><bgColor indexed="64"/></patternFill></fill>' +
    // 9: status Cancel tint (#FFF1F2)
    '<fill><patternFill patternType="solid"><fgColor rgb="FFFFF1F2"/><bgColor indexed="64"/></patternFill></fill>' +
    '</fills>' +
    '<borders count="3">' +
    '<border><left/><right/><top/><bottom/><diagonal/></border>' +
    // 1: header crisp slate border (#CBD5E1)
    '<border>' +
    '<left style="thin"><color rgb="FFCBD5E1"/></left>' +
    '<right style="thin"><color rgb="FFCBD5E1"/></right>' +
    '<top style="thin"><color rgb="FFCBD5E1"/></top>' +
    '<bottom style="thin"><color rgb="FFCBD5E1"/></bottom>' +
    '<diagonal/>' +
    '</border>' +
    // 2: data subtle grid border (#E2E8F0)
    '<border>' +
    '<left style="thin"><color rgb="FFE2E8F0"/></left>' +
    '<right style="thin"><color rgb="FFE2E8F0"/></right>' +
    '<top style="thin"><color rgb="FFE2E8F0"/></top>' +
    '<bottom style="thin"><color rgb="FFE2E8F0"/></bottom>' +
    '<diagonal/>' +
    '</border>' +
    '</borders>' +
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
    '<cellXfs count="14">' +
    // 0: default
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
    // 1: group header
    '<xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>' +
    // 2: std column header
    '<xf numFmtId="0" fontId="2" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>' +
    // 3: yellow column header
    '<xf numFmtId="0" fontId="3" fillId="4" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>' +
    // 4: blue column header
    '<xf numFmtId="0" fontId="4" fillId="5" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>' +
    // 5: odd data text
    '<xf numFmtId="0" fontId="0" fillId="6" borderId="2" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>' +
    // 6: even data text
    '<xf numFmtId="0" fontId="0" fillId="3" borderId="2" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>' +
    // 7: odd data numeric
    '<xf numFmtId="164" fontId="0" fillId="6" borderId="2" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>' +
    // 8: even data numeric
    '<xf numFmtId="164" fontId="0" fillId="3" borderId="2" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>' +
    // 9: odd row #
    '<xf numFmtId="165" fontId="5" fillId="6" borderId="2" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>' +
    // 10: even row #
    '<xf numFmtId="165" fontId="5" fillId="3" borderId="2" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>' +
    // 11: status Open
    '<xf numFmtId="0" fontId="6" fillId="7" borderId="2" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>' +
    // 12: status Closed
    '<xf numFmtId="0" fontId="7" fillId="8" borderId="2" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>' +
    // 13: status Cancel
    '<xf numFmtId="0" fontId="8" fillId="9" borderId="2" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>' +
    '</cellXfs>' +
    '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' +
    // Differential format #0: Native Excel "Duplicate Values" (Light Red Fill #FFC7CE + Dark Red Text #9C0006)
    '<dxfs count="1">' +
    '<dxf>' +
    '<font><color rgb="FF9C0006"/></font>' +
    '<fill><patternFill patternType="solid"><fgColor rgb="FFFFC7CE"/><bgColor rgb="FFFFC7CE"/></patternFill></fill>' +
    '</dxf>' +
    '</dxfs>' +
    '</styleSheet>'
  );
}

// ============================================================================
// Minimal Standard ZIP (IEEE CRC32 + native CompressionStream deflate-raw)
// ============================================================================

const CRC32_TABLE = (() => {
  const table = new Uint32Array(256);
  for (let i = 0; i < 256; i += 1) {
    let c = i;
    for (let k = 0; k < 8; k += 1) {
      c = (c & 1) !== 0 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    }
    table[i] = c >>> 0;
  }
  return table;
})();

function crc32(bytes: Uint8Array): number {
  let c = 0xffffffff;
  for (let i = 0; i < bytes.length; i += 1) {
    c = CRC32_TABLE[(c ^ bytes[i]) & 0xff] ^ (c >>> 8);
  }
  return (c ^ 0xffffffff) >>> 0;
}

async function deflateRawBytes(input: Uint8Array): Promise<{ data: Uint8Array; method: number }> {
  if (typeof CompressionStream === 'undefined') {
    return { data: input, method: 0 };
  }
  try {
    const cs = new CompressionStream('deflate-raw');
    const writer = cs.writable.getWriter();
    const copy = new Uint8Array(input.byteLength);
    copy.set(input);
    const writePromise = writer.write(copy).then(() => writer.close());
    const reader = cs.readable.getReader();
    const chunks: Uint8Array[] = [];
    let total = 0;
    while (true) {
      const { value, done } = await reader.read();
      if (done) break;
      if (value) {
        chunks.push(value);
        total += value.byteLength;
      }
    }
    await writePromise;
    const out = new Uint8Array(total);
    let offset = 0;
    for (let i = 0; i < chunks.length; i += 1) {
      out.set(chunks[i], offset);
      offset += chunks[i].byteLength;
    }
    return { data: out, method: 8 };
  } catch {
    return { data: input, method: 0 };
  }
}

interface ZipEntryInput {
  name: string;
  content: Uint8Array;
}

async function buildZipArchive(entries: ZipEntryInput[]): Promise<Uint8Array> {
  const encoder = new TextEncoder();
  const prepared: Array<{
    nameBytes: Uint8Array;
    crc: number;
    uncompressedSize: number;
    compressedData: Uint8Array;
    method: number;
    localOffset: number;
  }> = [];

  // Compress entries sequentially to keep peak memory low on huge worksheets
  let localTotal = 0;
  for (let i = 0; i < entries.length; i += 1) {
    const entry = entries[i];
    const nameBytes = encoder.encode(entry.name);
    const crc = crc32(entry.content);
    const { data: compressedData, method } = await deflateRawBytes(entry.content);
    prepared.push({
      nameBytes,
      crc,
      uncompressedSize: entry.content.byteLength,
      compressedData,
      method,
      localOffset: localTotal,
    });
    localTotal += 30 + nameBytes.byteLength + compressedData.byteLength;
  }

  let cdSize = 0;
  for (let i = 0; i < prepared.length; i += 1) {
    cdSize += 46 + prepared[i].nameBytes.byteLength;
  }

  const totalSize = localTotal + cdSize + 22;
  const archive = new Uint8Array(totalSize);
  const view = new DataView(archive.buffer);

  // DOS timestamp (fixed clean date/time)
  const dosTime = 0;
  const dosDate = ((2026 - 1980) << 9) | (12 << 5) | 14;

  // 1. Local file headers + compressed payloads
  let pos = 0;
  for (let i = 0; i < prepared.length; i += 1) {
    const p = prepared[i];
    view.setUint32(pos, 0x04034b50, true);
    view.setUint16(pos + 4, 20, true); // version needed 2.0
    view.setUint16(pos + 6, 0x0800, true); // UTF-8 flag
    view.setUint16(pos + 8, p.method, true);
    view.setUint16(pos + 10, dosTime, true);
    view.setUint16(pos + 12, dosDate, true);
    view.setUint32(pos + 14, p.crc, true);
    view.setUint32(pos + 18, p.compressedData.byteLength, true);
    view.setUint32(pos + 22, p.uncompressedSize, true);
    view.setUint16(pos + 26, p.nameBytes.byteLength, true);
    view.setUint16(pos + 28, 0, true);
    pos += 30;
    archive.set(p.nameBytes, pos);
    pos += p.nameBytes.byteLength;
    archive.set(p.compressedData, pos);
    pos += p.compressedData.byteLength;
  }

  // 2. Central Directory records
  const cdOffset = pos;
  for (let i = 0; i < prepared.length; i += 1) {
    const p = prepared[i];
    view.setUint32(pos, 0x02014b50, true);
    view.setUint16(pos + 4, 20, true); // version made by
    view.setUint16(pos + 6, 20, true); // version needed
    view.setUint16(pos + 8, 0x0800, true); // UTF-8 flag
    view.setUint16(pos + 10, p.method, true);
    view.setUint16(pos + 12, dosTime, true);
    view.setUint16(pos + 14, dosDate, true);
    view.setUint32(pos + 16, p.crc, true);
    view.setUint32(pos + 20, p.compressedData.byteLength, true);
    view.setUint32(pos + 24, p.uncompressedSize, true);
    view.setUint16(pos + 28, p.nameBytes.byteLength, true);
    view.setUint16(pos + 30, 0, true); // extra len
    view.setUint16(pos + 32, 0, true); // comment len
    view.setUint16(pos + 34, 0, true); // disk start
    view.setUint16(pos + 36, 0, true); // internal attrs
    view.setUint32(pos + 38, 0, true); // external attrs
    view.setUint32(pos + 42, p.localOffset, true);
    pos += 46;
    archive.set(p.nameBytes, pos);
    pos += p.nameBytes.byteLength;
  }

  // 3. End of Central Directory (EOCD)
  view.setUint32(pos, 0x06054b50, true);
  view.setUint16(pos + 4, 0, true);
  view.setUint16(pos + 6, 0, true);
  view.setUint16(pos + 8, prepared.length, true);
  view.setUint16(pos + 10, prepared.length, true);
  view.setUint32(pos + 12, cdSize, true);
  view.setUint32(pos + 16, cdOffset, true);
  view.setUint16(pos + 20, 0, true);

  return archive;
}

// ============================================================================
// Generic Styled Excel (.xlsx) Builder with Active Duplicate Values CF
// ============================================================================

export interface StyledExcelExportOptions {
  sheetName?: string;
  freezeCols?: number;
}

export async function buildStyledTableXlsxBytes<T extends Record<string, unknown>>(
  rows: T[],
  columns: GenericColumnDef<T>[],
  options: StyledExcelExportOptions = {}
): Promise<Uint8Array> {
  const sheetName = sanitizeSheetName(options.sheetName ?? 'Data');
  const freezeCols = Math.max(1, Math.min(options.freezeCols ?? 1, columns.length));
  const totalCols = columns.length + 1; // Col A = "#", Col B.. = columns
  const lastColLetter = colIndexToLetter(totalCols - 1);
  const totalRows = rows.length + 2; // Row 1 = Group Headers, Row 2 = Column Headers, Rows 3.. = Data

  // Shared String Table (deduplicates repeated brands, templates, dates, statuses, warehouse codes)
  const sstMap = new Map<string, number>();
  const sstList: string[] = [];
  let sstTotalRefs = 0;

  const internString = (val: string): number => {
    sstTotalRefs += 1;
    const existing = sstMap.get(val);
    if (existing !== undefined) return existing;
    const id = sstList.length;
    sstMap.set(val, id);
    sstList.push(val);
    return id;
  };

  // Precompute consecutive Group Header spans (Row 1) matching SpreadsheetGrid
  const groupSpans: Array<{ group: string; startCol: number; endCol: number }> = [
    { group: 'NO', startCol: 0, endCol: 0 },
  ];
  for (let c = 0; c < columns.length; c += 1) {
    const colIdx = c + 1;
    const grp = columns[c].group;
    const prev = groupSpans[groupSpans.length - 1];
    if (prev && prev.startCol > 0 && prev.group === grp) {
      prev.endCol = colIdx;
    } else {
      groupSpans.push({ group: grp, startCol: colIdx, endCol: colIdx });
    }
  }

  // Precompute per-column metadata for hot data-row loop
  const colKeys = columns.map((c) => c.key as keyof T);
  const colIsNumeric = columns.map((c) => c.type === 'number' || c.type === 'decimal');
  const colIsStatus = columns.map((c) => c.type === 'status');
  const colHeaderStyles = columns.map((c) =>
    c.headerHighlight === 'yellow'
      ? STYLE_COL_YELLOW
      : c.headerHighlight === 'blue'
        ? STYLE_COL_BLUE
        : STYLE_COL_STD
  );

  // Identify columns that should have active native Excel "Duplicate Values" Conditional Formatting
  const duplicateColLetters: string[] = [];
  for (let c = 0; c < columns.length; c += 1) {
    if (isDuplicateDocColumn(columns[c])) {
      duplicateColLetters.push(colIndexToLetter(c + 1));
    }
  }

  // Build worksheet XML in moderate string chunks to minimize GC pressure on 77k+ rows
  const sheetParts: string[] = [];

  // Header + sheetViews (freeze rows 1-2 & leading columns) + column widths
  let colsXml = '<cols>';
  colsXml += '<col min="1" max="1" width="7" customWidth="1"/>';
  for (let c = 0; c < columns.length; c += 1) {
    const excelCol = c + 2;
    const w = Math.max(10, Math.min(44, Math.round(columns[c].width / 6.8)));
    colsXml += `<col min="${excelCol}" max="${excelCol}" width="${w}" customWidth="1"/>`;
  }
  colsXml += '</cols>';

  const topLeftCell = `${colIndexToLetter(freezeCols)}3`;
  sheetParts.push(
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      `<dimension ref="A1:${lastColLetter}${totalRows}"/>` +
      '<sheetViews><sheetView tabSelected="1" showGridLines="1" workbookViewId="0">' +
      `<pane xSplit="${freezeCols}" ySplit="2" topLeftCell="${topLeftCell}" activePane="bottomRight" state="frozen"/>` +
      `<selection pane="bottomRight" activeCell="${topLeftCell}" sqref="${topLeftCell}"/>` +
      '</sheetView></sheetViews>' +
      '<sheetFormatPr defaultRowHeight="19" customHeight="1"/>' +
      colsXml +
      '<sheetData>'
  );

  // Row 1: Group Headers (merged cells)
  let row1 = '<row r="1" ht="20" customHeight="1">';
  const merges: string[] = [];
  for (let g = 0; g < groupSpans.length; g += 1) {
    const span = groupSpans[g];
    const startLetter = colIndexToLetter(span.startCol);
    const endLetter = colIndexToLetter(span.endCol);
    const sid = internString(span.group);
    row1 += `<c r="${startLetter}1" s="${STYLE_GROUP_HEADER}" t="s"><v>${sid}</v></c>`;
    for (let c = span.startCol + 1; c <= span.endCol; c += 1) {
      row1 += `<c r="${colIndexToLetter(c)}1" s="${STYLE_GROUP_HEADER}"/>`;
    }
    if (span.endCol > span.startCol) {
      merges.push(`<mergeCell ref="${startLetter}1:${endLetter}1"/>`);
    }
  }
  row1 += '</row>';
  sheetParts.push(row1);

  // Row 2: Column Headers (color-coded yellow/blue/slate matching app)
  let row2 = '<row r="2" ht="24" customHeight="1">';
  const hashSid = internString('#');
  row2 += `<c r="A2" s="${STYLE_COL_STD}" t="s"><v>${hashSid}</v></c>`;
  for (let c = 0; c < columns.length; c += 1) {
    const letter = colIndexToLetter(c + 1);
    const sid = internString(columns[c].label);
    row2 += `<c r="${letter}2" s="${colHeaderStyles[c]}" t="s"><v>${sid}</v></c>`;
  }
  row2 += '</row>';
  sheetParts.push(row2);

  // Rows 3..N+2: Data Rows (row-level zebra style + sparse populated cells for fast 77k-row export)
  const CHUNK_ROWS = 400;
  let chunkBuf = '';
  for (let r = 0; r < rows.length; r += 1) {
    const rec = rows[r];
    const excelRow = r + 3;
    const isEven = (r & 1) === 1;
    const textStyle = isEven ? STYLE_TEXT_EVEN : STYLE_TEXT_ODD;
    const numStyle = isEven ? STYLE_NUM_EVEN : STYLE_NUM_ODD;
    const rowNoStyle = isEven ? STYLE_ROWNO_EVEN : STYLE_ROWNO_ODD;

    chunkBuf += `<row r="${excelRow}" s="${textStyle}" customFormat="1">`;
    // Col A: 1-based sequential row number matching on-screen "#"
    chunkBuf += `<c r="A${excelRow}" s="${rowNoStyle}"><v>${r + 1}</v></c>`;

    for (let c = 0; c < colKeys.length; c += 1) {
      const rawVal = rec[colKeys[c]];
      if (rawVal == null || rawVal === '' || rawVal === 0) continue;

      const letter = colIndexToLetter(c + 1);
      if (colIsNumeric[c]) {
        const num = typeof rawVal === 'number' ? rawVal : Number(rawVal);
        if (Number.isFinite(num) && num !== 0) {
          chunkBuf += `<c r="${letter}${excelRow}" s="${numStyle}"><v>${num}</v></c>`;
        }
      } else {
        const str = typeof rawVal === 'string' ? rawVal : String(rawVal);
        if (str.length > 0) {
          let cellStyle = textStyle;
          if (colIsStatus[c]) {
            const lower = str.trim().toLowerCase();
            if (lower === 'open') cellStyle = STYLE_STATUS_OPEN;
            else if (lower === 'closed') cellStyle = STYLE_STATUS_CLOSED;
            else if (lower.startsWith('cancel')) cellStyle = STYLE_STATUS_CANCEL;
          }
          const sid = internString(str);
          chunkBuf += `<c r="${letter}${excelRow}" s="${cellStyle}" t="s"><v>${sid}</v></c>`;
        }
      }
    }

    chunkBuf += '</row>';

    if ((r + 1) % CHUNK_ROWS === 0) {
      sheetParts.push(chunkBuf);
      chunkBuf = '';
    }
  }
  if (chunkBuf.length > 0) {
    sheetParts.push(chunkBuf);
    chunkBuf = '';
  }

  // Native Excel Conditional Formatting: independent "Duplicate Values" rule per target column
  const cfEndRow = rows.length > 0 ? totalRows : 1000;
  let cfXml = '';
  for (let i = 0; i < duplicateColLetters.length; i += 1) {
    const colLetter = duplicateColLetters[i];
    cfXml +=
      `<conditionalFormatting sqref="${colLetter}3:${colLetter}${cfEndRow}">` +
      `<cfRule type="duplicateValues" dxfId="0" priority="${i + 1}"/>` +
      '</conditionalFormatting>';
  }

  // Strict ECMA-376 CT_Worksheet order: </sheetData> -> <autoFilter> -> <mergeCells> -> <conditionalFormatting> -> </worksheet>
  sheetParts.push(
    '</sheetData>' +
      `<autoFilter ref="A2:${lastColLetter}${totalRows}"/>` +
      (merges.length > 0 ? `<mergeCells count="${merges.length}">${merges.join('')}</mergeCells>` : '') +
      cfXml +
      '</worksheet>'
  );

  // Build Shared String Table XML
  const sstParts: string[] = [
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      `<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="${sstTotalRefs}" uniqueCount="${sstList.length}">`,
  ];
  let sstBuf = '';
  for (let i = 0; i < sstList.length; i += 1) {
    const s = sstList[i];
    const escaped = escapeXml(s);
    const needsPreserve =
      s.length > 0 && (s.charCodeAt(0) === 32 || s.charCodeAt(s.length - 1) === 32 || s.includes('\n'));
    sstBuf += needsPreserve
      ? `<si><t xml:space="preserve">${escaped}</t></si>`
      : `<si><t>${escaped}</t></si>`;
    if ((i + 1) % 1000 === 0) {
      sstParts.push(sstBuf);
      sstBuf = '';
    }
  }
  if (sstBuf.length > 0) sstParts.push(sstBuf);
  sstParts.push('</sst>');

  const encoder = new TextEncoder();

  const contentTypesXml =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
    '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
    '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
    '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>' +
    '</Types>';

  const rootRelsXml =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
    '</Relationships>';

  const workbookRelsXml =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
    '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>' +
    '</Relationships>';

  const workbookXml =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
    `<sheets><sheet name="${escapeXml(sheetName)}" sheetId="1" r:id="rId1"/></sheets>` +
    '</workbook>';

  return buildZipArchive([
    { name: '[Content_Types].xml', content: encoder.encode(contentTypesXml) },
    { name: '_rels/.rels', content: encoder.encode(rootRelsXml) },
    { name: 'xl/_rels/workbook.xml.rels', content: encoder.encode(workbookRelsXml) },
    { name: 'xl/workbook.xml', content: encoder.encode(workbookXml) },
    { name: 'xl/styles.xml', content: encoder.encode(buildStylesXml()) },
    { name: 'xl/sharedStrings.xml', content: encoder.encode(sstParts.join('')) },
    { name: 'xl/worksheets/sheet1.xml', content: encoder.encode(sheetParts.join('')) },
  ]);
}

export async function downloadStyledTableExcel<T extends Record<string, unknown>>(
  rows: T[],
  columns: GenericColumnDef<T>[],
  filename: string,
  options: StyledExcelExportOptions = {}
): Promise<number> {
  const bytes = await buildStyledTableXlsxBytes(rows, columns, options);
  const copy = new Uint8Array(bytes.byteLength);
  copy.set(bytes);
  const blob = new Blob([copy], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename.endsWith('.xlsx') ? filename : `${filename}.xlsx`;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 1000);
  return bytes.byteLength;
}

// ============================================================================
// Public Report All Excel Builder (.xlsx)
// ============================================================================

export async function buildReportAllXlsxBytes(
  rows: ReportAllRecord[],
  columns: GenericColumnDef<ReportAllRecord>[] = REPORT_ALL_COLUMNS
): Promise<Uint8Array> {
  return buildStyledTableXlsxBytes(
    rows as unknown as Array<Record<string, unknown>>,
    columns as unknown as GenericColumnDef<Record<string, unknown>>[],
    { sheetName: 'Report All', freezeCols: 2 }
  );
}

export async function downloadReportAllExcel(
  rows: ReportAllRecord[],
  filename = `report-all-${new Date().toISOString().slice(0, 10)}.xlsx`,
  sheetName = 'Report All'
): Promise<number> {
  return downloadStyledTableExcel(
    rows as unknown as Array<Record<string, unknown>>,
    REPORT_ALL_COLUMNS as unknown as GenericColumnDef<Record<string, unknown>>[],
    filename,
    { sheetName, freezeCols: 2 }
  );
}
