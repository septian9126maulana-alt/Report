import ExcelJS from 'exceljs';
import * as XLSX from 'xlsx';
import {
  AlignmentType,
  BorderStyle,
  Document,
  HeadingLevel,
  Packer,
  Paragraph,
  ShadingType,
  Table,
  TableCell,
  TableRow,
  TextRun,
  WidthType,
} from 'docx';
import { jsPDF } from 'jspdf';
import autoTable from 'jspdf-autotable';
import { detectNumericColumns } from './excelEngine';
import { colIndexToLetter, sanitizeExcelSheetName } from './formulaEngine';
import { isDuplicateDocColumn } from '../utils/reportAllExcelExport';
import type { AiDataset, AiWordDocument, ExcelNumberFormat } from './types';

function sanitizeFilename(base: string, ext: string): string {
  const cleaned = base
    .replace(/[^a-zA-Z0-9\s._-]/g, '')
    .replace(/\s+/g, '_')
    .slice(0, 64);
  return `${cleaned || 'hasil_asisten_ai'}.${ext}`;
}

function triggerBlobDownload(blob: Blob, filename: string): void {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 1500);
}

function mapNumberFormat(fmt?: ExcelNumberFormat): string | undefined {
  switch (fmt) {
    case 'currency':
      return '"Rp" #,##0';
    case 'percent':
      return '0.0%';
    case 'number':
      return '#,##0.##';
    case 'date':
      return 'dd/mm/yyyy';
    default:
      return undefined;
  }
}

function toCanonicalExcelFormula(formula: string): string {
  // Strip leading "=" for ExcelJS and normalize TRUE()/FALSE() back to standard Excel TRUE/FALSE
  return formula
    .replace(/^=/, '')
    .replace(/\bTRUE\(\)/gi, 'TRUE')
    .replace(/\bFALSE\(\)/gi, 'FALSE');
}

function mapConditionalFillColor(style: 'positive' | 'warning' | 'danger' | 'accent'): {
  fill: string;
  font: string;
} {
  switch (style) {
    case 'positive':
      return { fill: 'FFDCFCE7', font: 'FF166534' };
    case 'warning':
      return { fill: 'FFFEF3C7', font: 'FF92400E' };
    case 'danger':
      return { fill: 'FFFEE2E2', font: 'FF991B1B' };
    default:
      return { fill: 'FFDBEAFE', font: 'FF1E40AF' };
  }
}

function shiftFormulaRowRefs(formula: string, rowOffset: number): string {
  if (rowOffset === 0) return formula;
  return formula.replace(/(\$?[A-Z]{1,3})(\$?)(\d+)/g, (_m, col: string, absRow: string, numStr: string) => {
    const n = Number(numStr);
    if (!Number.isFinite(n)) return _m;
    return `${col}${absRow}${n + rowOffset}`;
  });
}

async function writeDatasetToExcelJsWorksheet(
  wb: ExcelJS.Workbook,
  ds: AiDataset,
  sheetName: string
): Promise<void> {
  const ws = wb.addWorksheet(sheetName);
  const header = ds.columns;
  const numCols = detectNumericColumns(ds);
  const formulas = ds.cellFormulas ?? {};
  const tpl = ds.exampleStyleTemplate;

  const headerRowNum = tpl && tpl.headerRowNumber >= 1 ? tpl.headerRowNumber : 1;
  const rowOffset = headerRowNum - 1;

  // 1. Optional Title / Banner rows copied from uploaded example Excel template
  if (tpl && tpl.titleRows && tpl.titleRows.length > 0 && rowOffset > 0) {
    for (let rNum = 1; rNum < headerRowNum; rNum += 1) {
      const tr = tpl.titleRows.find((t) => t.rowNumber === rNum);
      const wsRow = ws.getRow(rNum);
      if (tr) {
        if (tr.height) wsRow.height = tr.height;
        tr.values.forEach((v, cIdx) => {
          const cell = wsRow.getCell(cIdx + 1);
          cell.value = v ?? '';
          if (tr.style) {
            cell.font = {
              name: tr.style.fontName || 'Calibri',
              size: tr.style.fontSize || 12,
              bold: tr.style.bold ?? true,
              italic: tr.style.italic,
              color: tr.style.fontColor ? { argb: tr.style.fontColor } : { argb: 'FF0F172A' },
            };
            if (tr.style.fillColor) {
              cell.fill = {
                type: 'pattern',
                pattern: 'solid',
                fgColor: { argb: tr.style.fillColor },
              };
            }
            if (tr.style.horizontal || tr.style.vertical) {
              cell.alignment = {
                horizontal: tr.style.horizontal || 'left',
                vertical: tr.style.vertical || 'middle',
              };
            }
          }
        });
      }
    }
    if (tpl.merges && tpl.merges.length > 0) {
      for (const m of tpl.merges) {
        try {
          ws.mergeCells(m);
        } catch {
          // Ignore overlapping/invalid merge ranges safely
        }
      }
    }
  }

  // Freeze Panes (follow example template if provided, else freeze header row)
  const freezeRows = ds.freezePanes?.rows ?? tpl?.freezePanes?.rows ?? headerRowNum;
  const freezeCols = ds.freezePanes?.cols ?? tpl?.freezePanes?.cols ?? 0;
  if (freezeRows > 0 || freezeCols > 0) {
    ws.views = [
      {
        state: 'frozen',
        ySplit: freezeRows,
        xSplit: freezeCols,
        topLeftCell: `${colIndexToLetter(freezeCols)}${freezeRows + 1}`,
      },
    ];
  }

  // Header Row (follows uploaded example style when present, otherwise clean Linear/SaaS tint)
  const headerRow = ws.getRow(headerRowNum);
  headerRow.values = header;
  headerRow.height = tpl?.headerRowHeight ?? 24;
  const hStyle = tpl?.headerStyle;
  const hBorderStyle = hStyle?.borderStyle ?? 'thin';
  const hBorderColor = hStyle?.borderColor ?? 'FFCBD5E1';

  headerRow.eachCell((cell, colNumber) => {
    const colName = header[colNumber - 1];
    cell.font = {
      name: hStyle?.fontName || 'Calibri',
      size: hStyle?.fontSize || 10.5,
      bold: hStyle?.bold ?? true,
      italic: hStyle?.italic,
      color: { argb: hStyle?.fontColor || 'FF0F172A' },
    };
    cell.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: hStyle?.fillColor || 'FFEBF3FF' },
    };
    cell.alignment = {
      vertical: hStyle?.vertical || 'middle',
      horizontal: hStyle?.horizontal || tpl?.columnAlignments?.[colName] || 'left',
    };
    cell.border = {
      top: { style: hBorderStyle, color: { argb: hBorderColor } },
      bottom: { style: hStyle?.borderStyle || 'medium', color: { argb: hStyle?.borderColor || 'FF94A3B8' } },
      left: { style: hBorderStyle, color: { argb: hStyle?.borderColor || 'FFE2E8F0' } },
      right: { style: hBorderStyle, color: { argb: hStyle?.borderColor || 'FFE2E8F0' } },
    };
  });

  const bStyle = tpl?.bodyStyle;
  const tStyle = tpl?.totalRowStyle;
  const bBorderStyle = bStyle?.borderStyle ?? 'thin';
  const bBorderColor = bStyle?.borderColor ?? 'FFE5E7EB';

  // Data Rows (preserving live Excel formulas + cached results!)
  ds.rows.forEach((rowObj, rIdx) => {
    const isTotalRow = Boolean(ds.hasTotalRow && rIdx === ds.rows.length - 1);
    const excelRowNum = headerRowNum + 1 + rIdx;
    const wsRow = ws.getRow(excelRowNum);
    wsRow.values = header.map((col) => rowObj[col] ?? '');
    wsRow.height = tpl?.bodyRowHeight ?? 20;

    header.forEach((col, cIdx) => {
      const cell = wsRow.getCell(cIdx + 1);
      const formulaKey = `${rIdx}:${col}`;
      const explicitFormula = formulas[formulaKey];

      if (explicitFormula) {
        const canonical = toCanonicalExcelFormula(explicitFormula);
        cell.value = {
          formula: rowOffset > 0 ? shiftFormulaRowRefs(canonical, rowOffset) : canonical,
          result: rowObj[col] ?? '',
        };
      } else if (
        isTotalRow &&
        cIdx > 0 &&
        numCols.includes(col) &&
        !col.includes('(%)') &&
        !/persentase|persen|share|%/i.test(col)
      ) {
        const colLetter = colIndexToLetter(cIdx);
        const firstDataExcelRow = headerRowNum + 1;
        const lastDataExcelRow = headerRowNum + ds.rows.length - 1;
        if (lastDataExcelRow >= firstDataExcelRow) {
          cell.value = {
            formula: `SUM(${colLetter}${firstDataExcelRow}:${colLetter}${lastDataExcelRow})`,
            result: typeof rowObj[col] === 'number' ? rowObj[col] : Number(rowObj[col]) || 0,
          };
        }
      }

      // Column number / currency / percent / date format (prefer example template's exact numFmt!)
      const explicitFmt = ds.columnFormats?.[col];
      const tplRawFmt = tpl?.columnNumFmts?.[col];
      const numFmt =
        tplRawFmt ??
        mapNumberFormat(explicitFmt) ??
        (col.includes('(%)') || /persentase|persen|%/i.test(col)
          ? '0.0%'
          : numCols.includes(col)
            ? '#,##0.##'
            : undefined);
      if (numFmt) {
        cell.numFmt = numFmt;
      }

      // Typography & Borders
      const activeStyle = isTotalRow && tStyle ? tStyle : bStyle;
      cell.font = {
        name: activeStyle?.fontName || 'Calibri',
        size: activeStyle?.fontSize || 10,
        bold: isTotalRow ? (tStyle?.bold ?? true) : (bStyle?.bold ?? false),
        italic: activeStyle?.italic,
        color: { argb: activeStyle?.fontColor || (isTotalRow ? 'FF0F172A' : 'FF1F2937') },
      };
      cell.alignment = {
        vertical: activeStyle?.vertical || 'middle',
        horizontal:
          tpl?.columnAlignments?.[col] ||
          (numCols.includes(col) || col.includes('(%)') || /persentase|persen|%/i.test(col)
            ? 'right'
            : 'left'),
      };
      cell.border = {
        top: {
          style: isTotalRow ? (tStyle?.borderStyle || 'medium') : bBorderStyle,
          color: { argb: isTotalRow ? (tStyle?.borderColor || 'FF94A3B8') : bBorderColor },
        },
        bottom: {
          style: isTotalRow ? 'double' : bBorderStyle,
          color: { argb: isTotalRow ? (tStyle?.borderColor || 'FF64748B') : bBorderColor },
        },
        left: { style: bBorderStyle, color: { argb: bBorderColor } },
        right: { style: bBorderStyle, color: { argb: bBorderColor } },
      };

      if (isTotalRow) {
        cell.fill = {
          type: 'pattern',
          pattern: 'solid',
          fgColor: { argb: tStyle?.fillColor || 'FFF1F5F9' },
        };
      } else if (rIdx % 2 === 1) {
        const zebra = tpl ? tpl.zebraFillColor : 'FFF7FAFF';
        if (zebra) {
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: zebra } };
        }
      } else if (bStyle?.fillColor) {
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: bStyle.fillColor } };
      }
    });
  });

  // Auto-filter (Excel Table experience)
  if (header.length > 0 && ds.rows.length > 0 && !tpl) {
    const lastColLetter = colIndexToLetter(header.length - 1);
    const filterEndRow = headerRowNum + ds.rows.length - (ds.hasTotalRow ? 1 : 0);
    ws.autoFilter = `A${headerRowNum}:${lastColLetter}${Math.max(headerRowNum, filterEndRow)}`;
  }

  // Column widths (prefer uploaded example's exact column widths, else auto-size)
  header.forEach((col, cIdx) => {
    const tplWidth = tpl?.columnWidths?.[col];
    if (tplWidth && tplWidth > 2) {
      ws.getColumn(cIdx + 1).width = tplWidth;
      return;
    }
    let maxLen = col.length;
    for (const row of ds.rows.slice(0, 120)) {
      const len = String(row[col] ?? '').length;
      if (len > maxLen) maxLen = len;
    }
    ws.getColumn(cIdx + 1).width = Math.min(Math.max(maxLen + 4, 12), 44);
  });

  const lastDataRowNum = Math.max(
    headerRowNum + 1,
    headerRowNum + ds.rows.length - (ds.hasTotalRow ? 1 : 0)
  );

  // Data Validation / Dropdown Lists
  if (ds.dataValidations && ds.dataValidations.length > 0) {
    for (const rule of ds.dataValidations) {
      const cIdx = header.indexOf(rule.column);
      if (cIdx < 0) continue;
      for (let rNum = 2; rNum <= lastDataRowNum; rNum += 1) {
        const cell = ws.getCell(rNum, cIdx + 1);
        if (rule.type === 'list' && rule.allowedValues && rule.allowedValues.length > 0) {
          const listLiteral = `"${rule.allowedValues.join(',').slice(0, 240)}"`;
          cell.dataValidation = {
            type: 'list',
            allowBlank: true,
            formulae: [listLiteral],
            showInputMessage: Boolean(rule.promptTitle || rule.promptMessage),
            promptTitle: rule.promptTitle,
            prompt: rule.promptMessage,
          };
        } else if (rule.type === 'whole' || rule.type === 'decimal') {
          cell.dataValidation = {
            type: rule.type,
            operator: 'between',
            allowBlank: true,
            formulae: [rule.min ?? 0, rule.max ?? 999999999],
          };
        }
      }
    }
  }

  // Conditional Formatting Rules
  if (ds.conditionalFormatting && ds.conditionalFormatting.length > 0) {
    for (const cf of ds.conditionalFormatting) {
      const cIdx = header.indexOf(cf.column);
      if (cIdx < 0) continue;
      const letter = colIndexToLetter(cIdx);
      const ref = `${letter}2:${letter}${lastDataRowNum}`;
      const colors = mapConditionalFillColor(cf.style);
      const styleObj = {
        fill: { type: 'pattern' as const, pattern: 'solid' as const, bgColor: { argb: colors.fill } },
        font: { color: { argb: colors.font }, bold: true },
      };

      if (cf.operator === 'gt' || cf.operator === 'gte' || cf.operator === 'lt' || cf.operator === 'lte') {
        const opMap = { gt: '>', gte: '>=', lt: '<', lte: '<=' };
        ws.addConditionalFormatting({
          ref,
          rules: [
            {
              type: 'expression',
              priority: 1,
              formulae: [`${letter}2${opMap[cf.operator]}${Number(cf.value ?? 0)}`],
              style: styleObj,
            },
          ],
        });
      } else if (cf.operator === 'contains' && cf.value !== undefined) {
        ws.addConditionalFormatting({
          ref,
          rules: [
            {
              type: 'containsText',
              operator: 'containsText',
              priority: 1,
              text: String(cf.value),
              style: styleObj,
            },
          ],
        });
      } else if (cf.operator === 'eq' && cf.value !== undefined) {
        const rhs = typeof cf.value === 'number' ? String(cf.value) : `"${String(cf.value)}"`;
        ws.addConditionalFormatting({
          ref,
          rules: [
            {
              type: 'expression',
              priority: 1,
              formulae: [`${letter}2=${rhs}`],
              style: styleObj,
            },
          ],
        });
      } else if (cf.operator === 'top_n') {
        ws.addConditionalFormatting({
          ref,
          rules: [
            {
              type: 'top10',
              priority: 1,
              rank: Number(cf.value ?? 3),
              percent: false,
              bottom: false,
              style: styleObj,
            },
          ],
        });
      }
    }
  }

  // Automatic Duplicate Values highlighting on SO YUNA / ITR Number / SO Number / SO GPS columns
  const firstDataRowNum = headerRowNum + 1;
  if (lastDataRowNum >= firstDataRowNum) {
    header.forEach((colName, cIdx) => {
      if (!isDuplicateDocColumn({ key: '', label: colName })) return;
      const letter = colIndexToLetter(cIdx);
      const ref = `${letter}${firstDataRowNum}:${letter}${lastDataRowNum}`;
      ws.addConditionalFormatting({
        ref,
        rules: [
          {
            type: 'expression',
            priority: 1,
            formulae: [
              `AND(${letter}${firstDataRowNum}<>"",COUNTIF($${letter}$${firstDataRowNum}:$${letter}$${lastDataRowNum},${letter}${firstDataRowNum})>1)`,
            ],
            style: {
              fill: {
                type: 'pattern',
                pattern: 'solid',
                fgColor: { argb: 'FFFFC7CE' },
                bgColor: { argb: 'FFFFC7CE' },
              },
              font: { color: { argb: 'FF9C0006' }, bold: true },
            },
          },
        ],
      });
    });
  }

  // Named Ranges
  if (ds.namedRanges && ds.namedRanges.length > 0) {
    for (const nr of ds.namedRanges) {
      try {
        const escapedSheet = sheetName.includes(' ') ? `'${sheetName}'` : sheetName;
        const cleanRef = nr.ref.replace(/^=/, '');
        const fullRef = cleanRef.includes('!') ? cleanRef : `${escapedSheet}!${cleanRef}`;
        wb.definedNames.add(fullRef, nr.name);
      } catch {
        // Skip invalid defined name gracefully
      }
    }
  }

  // Sheet Protection
  if (ds.sheetProtection?.enabled) {
    await ws.protect('', {
      selectLockedCells: true,
      selectUnlockedCells: true,
      sort: ds.sheetProtection.allowSort ?? true,
      autoFilter: ds.sheetProtection.allowAutoFilter ?? true,
      formatColumns: true,
      formatRows: true,
    });
  }
}

/**
 * Pure helper: builds a genuine Microsoft Excel (.xlsx) ArrayBuffer using ExcelJS
 * preserving live formulas, multi-sheet workbooks, Named Ranges, Freeze Panes,
 * Conditional Formatting, Data Validation dropdowns, Number Formats, and Sheet Protection.
 */
export async function buildExcelJsWorkbookBuffer(dataset: AiDataset): Promise<ArrayBuffer> {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'PT. YUNA ASIA — Asisten AI';
  wb.created = new Date();
  wb.modified = new Date();
  wb.calcProperties.fullCalcOnLoad = true;

  const usedNames = new Set<string>();
  const allocSheetName = (raw: string, fallback: string): string => {
    const base = sanitizeExcelSheetName(raw, fallback);
    let candidate = base;
    let suffix = 2;
    while (usedNames.has(candidate.toLowerCase())) {
      candidate = `${base.slice(0, 27)} (${suffix})`;
      suffix += 1;
    }
    usedNames.add(candidate.toLowerCase());
    return candidate;
  };

  const primaryName = allocSheetName(
    dataset.primarySheetName || dataset.name || 'Hasil AI',
    'Hasil AI'
  );
  await writeDatasetToExcelJsWorksheet(wb, dataset, primaryName);

  if (dataset.extraSheets && dataset.extraSheets.length > 0) {
    for (let i = 0; i < dataset.extraSheets.length; i += 1) {
      const extra = dataset.extraSheets[i];
      const extraName = allocSheetName(
        extra.primarySheetName || extra.name || `Sheet ${i + 2}`,
        `Sheet ${i + 2}`
      );
      await writeDatasetToExcelJsWorksheet(wb, extra, extraName);
    }
  }

  const rawBuf = await wb.xlsx.writeBuffer();
  if (rawBuf instanceof ArrayBuffer) return rawBuf;
  const u8 = new Uint8Array(rawBuf as ArrayLike<number>);
  return u8.buffer.slice(u8.byteOffset, u8.byteOffset + u8.byteLength);
}

/**
 * 1a. Download genuine .xlsx Excel workbook via ExcelJS (live formulas, multi-sheet, Excel features)
 */
export async function downloadDatasetAsExcel(dataset: AiDataset): Promise<string> {
  const outArray = await buildExcelJsWorkbookBuffer(dataset);
  const blob = new Blob([outArray], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  const filename = sanitizeFilename(dataset.name, 'xlsx');
  triggerBlobDownload(blob, filename);
  return filename;
}

/**
 * 1b. Download legacy Microsoft Excel 97–2003 (.xls) workbook via SheetJS
 */
export function downloadDatasetAsXls(dataset: AiDataset): string {
  const wb = XLSX.utils.book_new();
  const sheetsToWrite = [dataset, ...(dataset.extraSheets ?? [])];
  const usedNames = new Set<string>();
  const allocSheetName = (raw: string, fallback: string): string => {
    const base = sanitizeExcelSheetName(raw, fallback);
    let candidate = base;
    let suffix = 2;
    while (usedNames.has(candidate.toLowerCase())) {
      candidate = `${base.slice(0, 27)} (${suffix})`;
      suffix += 1;
    }
    usedNames.add(candidate.toLowerCase());
    return candidate;
  };

  sheetsToWrite.forEach((ds, idx) => {
    const header = ds.columns;
    const aoa: Array<Array<string | number>> = [
      header,
      ...ds.rows.map((row) => header.map((col) => row[col] ?? '')),
    ];
    const ws = XLSX.utils.aoa_to_sheet(aoa);
    const formulas = ds.cellFormulas ?? {};
    ds.rows.forEach((row, rIdx) => {
      header.forEach((col, cIdx) => {
        const f = formulas[`${rIdx}:${col}`];
        if (!f) return;
        const addr = `${colIndexToLetter(cIdx)}${rIdx + 2}`;
        const v = row[col];
        ws[addr] = {
          t: typeof v === 'number' ? 'n' : 's',
          v: v ?? '',
          f: toCanonicalExcelFormula(f),
        };
      });
    });
    const sheetName = allocSheetName(
      ds.primarySheetName || ds.name || `Sheet ${idx + 1}`,
      `Sheet ${idx + 1}`
    );
    XLSX.utils.book_append_sheet(wb, ws, sheetName);
  });

  const outArray = XLSX.write(wb, { bookType: 'biff8', type: 'array' }) as ArrayBuffer;
  const blob = new Blob([outArray], { type: 'application/vnd.ms-excel' });
  const filename = sanitizeFilename(dataset.name, 'xls');
  triggerBlobDownload(blob, filename);
  return filename;
}

/**
 * 2. Download genuine Microsoft Word (.docx) document
 */
export async function downloadWordDocumentAsDocx(docModel: AiWordDocument): Promise<string> {
  const children: Array<Paragraph | Table> = [];

  // Company letterhead
  children.push(
    new Paragraph({
      alignment: AlignmentType.LEFT,
      spacing: { after: 60 },
      children: [
        new TextRun({ text: docModel.companyName, bold: true, size: 28, color: '111827' }),
      ],
    })
  );
  if (docModel.companyAddress) {
    children.push(
      new Paragraph({
        spacing: { after: 180 },
        border: {
          bottom: { color: 'CBD5E1', space: 6, style: BorderStyle.SINGLE, size: 8 },
        },
        children: [
          new TextRun({ text: docModel.companyAddress, size: 18, color: '64748B' }),
        ],
      })
    );
  }

  // Title & Metadata
  children.push(
    new Paragraph({
      heading: HeadingLevel.HEADING_1,
      spacing: { before: 160, after: 80 },
      children: [new TextRun({ text: docModel.title, bold: true, size: 28, color: '0F172A' })],
    })
  );

  const metaLines: string[] = [];
  if (docModel.docNumber) metaLines.push(`Nomor: ${docModel.docNumber}`);
  metaLines.push(`Tanggal: ${docModel.dateText}`);
  if (docModel.subject) metaLines.push(`Perihal: ${docModel.subject}`);
  if (docModel.recipient) metaLines.push(`Kepada: ${docModel.recipient}`);

  for (const line of metaLines) {
    children.push(
      new Paragraph({
        spacing: { after: 40 },
        children: [new TextRun({ text: line, size: 20, color: '334155' })],
      })
    );
  }

  children.push(new Paragraph({ spacing: { after: 120 }, children: [] }));

  // Sections
  for (const sec of docModel.sections) {
    if (sec.heading) {
      children.push(
        new Paragraph({
          heading: HeadingLevel.HEADING_2,
          spacing: { before: 160, after: 80 },
          children: [new TextRun({ text: sec.heading, bold: true, size: 22, color: '1E293B' })],
        })
      );
    }
    for (const para of sec.paragraphs) {
      children.push(
        new Paragraph({
          spacing: { after: 100 },
          children: [new TextRun({ text: para, size: 20, color: '1F2937' })],
        })
      );
    }
    if (sec.bullets && sec.bullets.length > 0) {
      for (const bullet of sec.bullets) {
        children.push(
          new Paragraph({
            bullet: { level: 0 },
            spacing: { after: 60 },
            children: [new TextRun({ text: bullet, size: 20, color: '1F2937' })],
          })
        );
      }
    }
  }

  // Embedded Data Table (if present)
  if (docModel.table && docModel.table.columns.length > 0 && docModel.table.rows.length > 0) {
    const cols = docModel.table.columns;
    const headerRow = new TableRow({
      tableHeader: true,
      children: cols.map(
        (col) =>
          new TableCell({
            shading: { type: ShadingType.CLEAR, color: 'auto', fill: 'EEF4FF' },
            children: [
              new Paragraph({
                spacing: { before: 60, after: 60 },
                children: [new TextRun({ text: col, bold: true, size: 17, color: '1E293B' })],
              }),
            ],
          })
      ),
    });

    const bodyRows = docModel.table.rows.map((r, rIdx) => {
      const isTotal =
        docModel.table?.hasTotalRow && rIdx === docModel.table.rows.length - 1;
      const fill = isTotal ? 'E2E8F0' : rIdx % 2 === 1 ? 'F4F8FF' : 'FFFFFF';
      return new TableRow({
        children: cols.map(
          (col) =>
            new TableCell({
              shading: { type: ShadingType.CLEAR, color: 'auto', fill },
              children: [
                new Paragraph({
                  spacing: { before: 45, after: 45 },
                  children: [
                    new TextRun({
                      text: String(r[col] ?? ''),
                      bold: Boolean(isTotal),
                      size: 16,
                      color: '111827',
                    }),
                  ],
                }),
              ],
            })
        ),
      });
    });

    children.push(new Paragraph({ spacing: { before: 120 }, children: [] }));
    children.push(
      new Table({
        width: { size: 100, type: WidthType.PERCENTAGE },
        rows: [headerRow, ...bodyRows],
      })
    );
  }

  // Signature block
  if (docModel.senderName) {
    children.push(
      new Paragraph({
        spacing: { before: 360, after: 40 },
        children: [new TextRun({ text: 'Hormat kami,', size: 20, color: '334155' })],
      })
    );
    children.push(
      new Paragraph({
        spacing: { before: 320, after: 20 },
        children: [new TextRun({ text: docModel.senderName, bold: true, size: 20, color: '111827' })],
      })
    );
    if (docModel.senderRole) {
      children.push(
        new Paragraph({
          children: [new TextRun({ text: docModel.senderRole, size: 18, color: '64748B' })],
        })
      );
    }
  }

  const doc = new Document({
    sections: [{ children }],
  });

  const blob = await Packer.toBlob(doc);
  const filename = sanitizeFilename(docModel.title, 'docx');
  triggerBlobDownload(blob, filename);
  return filename;
}

/**
 * 3. Download clean print-ready PDF (supports either Word document model or standalone table dataset)
 */
export function downloadAsPdf(options: {
  document?: AiWordDocument;
  dataset?: AiDataset;
}): string {
  const { document: docModel, dataset } = options;
  const colCount = docModel?.table?.columns.length ?? dataset?.columns.length ?? 0;
  const orientation = colCount > 6 ? 'landscape' : 'portrait';
  const pdf = new jsPDF({ orientation, unit: 'pt', format: 'a4' });
  const pageWidth = pdf.internal.pageSize.getWidth();

  let cursorY = 42;
  const title = docModel?.title || dataset?.name || 'Laporan Asisten AI';

  // Letterhead
  pdf.setFont('helvetica', 'bold');
  pdf.setFontSize(13);
  pdf.setTextColor(17, 24, 39);
  pdf.text(docModel?.companyName || 'PT. YUNA ASIA', 40, cursorY);
  cursorY += 14;

  pdf.setFont('helvetica', 'normal');
  pdf.setFontSize(9);
  pdf.setTextColor(100, 116, 139);
  pdf.text(
    docModel?.companyAddress || 'Operasional Warehouse · ITR · TOut · TIn',
    40,
    cursorY
  );
  cursorY += 10;
  pdf.setDrawColor(226, 232, 240);
  pdf.line(40, cursorY, pageWidth - 40, cursorY);
  cursorY += 20;

  // Title
  pdf.setFont('helvetica', 'bold');
  pdf.setFontSize(14);
  pdf.setTextColor(15, 23, 42);
  pdf.text(title, 40, cursorY);
  cursorY += 16;

  pdf.setFont('helvetica', 'normal');
  pdf.setFontSize(9.5);
  pdf.setTextColor(71, 85, 105);
  if (docModel?.docNumber) {
    pdf.text(`Nomor: ${docModel.docNumber}   |   Tanggal: ${docModel.dateText}`, 40, cursorY);
    cursorY += 14;
  } else {
    pdf.text(`Tanggal: ${new Date().toLocaleDateString('id-ID', { day: 'numeric', month: 'long', year: 'numeric' })}`, 40, cursorY);
    cursorY += 14;
  }
  if (docModel?.recipient) {
    pdf.text(`Kepada: ${docModel.recipient}`, 40, cursorY);
    cursorY += 14;
  }
  if (docModel?.subject) {
    pdf.text(`Perihal: ${docModel.subject}`, 40, cursorY);
    cursorY += 16;
  }

  // Document body sections
  if (docModel) {
    const maxWidth = pageWidth - 80;
    for (const sec of docModel.sections) {
      if (sec.heading) {
        cursorY += 6;
        pdf.setFont('helvetica', 'bold');
        pdf.setFontSize(10.5);
        pdf.setTextColor(30, 41, 59);
        pdf.text(sec.heading, 40, cursorY);
        cursorY += 14;
      }
      pdf.setFont('helvetica', 'normal');
      pdf.setFontSize(9.5);
      pdf.setTextColor(31, 41, 55);
      for (const p of sec.paragraphs) {
        const lines = pdf.splitTextToSize(p, maxWidth) as string[];
        pdf.text(lines, 40, cursorY);
        cursorY += lines.length * 13 + 6;
      }
      if (sec.bullets) {
        for (const b of sec.bullets) {
          const lines = pdf.splitTextToSize(`•  ${b}`, maxWidth - 12) as string[];
          pdf.text(lines, 50, cursorY);
          cursorY += lines.length * 13 + 3;
        }
      }
    }
  }

  // Data Table via jspdf-autotable
  const tableSource = docModel?.table ?? (dataset ? { columns: dataset.columns.slice(0, 12), rows: dataset.rows.slice(0, 300), hasTotalRow: dataset.hasTotalRow } : undefined);
  if (tableSource && tableSource.columns.length > 0 && tableSource.rows.length > 0) {
    autoTable(pdf, {
      startY: cursorY + 8,
      head: [tableSource.columns],
      body: tableSource.rows.map((r) => tableSource.columns.map((c) => String(r[c] ?? ''))),
      theme: 'grid',
      headStyles: {
        fillColor: [241, 246, 254],
        textColor: [17, 24, 39],
        fontStyle: 'bold',
        fontSize: 8,
        lineColor: [226, 232, 240],
      },
      bodyStyles: {
        fontSize: 8,
        textColor: [31, 41, 55],
        lineColor: [226, 232, 240],
      },
      alternateRowStyles: {
        fillColor: [241, 247, 255],
      },
      margin: { left: 40, right: 40 },
    });
  }

  const filename = sanitizeFilename(title, 'pdf');
  pdf.save(filename);
  return filename;
}
