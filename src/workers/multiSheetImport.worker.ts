/// <reference lib="webworker" />

import type { CustomTableDef } from '../types/customization';
import type { FastXlsxProgress } from '../utils/fastXlsxReader';
import {
  mapSheetRowsForTarget,
  parseExcelWorkbookSheetsAsync,
  type ImportTargetId,
  type ImportTargetOption,
  type ParsedExcelSheetSummary,
} from '../utils/multiSheetImport';

export type MultiSheetWorkerRequest =
  | {
      type: 'parse';
      requestId: number;
      buffer: ArrayBuffer;
      fileName: string;
      catalog: ImportTargetOption[];
    }
  | {
      type: 'map';
      requestId: number;
      sheetIndex: number;
      targetId: ImportTargetId;
      startRowNo: number;
      customTables: CustomTableDef[];
    }
  | {
      type: 'clear';
    };

export type MultiSheetWorkerResponse =
  | {
      type: 'progress';
      requestId: number;
      progress: FastXlsxProgress;
    }
  | {
      type: 'parsed';
      requestId: number;
      fileName: string;
      fileSize: number;
      engine: 'fast-xlsx' | 'sheetjs';
      elapsedMs: number;
      sheets: ParsedExcelSheetSummary[];
    }
  | {
      type: 'mapped';
      requestId: number;
      sheetIndex: number;
      records: unknown[];
      elapsedMs: number;
    }
  | {
      type: 'error';
      requestId: number;
      message: string;
    };

/**
 * Keep raw 2D string matrices strictly inside Worker memory so hundreds of thousands
 * of strings never bloat main-thread React state.
 */
let cachedSheetRows: string[][][] = [];

const ctx = self as unknown as DedicatedWorkerGlobalScope;

ctx.onmessage = async (event: MessageEvent<MultiSheetWorkerRequest>) => {
  const msg = event.data;

  if (msg.type === 'clear') {
    cachedSheetRows = [];
    return;
  }

  if (msg.type === 'parse') {
    try {
      const parsed = await parseExcelWorkbookSheetsAsync(
        msg.buffer,
        msg.fileName,
        msg.catalog,
        (progress) => {
          const out: MultiSheetWorkerResponse = {
            type: 'progress',
            requestId: msg.requestId,
            progress,
          };
          ctx.postMessage(out);
        }
      );

      cachedSheetRows = parsed.sheets.map((s) => s.rows);

      const summaries: ParsedExcelSheetSummary[] = parsed.sheets.map((s) => ({
        sheetIndex: s.sheetIndex,
        sheetName: s.sheetName,
        previewHeaders: s.previewHeaders,
        previewRows: s.previewRows,
        strippedGroupHeader: s.strippedGroupHeader,
        hasHeaderRow: s.hasHeaderRow,
        dataRowCount: s.dataRowCount,
        columnCount: s.columnCount,
        autoMatch: s.autoMatch,
      }));

      const out: MultiSheetWorkerResponse = {
        type: 'parsed',
        requestId: msg.requestId,
        fileName: parsed.fileName,
        fileSize: parsed.fileSize,
        engine: parsed.engine ?? 'sheetjs',
        elapsedMs: parsed.elapsedMs ?? 0,
        sheets: summaries,
      };
      ctx.postMessage(out);
    } catch (err) {
      const out: MultiSheetWorkerResponse = {
        type: 'error',
        requestId: msg.requestId,
        message:
          err instanceof Error
            ? err.message
            : 'Gagal membaca file Excel. Pastikan format .xlsx atau .xls valid.',
      };
      ctx.postMessage(out);
    }
    return;
  }

  if (msg.type === 'map') {
    try {
      const t0 = performance.now();
      const rows = cachedSheetRows[msg.sheetIndex] ?? [];
      const records = mapSheetRowsForTarget(
        msg.targetId,
        rows,
        msg.startRowNo,
        msg.customTables
      );
      const out: MultiSheetWorkerResponse = {
        type: 'mapped',
        requestId: msg.requestId,
        sheetIndex: msg.sheetIndex,
        records,
        elapsedMs: Math.round(performance.now() - t0),
      };
      ctx.postMessage(out);
    } catch (err) {
      const out: MultiSheetWorkerResponse = {
        type: 'error',
        requestId: msg.requestId,
        message: err instanceof Error ? err.message : 'Gagal memetakan baris sheet.',
      };
      ctx.postMessage(out);
    }
  }
};
