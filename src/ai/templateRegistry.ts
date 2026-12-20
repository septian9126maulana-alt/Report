import type { AppStatePayload, GenericColumnDef } from '../types/transfer';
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
} from '../utils/transferLogic';
import {
  buildManualLookupReportAllRows,
  loadManualReportAllLookups,
  REPORT_ALL_COLUMNS,
} from '../utils/reportAllLogic';
import type { AiDataset, AiTemplateDescriptor, AiUploadedFile, CellScalar } from './types';

export const CUSTOM_TEMPLATES_STORAGE_KEY = 'yuna_ai_custom_templates_v1';

interface BuiltInTemplateMeta {
  id: string;
  index: number;
  name: string;
  shortName: string;
  aliases: string[];
  description: string;
  extract: (state: AppStatePayload) => {
    columns: string[];
    rows: Array<Record<string, CellScalar>>;
    numericColumns: string[];
  };
}

function mapTypedRowsToDataset<T extends object>(
  records: T[],
  colDefs: Array<GenericColumnDef<T>>
): {
  columns: string[];
  rows: Array<Record<string, CellScalar>>;
  numericColumns: string[];
} {
  // Handle duplicate labels safely (e.g. 'Brand' vs delivery 'BRAND')
  const seenLabels = new Map<string, number>();
  const resolvedCols = colDefs.map((col) => {
    const baseLabel = col.label.trim() || String(col.key);
    const count = seenLabels.get(baseLabel.toLowerCase()) ?? 0;
    seenLabels.set(baseLabel.toLowerCase(), count + 1);
    const finalLabel = count === 0 ? baseLabel : `${baseLabel} (${count + 1})`;
    return {
      key: col.key,
      label: finalLabel,
      isNumeric: col.type === 'number' || col.type === 'decimal',
    };
  });

  const columns = resolvedCols.map((c) => c.label);
  const numericColumns = resolvedCols.filter((c) => c.isNumeric).map((c) => c.label);

  const rows = records.map((rec) => {
    const out: Record<string, CellScalar> = {};
    for (const col of resolvedCols) {
      const raw = (rec as Record<string, unknown>)[col.key];
      if (typeof raw === 'number' && Number.isFinite(raw)) {
        out[col.label] = raw;
      } else if (raw === null || raw === undefined) {
        out[col.label] = '';
      } else {
        out[col.label] = String(raw);
      }
    }
    return out;
  });

  return { columns, rows, numericColumns };
}

const BUILTIN_TEMPLATES: BuiltInTemplateMeta[] = [
  {
    id: 'tpl-itr',
    index: 1,
    name: 'ITR YUNA',
    shortName: 'Template 1 · ITR YUNA',
    aliases: [
      'itr',
      'itr yuna',
      'tabel itr yuna',
      'data itr yuna',
      'template 1',
      'template pertama',
      'template satu',
      't1',
      'tabel itr',
      'data itr',
    ],
    description: 'Template 12 kolom ITR YUNA (Document Number, Posting/Update/Due Date, Generation Time, Filter, To Warehouse Code, Store Name, Customer/Vendor Code, Total Quantity, Remarks, Document Status)',
    extract: (state) => mapTypedRowsToDataset(state.itrRecords, ITR_COLUMNS),
  },
  {
    id: 'tpl-itr-report',
    index: 2,
    name: 'ITR - TOut - TIn Report YUNA',
    shortName: 'Template 2 · ITR Report YUNA',
    aliases: [
      'itr - tout - tin report',
      'itr - tout - tin report yuna',
      'itr-tout-tin report yuna',
      'itr report yuna',
      'report yuna',
      'itr report',
      'tout tin report',
      'report',
      'template 2',
      'template kedua',
      'template dua',
      't2',
      'laporan itr',
    ],
    description: 'Template 20 kolom laporan SAP ITR, Transfer Out (TOut), dan Transfer In (TIn)',
    extract: (state) => mapTypedRowsToDataset(state.itrReportRecords, ITR_REPORT_COLUMNS),
  },
  {
    id: 'tpl-so',
    index: 3,
    name: 'SO YUNA',
    shortName: 'Template 3 · SO YUNA',
    aliases: ['so', 'so yuna', 'po report', 'template 3', 'template ketiga', 'template tiga', 't3', 'tabel so'],
    description: 'Template 13 kolom SO YUNA (Document Number, Posting/Update/Due Date, Generation Time, Filter, To Warehouse Code, Store Name, Customer/Vendor Code, Total Quantity, Remarks, Document Status, BRAND)',
    extract: (state) => mapTypedRowsToDataset(state.soReportRecords, PO_REPORT_COLUMNS),
  },
  {
    id: 'tpl-intercompany',
    index: 4,
    name: 'Intercompany Report',
    shortName: 'Template 4 · Intercompany',
    aliases: [
      'intercompany report',
      'intercompany',
      'template 4',
      'template keempat',
      'template empat',
      't4',
    ],
    description: 'Template rekonsiliasi 41 kolom Intercompany (PO GPS, SO, DO, GRPO, TO/TI, Retur)',
    extract: (state) => mapTypedRowsToDataset(state.intercompanyReportRecords, INTERCOMPANY_COLUMNS),
  },
  {
    id: 'tpl-so-itr-list',
    index: 5,
    name: 'List of SO / ITR',
    shortName: 'Template 5 · List SO/ITR',
    aliases: [
      'list of so / itr',
      'list of so',
      'list so itr',
      'list itr',
      'daftar so',
      'template 5',
      'template kelima',
      'template lima',
      't5',
    ],
    description: 'Daftar nomor dokumen SAP (SO / ITR), Store Name, Total Quantity, dan jadwal',
    extract: (state) => mapTypedRowsToDataset(state.itrListRecords, ITR_LIST_COLUMNS),
  },
  {
    id: 'tpl-store-name',
    index: 6,
    name: 'Store Name',
    shortName: 'Template 6 · Store Name',
    aliases: [
      'store name',
      'master store',
      'master warehouse',
      'warehouse',
      'gudang',
      'toko',
      'template 6',
      'template keenam',
      'template enam',
      't6',
    ],
    description: 'Master Warehouse & Store Name SAP 27 kolom (Warehouse Code s/d Creation Date - History)',
    extract: (state) => mapTypedRowsToDataset(state.stores, STORE_COLUMNS),
  },
  {
    id: 'tpl-itr-report-gps',
    index: 7,
    name: 'ITR - TOut - TIn Report GPS',
    shortName: 'Template 7 · ITR Report GPS',
    aliases: [
      'itr-tout-tin report gps',
      'itr - tout - tin report gps',
      'itr report gps',
      'tout tin report gps',
      'report gps',
      'gps report',
      'laporan itr gps',
      'template 7',
      'template ketujuh',
      'template tujuh',
      't7',
    ],
    description: 'Template 20 kolom laporan SAP GPS (ITR, Transfer Out, Transfer In, iReap Doc & Remarks)',
    extract: (state) => mapTypedRowsToDataset(state.itrReportGpsRecords ?? [], ITR_REPORT_COLUMNS),
  },
  {
    id: 'tpl-itr-gps',
    index: 8,
    name: 'ITR GPS',
    shortName: 'Template 8 · ITR GPS',
    aliases: [
      'itr gps',
      'tabel itr gps',
      'data itr gps',
      'gps itr',
      'template 8',
      'template kedelapan',
      'template delapan',
      't8',
    ],
    description: 'Template 19 kolom ITR GPS (Document Number s/d Total Quantity, Total Qty, Remarks, Document Status, Creatn Time - Incl. Secs s/d Document Date)',
    extract: (state) => mapTypedRowsToDataset(state.itrGpsRecords ?? [], ITR_GPS_COLUMNS),
  },
  {
    id: 'tpl-so-wholesale-yuna',
    index: 9,
    name: 'SO WHOLESALE YUNA',
    shortName: 'Template 9 · SO WHOLESALE YUNA',
    aliases: [
      'so wholesale yuna',
      'wholesale yuna',
      'so ws yuna',
      'template 9',
      'template kesembilan',
      'template sembilan',
      't9',
    ],
    description: 'Template 16 kolom laporan SO & DO Wholesale YUNA (Brand, Customer, SO Number/Status/Date/SO Qty, DO Number/Status/Date/DO Qty & Remarks)',
    extract: (state) => mapTypedRowsToDataset(state.soWholesaleYunaRecords ?? [], SO_WHOLESALE_COLUMNS),
  },
  {
    id: 'tpl-so-wholesale-gps',
    index: 10,
    name: 'SO WHOLESALE GPS',
    shortName: 'Template 10 · SO WHOLESALE GPS',
    aliases: [
      'so wholesale gps',
      'wholesale gps',
      'so ws gps',
      'template 10',
      'template kesepuluh',
      'template sepuluh',
      't10',
    ],
    description: 'Template 16 kolom laporan SO & DO Wholesale GPS (Brand, Customer, SO Number/Status/Date/Qty SO, DO Number/Status/Date/Qty Delivery & Remarks)',
    extract: (state) => mapTypedRowsToDataset(state.soWholesaleGpsRecords ?? [], SO_WHOLESALE_GPS_COLUMNS),
  },
  {
    id: 'tpl-so-gps',
    index: 11,
    name: 'SO GPS',
    shortName: 'Template 11 · SO GPS',
    aliases: [
      'so gps',
      'po report gps',
      'tabel so gps',
      'data so gps',
      'template 11',
      'template kesebelas',
      'template sebelas',
      't11',
    ],
    description: 'Template 13 kolom SO GPS (Document Number s/d BRAND, sinkron otomatis ke SO WHOLESALE GPS)',
    extract: (state) => mapTypedRowsToDataset(state.soGpsReportRecords ?? [], PO_REPORT_COLUMNS),
  },
  {
    id: 'tpl-report-all',
    index: 12,
    name: 'Report All',
    shortName: 'Template 12 · Report All',
    aliases: [
      'report all',
      'all report',
      'laporan gabungan',
      'semua laporan',
      'template 12',
      'template keduabelas',
      'template duabelas',
      't12',
    ],
    description:
      'Report All menampilkan baris dan kolom terkait setelah nomor diisi manual',
    extract: (state) =>
      mapTypedRowsToDataset(
        buildManualLookupReportAllRows(state, loadManualReportAllLookups()).filter(
          (row) => !row.id.startsWith('manual::')
        ),
        REPORT_ALL_COLUMNS
      ),
  },
  {
    id: 'tpl-report-all-open',
    index: 13,
    name: 'Report All Open',
    shortName: 'Template 13 · Report All Open',
    aliases: [
      'report all open',
      'report all status open',
      'laporan gabungan open',
      'semua laporan open',
      'template 13',
      'template ketigabelas',
      'template tigabelas',
      't13',
    ],
    description:
      'Duplikat Report All untuk baris Open setelah nomor diisi manual',
    extract: (state) =>
      mapTypedRowsToDataset(
        buildManualLookupReportAllRows(state, loadManualReportAllLookups(), {
          openOnly: true,
        }).filter((row) => !row.id.startsWith('manual::')),
        REPORT_ALL_COLUMNS
      ),
  },
];

export function loadCustomTemplates(): AiDataset[] {
  if (typeof window === 'undefined' || !window.localStorage) return [];
  try {
    const raw = window.localStorage.getItem(CUSTOM_TEMPLATES_STORAGE_KEY);
    if (!raw) return [];
    const parsed = JSON.parse(raw);
    if (!Array.isArray(parsed)) return [];
    return parsed.filter(
      (item): item is AiDataset =>
        item &&
        typeof item === 'object' &&
        typeof item.id === 'string' &&
        typeof item.name === 'string' &&
        Array.isArray(item.columns) &&
        Array.isArray(item.rows)
    );
  } catch {
    return [];
  }
}

export function saveCustomTemplates(templates: AiDataset[]): void {
  if (typeof window === 'undefined' || !window.localStorage) return;
  try {
    window.localStorage.setItem(CUSTOM_TEMPLATES_STORAGE_KEY, JSON.stringify(templates));
  } catch {
    // Ignore storage quota errors gracefully
  }
}

export function buildTemplateCatalog(
  appState: AppStatePayload,
  customTemplates: AiDataset[] = []
): {
  descriptors: AiTemplateDescriptor[];
  datasetsById: Map<string, AiDataset>;
} {
  const descriptors: AiTemplateDescriptor[] = [];
  const datasetsById = new Map<string, AiDataset>();

  for (const meta of BUILTIN_TEMPLATES) {
    const extracted = meta.extract(appState);
    const dataset: AiDataset = {
      id: meta.id,
      name: meta.name,
      description: meta.description,
      columns: extracted.columns,
      rows: extracted.rows,
      numericColumns: extracted.numericColumns,
      sourceType: 'app-template',
    };
    datasetsById.set(meta.id, dataset);
    descriptors.push({
      id: meta.id,
      index: meta.index,
      name: meta.name,
      shortName: meta.shortName,
      description: meta.description,
      columns: extracted.columns,
      rowCount: extracted.rows.length,
      sourceType: 'app-template',
    });
  }

  customTemplates.forEach((tpl, idx) => {
    const index = BUILTIN_TEMPLATES.length + idx + 1;
    const normalized: AiDataset = {
      ...tpl,
      sourceType: 'custom-template',
    };
    datasetsById.set(tpl.id, normalized);
    descriptors.push({
      id: tpl.id,
      index,
      name: tpl.name,
      shortName: `Template ${index} · ${tpl.name}`,
      description: tpl.description || 'Template hasil pekerjaan Asisten AI yang disimpan',
      columns: tpl.columns,
      rowCount: tpl.rows.length,
      sourceType: 'custom-template',
      createdAt: tpl.createdAt,
    });
  });

  return { descriptors, datasetsById };
}

function normalizeToken(value: string): string {
  return value.toLowerCase().replace(/[\s_\-/]+/g, ' ').trim();
}

export function resolveSourceDataset(
  ref: string,
  catalog: {
    descriptors: AiTemplateDescriptor[];
    datasetsById: Map<string, AiDataset>;
  },
  uploadedFiles: AiUploadedFile[],
  activeDataset?: AiDataset
): AiDataset | null {
  const cleaned = ref.trim();
  if (!cleaned) return null;

  if (cleaned === '__ACTIVE__' || normalizeToken(cleaned) === 'hasil sebelumnya') {
    return activeDataset ?? null;
  }

  // Exact template ID match
  const byId = catalog.datasetsById.get(cleaned);
  if (byId) return byId;

  // Uploaded file ID or filename match
  const normRef = normalizeToken(cleaned);
  for (const file of uploadedFiles) {
    if (
      file.id === cleaned ||
      file.dataset?.id === cleaned ||
      normalizeToken(file.name) === normRef ||
      normalizeToken(file.name.replace(/\.[^.]+$/, '')) === normRef
    ) {
      if (file.dataset) return file.dataset;
    }
  }

  // Match "file 1", "file 2", "file pertama", "file kedua"
  const fileNumMatch = normRef.match(
    /^file\s*(?:ke-?)?(1|2|3|4|5|pertama|kedua|ketiga|keempat|kelima)$/
  );
  if (fileNumMatch) {
    const mapWord: Record<string, number> = {
      '1': 1,
      pertama: 1,
      '2': 2,
      kedua: 2,
      '3': 3,
      ketiga: 3,
      '4': 4,
      keempat: 4,
      '5': 5,
      kelima: 5,
    };
    const fIdx = (mapWord[fileNumMatch[1]] ?? 1) - 1;
    const spreadsheetFiles = uploadedFiles.filter((f) => f.dataset);
    if (spreadsheetFiles[fIdx]?.dataset) {
      return spreadsheetFiles[fIdx].dataset!;
    }
  }

  // Numeric template index ("1", "template 1", "template pertama", etc.)
  const tplNumMatch = normRef.match(
    /^(?:template|tpl|tabel|sheet)?\s*(?:ke-?)?(1|2|3|4|5|6|7|8|9|10|11|12|13|14|pertama|kedua|ketiga|keempat|kelima|keenam|ketujuh|kedelapan|kesembilan|kesepuluh|kesebelas|keduabelas|satu|dua|tiga|empat|lima|enam|tujuh|delapan|sembilan|sepuluh|sebelas|duabelas)$/
  );
  if (tplNumMatch) {
    const wordToNum: Record<string, number> = {
      pertama: 1,
      satu: 1,
      kedua: 2,
      dua: 2,
      ketiga: 3,
      tiga: 3,
      keempat: 4,
      empat: 4,
      kelima: 5,
      lima: 5,
      keenam: 6,
      enam: 6,
      ketujuh: 7,
      tujuh: 7,
      kedelapan: 8,
      delapan: 8,
      kesembilan: 9,
      sembilan: 9,
      kesepuluh: 10,
      sepuluh: 10,
      kesebelas: 11,
      sebelas: 11,
      keduabelas: 12,
      duabelas: 12,
    };
    const idxNum = wordToNum[tplNumMatch[1]] ?? Number(tplNumMatch[1]);
    const desc = catalog.descriptors.find((d) => d.index === idxNum);
    if (desc) return catalog.datasetsById.get(desc.id) ?? null;
  }

  // Built-in aliases exact match
  for (const meta of BUILTIN_TEMPLATES) {
    if (meta.aliases.some((a) => normalizeToken(a) === normRef)) {
      return catalog.datasetsById.get(meta.id) ?? null;
    }
  }

  // Fuzzy name match across all descriptors (built-in + custom)
  const exactDesc = catalog.descriptors.find((d) => normalizeToken(d.name) === normRef);
  if (exactDesc) return catalog.datasetsById.get(exactDesc.id) ?? null;

  const partialDesc = catalog.descriptors.find(
    (d) =>
      normalizeToken(d.name).includes(normRef) ||
      normRef.includes(normalizeToken(d.name)) ||
      normalizeToken(d.shortName).includes(normRef)
  );
  if (partialDesc) return catalog.datasetsById.get(partialDesc.id) ?? null;

  // Fuzzy uploaded file match
  const partialFile = uploadedFiles.find(
    (f) => f.dataset && (normalizeToken(f.name).includes(normRef) || normRef.includes(normalizeToken(f.name)))
  );
  if (partialFile?.dataset) return partialFile.dataset;

  return null;
}

export function extractTemplateReferencesFromPrompt(
  prompt: string,
  catalog: {
    descriptors: AiTemplateDescriptor[];
    datasetsById: Map<string, AiDataset>;
  },
  uploadedFiles: AiUploadedFile[]
): string[] {
  const lower = prompt.toLowerCase();
  const found: string[] = [];
  const pushUnique = (id: string) => {
    if (!found.includes(id)) found.push(id);
  };

  // 1. Detect explicit numbered templates ("template 1 dan template 2", "template pertama dan kedua", "template 1 & 3")
  const wordToNum: Record<string, number> = {
    pertama: 1,
    satu: 1,
    kedua: 2,
    dua: 2,
    ketiga: 3,
    tiga: 3,
    keempat: 4,
    empat: 4,
    kelima: 5,
    lima: 5,
    keenam: 6,
    enam: 6,
    ketujuh: 7,
    tujuh: 7,
    kedelapan: 8,
    delapan: 8,
    kesembilan: 9,
    sembilan: 9,
    kesepuluh: 10,
    sepuluh: 10,
    kesebelas: 11,
    sebelas: 11,
    keduabelas: 12,
    duabelas: 12,
  };

  // Range / pair pattern like "template 1 dan 2" or "template pertama dan kedua"
  const pairRegex =
    /template\s+(?:ke-?)?(10|11|12|13|14|[1-9]|pertama|kedua|ketiga|keempat|kelima|keenam|ketujuh|kedelapan|kesembilan|kesepuluh|kesebelas|keduabelas|satu|dua|tiga|empat|lima|enam|tujuh|delapan|sembilan|sepuluh|sebelas|duabelas)(?:\s*(?:dan|&|,|dengan|sama|serta|\+)\s*(?:template\s*)?(?:ke-?)?(10|11|12|13|14|[1-9]|pertama|kedua|ketiga|keempat|kelima|keenam|ketujuh|kedelapan|kesembilan|kesepuluh|kesebelas|keduabelas|satu|dua|tiga|empat|lima|enam|tujuh|delapan|sembilan|sepuluh|sebelas|duabelas))+/gi;
  let pairMatch: RegExpExecArray | null;
  while ((pairMatch = pairRegex.exec(lower)) !== null) {
    const tokens = pairMatch[0].match(
      /\b(10|11|12|13|14|[1-9]|pertama|kedua|ketiga|keempat|kelima|keenam|ketujuh|kedelapan|kesembilan|kesepuluh|kesebelas|keduabelas|satu|dua|tiga|empat|lima|enam|tujuh|delapan|sembilan|sepuluh|sebelas|duabelas)\b/gi
    );
    if (tokens) {
      for (const tok of tokens) {
        const idx = wordToNum[tok.toLowerCase()] ?? Number(tok);
        const desc = catalog.descriptors.find((d) => d.index === idx);
        if (desc) pushUnique(desc.id);
      }
    }
  }

  // Single "template X"
  const singleTplRegex =
    /\btemplate\s+(?:ke-?)?(10|11|12|13|14|[1-9]|pertama|kedua|ketiga|keempat|kelima|keenam|ketujuh|kedelapan|kesembilan|kesepuluh|kesebelas|keduabelas|satu|dua|tiga|empat|lima|enam|tujuh|delapan|sembilan|sepuluh|sebelas|duabelas)\b/gi;
  let sMatch: RegExpExecArray | null;
  while ((sMatch = singleTplRegex.exec(lower)) !== null) {
    const tok = sMatch[1].toLowerCase();
    const idx = wordToNum[tok] ?? Number(tok);
    const desc = catalog.descriptors.find((d) => d.index === idx);
    if (desc) pushUnique(desc.id);
  }

  // 2. Detect uploaded file mentions ("kedua file", "file excel ini", or exact filename)
  const spreadsheetFiles = uploadedFiles.filter((f) => f.dataset);
  if (
    spreadsheetFiles.length >= 2 &&
    /\b(kedua file|dua file|file excel ini|file yang saya upload|file terlampir|semua file)\b/i.test(lower)
  ) {
    for (const f of spreadsheetFiles) {
      pushUnique(f.id);
    }
  } else if (
    spreadsheetFiles.length >= 1 &&
    /\b(file ini|file excel|file yang saya upload|file tersebut|file terlampir|upload)\b/i.test(lower)
  ) {
    for (const f of spreadsheetFiles) {
      pushUnique(f.id);
    }
  }

  for (const f of spreadsheetFiles) {
    const baseName = f.name.replace(/\.[^.]+$/, '').toLowerCase();
    if (lower.includes(f.name.toLowerCase()) || (baseName.length >= 3 && lower.includes(baseName))) {
      pushUnique(f.id);
    }
  }

  // 3. Detect built-in or custom template names (longest first so "ITR - TOut - TIn Report GPS" beats "ITR - TOut - TIn Report YUNA" and "ITR YUNA")
  const namedCandidates: Array<{ id: string; pattern: string }> = [
    { id: 'tpl-report-all-open', pattern: 'report all open' },
    { id: 'tpl-report-all-open', pattern: 'report all status open' },
    { id: 'tpl-report-all-open', pattern: 'laporan gabungan open' },
    { id: 'tpl-report-all', pattern: 'report all' },
    { id: 'tpl-report-all', pattern: 'all report' },
    { id: 'tpl-report-all', pattern: 'laporan gabungan' },
    { id: 'tpl-itr-report-gps', pattern: 'itr - tout - tin report gps' },
    { id: 'tpl-itr-report-gps', pattern: 'itr-tout-tin report gps' },
    { id: 'tpl-itr-report-gps', pattern: 'itr report gps' },
    { id: 'tpl-itr-report-gps', pattern: 'tout tin report gps' },
    { id: 'tpl-itr-report-gps', pattern: 'report gps' },
    { id: 'tpl-itr-report-gps', pattern: 'gps report' },
    { id: 'tpl-itr-report', pattern: 'itr - tout - tin report yuna' },
    { id: 'tpl-itr-report', pattern: 'itr-tout-tin report yuna' },
    { id: 'tpl-itr-report', pattern: 'itr report yuna' },
    { id: 'tpl-itr-report', pattern: 'report yuna' },
    { id: 'tpl-itr-report', pattern: 'itr - tout - tin report' },
    { id: 'tpl-itr-report', pattern: 'itr report' },
    { id: 'tpl-itr-report', pattern: 'tout tin report' },
    { id: 'tpl-itr-gps', pattern: 'itr gps' },
    { id: 'tpl-itr', pattern: 'itr yuna' },
    { id: 'tpl-so-wholesale-yuna', pattern: 'so wholesale yuna' },
    { id: 'tpl-so-wholesale-yuna', pattern: 'wholesale yuna' },
    { id: 'tpl-so-wholesale-yuna', pattern: 'so ws yuna' },
    { id: 'tpl-so-wholesale-gps', pattern: 'so wholesale gps' },
    { id: 'tpl-so-wholesale-gps', pattern: 'wholesale gps' },
    { id: 'tpl-so-wholesale-gps', pattern: 'so ws gps' },
    { id: 'tpl-so-gps', pattern: 'so gps' },
    { id: 'tpl-intercompany', pattern: 'intercompany report' },
    { id: 'tpl-intercompany', pattern: 'intercompany' },
    { id: 'tpl-so-itr-list', pattern: 'list of so / itr' },
    { id: 'tpl-so-itr-list', pattern: 'list of so' },
    { id: 'tpl-so-itr-list', pattern: 'list so' },
    { id: 'tpl-store-name', pattern: 'store name' },
    { id: 'tpl-store-name', pattern: 'master store' },
    { id: 'tpl-store-name', pattern: 'master warehouse' },
    ...catalog.descriptors
      .filter((d) => d.sourceType === 'custom-template')
      .map((d) => ({ id: d.id, pattern: d.name.toLowerCase() })),
  ];

  // Track consumed spans so "itr report" doesn't also trigger standalone "itr"
  let remainingLower = lower;
  for (const cand of namedCandidates) {
    if (cand.pattern.length >= 3 && remainingLower.includes(cand.pattern)) {
      pushUnique(cand.id);
      remainingLower = remainingLower.split(cand.pattern).join(' ');
    }
  }

  // Short exact-word names ('itr', 'so') only when referring to data/template
  if (/\b(template|tabel|data|gabungkan|bandingkan|dari|rekap)\s+itr\b|\bitr\s+(dan|&|dengan)\b/i.test(remainingLower)) {
    pushUnique('tpl-itr');
  }
  if (/\b(template|tabel|data|gabungkan|bandingkan|dari|rekap)\s+so\b|\bso\s+(dan|&|dengan)\b|\bso\s+yuna\b/i.test(remainingLower)) {
    pushUnique('tpl-so');
  }

  return found;
}
