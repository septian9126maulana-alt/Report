export type AiEngineMode = 'local' | 'gemini-4-hydrogen' | 'gemini-3.5-flash-lite';

export type CellScalar = string | number;

export type ExcelNumberFormat = 'general' | 'number' | 'currency' | 'percent' | 'date';

export interface ExcelConditionalRule {
  id: string;
  column: string;
  operator: 'gt' | 'gte' | 'lt' | 'lte' | 'eq' | 'contains' | 'top_n' | 'color_scale';
  value?: string | number;
  style: 'positive' | 'warning' | 'danger' | 'accent';
  label: string;
}

export interface ExcelDataValidationRule {
  column: string;
  type: 'list' | 'whole' | 'decimal' | 'date';
  allowedValues?: string[];
  min?: number;
  max?: number;
  promptTitle?: string;
  promptMessage?: string;
}

export interface ExcelNamedRange {
  name: string;
  sheetName: string;
  ref: string; // e.g. "A2:A25"
  description?: string;
}

export interface ExcelFreezePanes {
  rows: number; // e.g. 1 freezes header row
  cols: number; // e.g. 1 freezes first column
}

export interface ExcelSheetProtection {
  enabled: boolean;
  allowSort?: boolean;
  allowAutoFilter?: boolean;
  note?: string;
}

export interface ExcelChartSpec {
  type: 'bar' | 'line' | 'pie';
  title: string;
  labelColumn: string;
  valueColumn: string;
  data: Array<{ label: string; value: number }>;
}

export interface FormulaCellEntry {
  sheetName: string;
  address: string; // e.g. "D2"
  rowIndex: number; // 0-based data row index
  colName: string;
  formula: string; // e.g. "=B2*C2"
  value: CellScalar;
  error?: string;
  precedents?: string[];
}

export interface FormulaAuditReport {
  totalFormulas: number;
  validFormulas: number;
  errorCount: number;
  repairedCount: number;
  unsupportedFunctions: Array<{ name: string; cell: string; alternative: string }>;
  entries: FormulaCellEntry[];
  summary: string;
}

export interface FormulaCompatibilityTestItem {
  category: string;
  functionName: string;
  status: 'supported' | 'custom_plugin' | 'unsupported';
  testFormula: string;
  expectedSummary: string;
  actualResult: string;
  passed: boolean;
  limitations: string;
  alternative: string;
}

export interface FormulaCompatibilityReport {
  engineName: string;
  totalNativeFunctions: number;
  totalPluginFunctions: number;
  testedCount: number;
  passedCount: number;
  unsupportedCount: number;
  generatedAt: string;
  items: FormulaCompatibilityTestItem[];
}

export type AiOutputType =
  | 'excel_table'
  | 'merged_excel'
  | 'multi_sheet_excel'
  | 'custom_table'
  | 'pivot_table'
  | 'recap'
  | 'comparison'
  | 'analysis'
  | 'chart'
  | 'word_document'
  | 'word_report'
  | 'official_letter'
  | 'pdf_document'
  | 'example_format'
  | 'formula_audit';

export interface AiOutputSpecification {
  outputType: AiOutputType;
  /** Exact ordered column names explicitly requested by user (e.g. ["Brand", "Total Qty", "Persentase"]) */
  requestedColumns?: string[];
  /** When true, output MUST contain ONLY requestedColumns (no extra columns added) */
  strictColumnMode: boolean;
  /** Only true when user explicitly requests percentage / kontribusi / % */
  includePercentage: boolean;
  /** Only true when user explicitly requests row count / jumlah baris / count / rekapitulasi */
  includeRowCount: boolean;
  /** Only true when user explicitly requests bottom total / grand total / rekapitulasi */
  includeTotalRow: boolean;
  /** Only true when user explicitly requests grafik / chart / diagram / visualisasi */
  includeChart: boolean;
  /** Only true when user explicitly requests kesimpulan / conclusion in Word report */
  includeConclusion: boolean;
  /** Only true when user explicitly requests Sumber Data provenance column on merge */
  includeSourceColumn: boolean;
  /** Uploaded file ID to mimic visually & structurally when user says "buat seperti contoh" */
  exampleFileId?: string;
  /** Requested downloadable file format */
  requestedFileFormat?: 'xlsx' | 'xls' | 'docx' | 'pdf';
  /** User's original prompt for pre-delivery compliance verification */
  originalPrompt: string;
}

export interface ExcelCellStyleMeta {
  fontName?: string;
  fontSize?: number;
  bold?: boolean;
  italic?: boolean;
  fontColor?: string; // ARGB hex e.g. "FF0F172A"
  fillColor?: string; // ARGB hex e.g. "FF1E3A8A"
  horizontal?: 'left' | 'center' | 'right';
  vertical?: 'top' | 'middle' | 'bottom';
  borderStyle?: 'thin' | 'medium' | 'double' | 'dotted' | 'dashed';
  borderColor?: string;
}

export interface ExcelStyleTemplate {
  sourceFileName: string;
  /** 1-based Excel row index where the table headers live (e.g. 1 if no title banner, 3 if rows 1-2 are title) */
  headerRowNumber: number;
  /** Optional title/banner rows above the header table copied from the example file */
  titleRows?: Array<{
    rowNumber: number;
    values: Array<CellScalar>;
    height?: number;
    style?: ExcelCellStyleMeta;
  }>;
  /** Merged cell ranges above/within the template (e.g. ["A1:D1"]) */
  merges?: string[];
  /** Exact column names in exact example order */
  columns: string[];
  /** Column widths copied from example */
  columnWidths?: Record<string, number>;
  /** Raw Excel number formats (e.g. "#,##0", "0.0%", "dd/mm/yyyy", '"Rp" #,##0') per column */
  columnNumFmts?: Record<string, string>;
  /** Horizontal alignment per column */
  columnAlignments?: Record<string, 'left' | 'center' | 'right'>;
  headerRowHeight?: number;
  bodyRowHeight?: number;
  headerStyle?: ExcelCellStyleMeta;
  bodyStyle?: ExcelCellStyleMeta;
  zebraFillColor?: string;
  totalRowStyle?: ExcelCellStyleMeta;
  hasTotalRow?: boolean;
  freezePanes?: ExcelFreezePanes;
}

export interface WordExampleTemplate {
  sourceFileName: string;
  title?: string;
  headings: string[];
  hasTable: boolean;
  rawTextPreview: string;
}

export interface AiDataset {
  id: string;
  name: string;
  description?: string;
  columns: string[];
  rows: Array<Record<string, CellScalar>>;
  sourceType: 'app-template' | 'custom-template' | 'uploaded-file' | 'computed-result';
  /** Optional formula metadata for Excel export (e.g. SUM row at bottom) */
  hasTotalRow?: boolean;
  numericColumns?: string[];
  createdAt?: string;
  /** Map of `"rowIndex:colName"` -> Excel formula string (e.g. `"0:Total Harga"` -> `"=B2*C2"`) */
  cellFormulas?: Record<string, string>;
  /** Column number/currency/percent/date formats */
  columnFormats?: Record<string, ExcelNumberFormat>;
  /** Workbook Named Ranges */
  namedRanges?: ExcelNamedRange[];
  /** Conditional formatting highlight rules */
  conditionalFormatting?: ExcelConditionalRule[];
  /** Excel cell Data Validation / Dropdown rules */
  dataValidations?: ExcelDataValidationRule[];
  /** Freeze header rows / leading columns */
  freezePanes?: ExcelFreezePanes;
  /** Excel Sheet Protection settings */
  sheetProtection?: ExcelSheetProtection;
  /** Format sheet as structured Microsoft Excel Table (with filter & banded rows) */
  asExcelTable?: boolean;
  /** Optional explicit Excel worksheet tab name for Sheet 1 when dataset.name holds the workbook title */
  primarySheetName?: string;
  /** Additional worksheets in the same workbook (e.g. Pivot Table, Ringkasan, Multi-sheet upload/export) */
  extraSheets?: AiDataset[];
  /** Optional chart visualization spec (ONLY attached when explicitly requested) */
  chart?: ExcelChartSpec;
  /** Formula audit & dependency tracking */
  formulaAudit?: FormulaAuditReport;
  /** Optional uploaded example style/layout template to replicate faithfully on .xlsx export */
  exampleStyleTemplate?: ExcelStyleTemplate;
  /** Original base template or uploaded file ID that this derived dataset came from */
  originSourceId?: string;
  /** Columns currently narrowed by filter_rows so same-column re-filtering can re-base to originSourceId */
  appliedFilterColumns?: string[];
}

export interface AiTemplateDescriptor {
  id: string;
  index: number; // 1-based template number (Template 1, Template 2, ...)
  name: string;
  shortName: string;
  description: string;
  columns: string[];
  rowCount: number;
  sourceType: 'app-template' | 'custom-template';
  createdAt?: string;
}

export interface AiFileUploadProgress {
  fileName: string;
  fileSize: number;
  loadedBytes: number;
  percent: number;
  rowsParsed: number;
  stage: 'reading' | 'parsing' | 'finalizing';
  speedMBps?: number;
  fileIndex: number;
  totalFiles: number;
}

export interface AiUploadedFile {
  id: string;
  name: string;
  extension: string;
  sizeBytes: number;
  kind: 'spreadsheet' | 'document';
  dataset?: AiDataset;
  rawText?: string;
  /** Extracted visual/structural template if user uploaded an example .xlsx file */
  excelStyleTemplate?: ExcelStyleTemplate;
  /** Extracted structure if user uploaded an example .docx file */
  wordExampleTemplate?: WordExampleTemplate;
  /** Total rows scanned across the entire source file (useful when streaming multi-GB files) */
  totalSourceRows?: number;
  /** True when the file exceeded the in-memory row cap and was streamed safely without OOM */
  isStreamSampled?: boolean;
  /** Human-readable note summarizing streaming / large-file ingestion */
  streamNote?: string;
  uploadedAt: string;
}

export type AiActionType =
  | 'select_source'
  | 'merge_append'
  | 'combine_sheets'
  | 'join_lookup'
  | 'group_sum'
  | 'build_custom_table'
  | 'project_columns'
  | 'exclude_columns'
  | 'add_percentage_column'
  | 'apply_example_format'
  | 'deduplicate'
  | 'compare_diff'
  | 'filter_rows'
  | 'exclude_inactive'
  | 'split_rows'
  | 'sort_rows'
  | 'add_total_row'
  | 'format_dates'
  | 'conditional_column'
  | 'recap_summary'
  | 'apply_formula_column'
  | 'audit_fix_formulas'
  | 'pivot_table'
  | 'text_to_columns'
  | 'flash_fill'
  | 'find_extreme'
  | 'workdays_calc'
  | 'configure_excel_features'
  | 'generate_chart'
  | 'formula_compatibility_test'
  | 'excel_to_word'
  | 'generate_report'
  | 'generate_letter'
  | 'update_word_doc'
  | 'fill_word_template'
  | 'export_file'
  | 'save_template'
  | 'save_format'
  | 'apply_saved_format'
  | 'verify_result'
  | 'inspect_templates';

export type FilterOperator =
  | 'eq'
  | 'neq'
  | 'gt'
  | 'gte'
  | 'lt'
  | 'lte'
  | 'contains'
  | 'not_contains'
  | 'is_empty'
  | 'is_not_empty';

export interface FilterCondition {
  column: string;
  operator: FilterOperator;
  value: string;
}

export interface ConditionalRule {
  column: string;
  operator: FilterOperator;
  value: string;
  resultLabel: string;
}

export interface AiPlanStep {
  action: AiActionType;
  label: string;
  /** References to template IDs, names, 1-based numbers ("1", "2"), uploaded file names, or "__ACTIVE__" */
  sources?: string[];
  /** Exact ordered columns requested by user for build_custom_table / project_columns */
  requestedColumns?: string[];
  /** Column names explicitly excluded by user (e.g. "Jangan masukkan kolom Nama Supplier") */
  excludedColumns?: string[];
  /** Explicit flags so engines NEVER add unrequested columns, totals, percentages, or charts */
  includeRowCount?: boolean;
  includePercentage?: boolean;
  includeTotalRow?: boolean;
  includeChart?: boolean;
  includeSourceColumn?: boolean;
  includeConclusion?: boolean;
  onlyDifferences?: boolean;
  /** Uploaded example file reference for apply_example_format */
  exampleFileId?: string;
  /** Group by / lookup / dedup / compare key column(s) */
  groupBy?: string[];
  /** Lookup or compare key column */
  keyColumn?: string;
  /** Secondary key column when names differ between source A and B */
  rightKeyColumn?: string;
  /** Target value column(s) for SUM / SUMIF / VLOOKUP / sort */
  valueColumns?: string[];
  /** Aggregation function */
  aggregation?: 'SUM' | 'SUMIF' | 'SUMIFS' | 'COUNTIF' | 'COUNTIFS' | 'AVG' | 'MAX' | 'MIN';
  /** Lookup mode */
  lookupMode?: 'VLOOKUP' | 'XLOOKUP' | 'INDEX_MATCH';
  /** Filter conditions (also used by SUMIF/SUMIFS/COUNTIF/COUNTIFS/split_rows) */
  filters?: FilterCondition[];
  /** Label for secondary split output (e.g. "Barang Tanpa Kode" or "Sisa Data") */
  splitSecondaryLabel?: string;
  /** Sort direction */
  sortDirection?: 'asc' | 'desc';
  /** Sort column */
  sortBy?: string;
  /** Conditional column output name & rules (IF / IFS) */
  outputColumn?: string;
  conditionalRules?: ConditionalRule[];
  defaultLabel?: string;
  /** Direct Excel formula template for row-fill (e.g. "=B{row}*C{row}" or "=NETWORKDAYS(A{row},B{row})") */
  formulaTemplate?: string;
  /** Repair broken formulas when auditing */
  autoRepairFormulas?: boolean;
  /** Pivot table row / col / value configuration */
  pivotRowColumn?: string;
  pivotColColumn?: string;
  pivotValueColumn?: string;
  pivotAgg?: 'SUM' | 'AVG' | 'COUNT' | 'MAX' | 'MIN';
  /** Text-to-Columns / Flash Fill parameters */
  sourceColumn?: string;
  delimiter?: string;
  flashFillPattern?: 'prefix' | 'suffix' | 'upper' | 'proper' | 'initials' | 'year' | 'digits';
  /** Highest / Lowest finder */
  extremeMode?: 'max' | 'min';
  extremeTopN?: number;
  /** Workdays calculation start/end date columns */
  startDateColumn?: string;
  endDateColumn?: string;
  /** Advanced Excel features config */
  conditionalFormatRule?: Omit<ExcelConditionalRule, 'id'>;
  dataValidationRule?: ExcelDataValidationRule;
  namedRangeName?: string;
  freezePanes?: ExcelFreezePanes;
  protectSheet?: boolean;
  asExcelTable?: boolean;
  numberFormat?: { column: string; format: ExcelNumberFormat };
  /** Chart parameters */
  chartType?: 'bar' | 'line' | 'pie';
  chartTitle?: string;
  /** Word / letter generation parameters */
  docTitle?: string;
  docRecipient?: string;
  docSubject?: string;
  docSender?: string;
  docBodyNotes?: string;
  templateVariables?: Record<string, string>;
  /** Export / Save parameters */
  exportFormat?: 'xlsx' | 'xls' | 'docx' | 'pdf';
  saveTemplateName?: string;
  /** Date formatting target style (e.g. "long_id" -> "10 April 2019") */
  dateFormatStyle?:
    | 'long_id'
    | 'full_weekday_id'
    | 'short_id'
    | 'month_year_id'
    | 'month_only_id'
    | 'dmy_dot'
    | 'dmy_slash'
    | 'iso';
  /** Persistent workflow format name */
  formatName?: string;
}

export interface AiClarificationPrompt {
  question: string;
  reason: string;
  options: Array<{ label: string; command: string }>;
}

export interface AiCommandPlan {
  intentSummary: string;
  engineUsed: 'local' | 'gemini-4-hydrogen' | 'gemini-3.5-flash-lite';
  /** Unified Output Specification derived directly from the user's prompt */
  outputSpec?: AiOutputSpecification;
  steps: AiPlanStep[];
  suggestedFollowUps?: string[];
  warnings?: string[];
  clarification?: AiClarificationPrompt;
}

export interface AiPreviewSourceItem {
  id: string;
  name: string;
  kind: 'template' | 'uploaded' | 'active';
  rowCount: number;
  columnCount: number;
}

export interface AiPreviewOutputStructure {
  kind: 'table' | 'multi_sheet' | 'pivot' | 'word' | 'example_excel' | 'comparison' | 'chart';
  title: string;
  columns?: string[];
  excludedColumns?: string[];
  estimatedRows?: number;
  hasTotalRow?: boolean;
  sheets?: Array<{
    name: string;
    rowCount: number;
    columnCount: number;
    columns: string[];
  }>;
  wordSections?: string[];
  exampleFileName?: string;
  exampleHighlights?: string[];
}

export interface AiInstructionPreview {
  id: string;
  revision: number;
  status: 'pending' | 'approved' | 'superseded' | 'cancelled';
  originalPrompt: string;
  revisionHistory: string[];
  /** Real executable plan that runs verbatim upon approval */
  plan: AiCommandPlan;
  /** Snapshot of user-selected template IDs at preview creation time */
  selectedTemplateIds: string[];
  /** 1. Tujuan pekerjaan */
  objective: string;
  /** 2. File atau template yang akan digunakan */
  sources: AiPreviewSourceItem[];
  /** 3. Langkah pengolahan */
  processingSteps: string[];
  /** 4. Struktur kolom atau dokumen hasil */
  outputStructure: AiPreviewOutputStructure;
  /** 5. Rumus atau metode yang akan digunakan */
  formulasAndMethods: string[];
  /** 6. Format file hasil */
  outputFormat: string;
  /** 7. Ketentuan khusus dari pengguna */
  specialRules: string[];
  /** Warnings discovered during dry-run preview inspection */
  warnings?: string[];
  createdAt: string;
}

export interface AiWordSection {
  heading?: string;
  paragraphs: string[];
  bullets?: string[];
}

export interface AiWordDocument {
  id: string;
  kind: 'letter' | 'report' | 'converted-table' | 'filled-template';
  title: string;
  subtitle?: string;
  docNumber?: string;
  dateText: string;
  companyName: string;
  companyAddress?: string;
  recipient?: string;
  subject?: string;
  senderName?: string;
  senderRole?: string;
  summaryHighlights?: Array<{ label: string; value: string }>;
  sections: AiWordSection[];
  table?: {
    columns: string[];
    rows: Array<Record<string, CellScalar>>;
    hasTotalRow?: boolean;
  };
  createdAt: string;
}

export interface AiStepLog {
  stepNumber: number;
  action: AiActionType;
  label: string;
  detail: string;
  status: 'done' | 'warning' | 'error';
}

export interface ColumnMatchReportItem {
  sourceName: string;
  originalColumn: string;
  canonicalColumn: string;
  confidence: 'exact' | 'semantic' | 'learned';
}

export interface SelfCheckItem {
  id: string;
  category: 'excel' | 'word' | 'integrity' | 'compliance';
  label: string;
  status: 'pass' | 'warning' | 'repaired';
  detail: string;
}

export interface SelfCheckReport {
  overallStatus: 'pass' | 'warning';
  checkedAt: string;
  summary: string;
  checks: SelfCheckItem[];
}

export interface AiExecutionResult {
  id: string;
  status: 'success' | 'partial' | 'error';
  summary: string;
  engineUsed: 'local' | 'gemini-4-hydrogen' | 'gemini-3.5-flash-lite';
  /** Unified output specification that governed this execution */
  outputSpec?: AiOutputSpecification;
  stepLogs: AiStepLog[];
  processedRowCount: number;
  outputRowCount: number;
  mismatchCount: number;
  mismatchDetails: string[];
  duplicateRemovedCount: number;
  dataset?: AiDataset;
  /** Optional separated dataset produced by split_rows (e.g. "Barang Tanpa Kode") */
  secondaryDataset?: AiDataset;
  wordDocument?: AiWordDocument;
  columnMappings?: ColumnMatchReportItem[];
  selfCheck?: SelfCheckReport;
  /** Live compatibility benchmark report across all 13 Excel function categories */
  compatibilityReport?: FormulaCompatibilityReport;
  /** Executed steps snapshot so user can save this workflow as a reusable Format */
  executedSteps?: AiPlanStep[];
  /** Original prompt that triggered this execution (used by Re-Process button) */
  sourcePrompt?: string;
  /** Notice if actual execution differed from approved preview or hit a warning */
  previewVarianceNote?: string;
  requestedExport?: 'xlsx' | 'xls' | 'docx' | 'pdf';
  requestedSaveTemplateName?: string;
  requestedSaveFormatName?: string;
  suggestedFollowUps: string[];
  createdAt: string;
}

export interface AiSavedWorkflowFormat {
  id: string;
  name: string;
  description: string;
  steps: AiPlanStep[];
  usageCount: number;
  createdAt: string;
  updatedAt: string;
}

export interface AiUserPreferenceRule {
  id: string;
  label: string;
  instruction: string;
  category: 'filter' | 'format' | 'mapping' | 'general';
  enabled: boolean;
  createdAt: string;
}

export interface AiLearnedPattern {
  id: string;
  signature: string;
  label: string;
  steps: AiPlanStep[];
  count: number;
  lastUsedAt: string;
}

export interface AiJobHistoryEntry {
  id: string;
  prompt: string;
  summary: string;
  status: 'success' | 'partial' | 'error';
  processedRows: number;
  outputRows: number;
  timestamp: string;
}

export interface AiPersistentMemory {
  version: number;
  savedFormats: AiSavedWorkflowFormat[];
  preferences: AiUserPreferenceRule[];
  learnedColumnAliases: Array<{ from: string; to: string; updatedAt: string }>;
  learnedPatterns: AiLearnedPattern[];
  jobHistory: AiJobHistoryEntry[];
}

export interface AiChatMessage {
  id: string;
  role: 'user' | 'assistant';
  content: string;
  timestamp: string;
  attachedTemplateIds?: string[];
  attachedFileNames?: string[];
  result?: AiExecutionResult;
  clarification?: AiClarificationPrompt;
  preview?: AiInstructionPreview;
  errorDetail?: string;
}

export interface AiChatThread {
  id: string;
  title: string;
  updatedAt: string;
  messages: AiChatMessage[];
  activeDataset?: AiDataset;
  activeDocument?: AiWordDocument;
  /** Session memory history stack for Undo / change tracking */
  resultHistory?: AiExecutionResult[];
}
