import test from 'node:test';
import assert from 'node:assert/strict';
import ExcelJS from 'exceljs';
import { INITIAL_APP_STATE } from '../data/seedData';
import { buildTemplateCatalog } from './templateRegistry';
import { interpretCommandLocally } from './aiInterpreter';
import { executeCommandPlan } from './taskPlanner';
import { extractExcelStyleTemplate } from './fileProcessor';
import { buildExcelJsWorkbookBuffer } from './downloadManager';
import { buildInstructionPreview } from './previewEngine';
import { runSelfCheck } from './selfChecker';
import type { AiDataset, AiUploadedFile } from './types';

test('Exact Merge: "Gabungkan template 2 dan template 7" produces merged table with NO assumed recap, NO TOTAL, NO percentage, NO chart', () => {
  const catalog = buildTemplateCatalog(INITIAL_APP_STATE);
  const plan = interpretCommandLocally({
    prompt: 'Gabungkan template 2 dan template 7',
    selectedTemplateIds: [],
    catalog,
    uploadedFiles: [],
  });

  assert.equal(plan.steps.length, 1);
  assert.equal(plan.steps[0].action, 'merge_append');
  assert.equal(plan.outputSpec?.outputType, 'merged_excel');
  assert.equal(plan.outputSpec?.includeTotalRow, false);
  assert.equal(plan.outputSpec?.includeChart, false);

  const res = executeCommandPlan(plan, { catalog, uploadedFiles: [] });
  assert.equal(res.status, 'success');
  assert.ok(res.dataset);
  assert.equal(
    res.dataset.rows.length,
    INITIAL_APP_STATE.itrReportRecords.length + INITIAL_APP_STATE.itrReportGpsRecords.length
  );
  assert.equal(res.dataset.hasTotalRow, undefined);
  assert.equal(res.dataset.chart, undefined);
  assert.equal(res.dataset.columns.includes('Sumber Data'), false);
  assert.equal(res.dataset.columns.includes('Kontribusi (%)'), false);
  assert.equal(res.dataset.columns.includes('Jumlah Baris'), false);
  assert.equal(res.wordDocument, undefined);
});

test('Exact Custom Columns: "Buatkan tabel dengan kolom Brand, Total Qty, dan Persentase dari template 2" yields EXACTLY 3 columns in exact order', () => {
  const catalog = buildTemplateCatalog(INITIAL_APP_STATE);
  const plan = interpretCommandLocally({
    prompt: 'Buatkan tabel dengan kolom Brand, Total Qty, dan Persentase dari template 2',
    selectedTemplateIds: [],
    catalog,
    uploadedFiles: [],
  });

  assert.equal(plan.outputSpec?.outputType, 'custom_table');
  assert.equal(plan.outputSpec?.strictColumnMode, true);
  assert.deepEqual(plan.outputSpec?.requestedColumns, ['Brand', 'Total Qty', 'Persentase']);

  const res = executeCommandPlan(plan, { catalog, uploadedFiles: [] });
  assert.equal(res.status, 'success');
  assert.ok(res.dataset);
  // EXACTLY 3 columns in EXACT order — zero extra columns!
  assert.deepEqual(res.dataset.columns, ['Brand', 'Total Qty', 'Persentase']);
  assert.equal(res.dataset.hasTotalRow, false);
  assert.equal(res.dataset.chart, undefined);

  // Percentage values must be computed via live Excel formulas and sum to ~1.0 (100%)
  assert.ok(res.dataset.cellFormulas && res.dataset.cellFormulas['0:Persentase']?.includes('IFERROR'));
  const pctSum = res.dataset.rows.reduce((acc, r) => acc + Number(r['Persentase'] ?? 0), 0);
  assert.ok(Math.abs(pctSum - 1) < 0.001, `Expected percentage sum ~1.0, got ${pctSum}`);

  // Pre-delivery Self-Check compliance item must pass
  const colCheck = res.selfCheck?.checks.find((c) => c.id === 'chk-spec-columns');
  assert.equal(colCheck?.status, 'pass');
});

test('Exact Pivot Table: "Buat Pivot Table berdasarkan Brand dan jumlahkan Qty dari template 2" has NO unrequested Jumlah Baris, Kontribusi (%), or Chart', () => {
  const catalog = buildTemplateCatalog(INITIAL_APP_STATE);
  const plan = interpretCommandLocally({
    prompt: 'Buat Pivot Table berdasarkan Brand dan jumlahkan Qty dari template 2',
    selectedTemplateIds: [],
    catalog,
    uploadedFiles: [],
  });

  assert.equal(plan.outputSpec?.outputType, 'pivot_table');
  assert.equal(plan.outputSpec?.includeChart, false);
  assert.equal(plan.outputSpec?.includeRowCount, false);
  assert.equal(plan.outputSpec?.includePercentage, false);

  const res = executeCommandPlan(plan, { catalog, uploadedFiles: [] });
  assert.equal(res.status, 'success');
  assert.ok(res.dataset);
  assert.deepEqual(res.dataset.columns, ['Brand', 'SUM ITR Qty']);
  assert.equal(res.dataset.chart, undefined);
  const lastRow = res.dataset.rows[res.dataset.rows.length - 1];
  assert.equal(lastRow['Brand'], 'GRAND TOTAL');
});

test('Exact Comparison: "Bandingkan kedua file dan tampilkan perbedaan Qty" shows only differences with Selisih column', () => {
  const catalog = buildTemplateCatalog(INITIAL_APP_STATE);
  const uploadedFiles: AiUploadedFile[] = [
    {
      id: 'cmp-1',
      name: 'bulan_lalu.xlsx',
      extension: 'xlsx',
      sizeBytes: 500,
      kind: 'spreadsheet',
      uploadedAt: new Date().toISOString(),
      dataset: {
        id: 'ds-cmp1',
        name: 'bulan_lalu',
        columns: ['Kode Barang', 'Qty'],
        rows: [
          { 'Kode Barang': 'SKU-1', Qty: 50 },
          { 'Kode Barang': 'SKU-2', Qty: 20 },
        ],
        sourceType: 'uploaded-file',
      },
    },
    {
      id: 'cmp-2',
      name: 'bulan_ini.xlsx',
      extension: 'xlsx',
      sizeBytes: 500,
      kind: 'spreadsheet',
      uploadedAt: new Date().toISOString(),
      dataset: {
        id: 'ds-cmp2',
        name: 'bulan_ini',
        columns: ['Kode Barang', 'Qty'],
        rows: [
          { 'Kode Barang': 'SKU-1', Qty: 50 }, // identical -> excluded when onlyDifferences=true
          { 'Kode Barang': 'SKU-2', Qty: 35 }, // differs by -15
        ],
        sourceType: 'uploaded-file',
      },
    },
  ];

  const plan = interpretCommandLocally({
    prompt: 'Bandingkan kedua file dan tampilkan perbedaan Qty',
    selectedTemplateIds: [],
    catalog,
    uploadedFiles,
  });
  assert.equal(plan.outputSpec?.outputType, 'comparison');

  const res = executeCommandPlan(plan, { catalog, uploadedFiles });
  assert.ok(res.dataset);
  assert.equal(res.mismatchCount, 1);
  assert.equal(res.dataset.rows.length, 1);
  assert.equal(res.dataset.rows[0]['Kode Barang'], 'SKU-2');
  assert.equal(res.dataset.rows[0]['Selisih'], -15);
});

test('Exact Word Report: "Ubah data ini menjadi laporan Word dengan tabel dan kesimpulan" produces Word document with table and data-grounded Kesimpulan section', () => {
  const catalog = buildTemplateCatalog(INITIAL_APP_STATE);
  const activeDs: AiDataset = {
    id: 'ds-active',
    name: 'Data Penjualan',
    columns: ['Brand', 'Total Qty'],
    rows: [
      { Brand: 'HYDRO FLASK', 'Total Qty': 120 },
      { Brand: 'COLUMBIA', 'Total Qty': 45 },
      { Brand: 'KEEN', 'Total Qty': 35 },
    ],
    numericColumns: ['Total Qty'],
    sourceType: 'computed-result',
  };

  const plan = interpretCommandLocally({
    prompt: 'Ubah data ini menjadi laporan Word dengan tabel dan kesimpulan',
    selectedTemplateIds: [],
    catalog,
    uploadedFiles: [],
    activeDataset: activeDs,
  });

  assert.equal(plan.outputSpec?.outputType, 'word_report');
  assert.equal(plan.outputSpec?.includeConclusion, true);

  const res = executeCommandPlan(plan, { catalog, uploadedFiles: [], activeDataset: activeDs });
  assert.equal(res.status, 'success');
  assert.ok(res.wordDocument);
  assert.ok(res.wordDocument.table && res.wordDocument.table.rows.length === 3);

  const conclusionSection = res.wordDocument.sections.find((s) => /kesimpulan/i.test(s.heading ?? ''));
  assert.ok(conclusionSection, 'Word report must contain an explicit Kesimpulan section');
  const fullConclusionText = [
    ...conclusionSection.paragraphs,
    ...(conclusionSection.bullets ?? []),
  ].join(' ');
  assert.match(fullConclusionText, /HYDRO FLASK/i);
  assert.match(fullConclusionText, /200/); // 120 + 45 + 35 = 200
});

test('Uploaded Example Excel Replication: extracts style template (title banner, merge, header fill, font, widths, number format) and faithfully reproduces it in exported .xlsx', async () => {
  // 1. Build a real styled Example Excel workbook with ExcelJS
  const exampleWb = new ExcelJS.Workbook();
  const exWs = exampleWb.addWorksheet('Contoh Format');
  exWs.mergeCells('A1:C1');
  const titleCell = exWs.getCell('A1');
  titleCell.value = 'LAPORAN STOK PER BRAND - PT. YUNA ASIA';
  titleCell.font = { name: 'Georgia', size: 13, bold: true, color: { argb: 'FF1E3A8A' } };
  titleCell.alignment = { horizontal: 'center', vertical: 'middle' };
  exWs.getRow(1).height = 28;

  // Row 3 = Header row (with custom navy fill + Georgia font)
  const headerRow = exWs.getRow(3);
  headerRow.height = 24;
  ['Brand', 'Total Qty', 'Persentase'].forEach((h, i) => {
    const cell = headerRow.getCell(i + 1);
    cell.value = h;
    cell.font = { name: 'Georgia', size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1E3A8A' } };
    cell.alignment = { horizontal: i === 0 ? 'left' : 'right', vertical: 'middle' };
  });

  // Sample body row on row 4 with custom percent format
  const bodyRow = exWs.getRow(4);
  bodyRow.height = 21;
  bodyRow.getCell(1).value = 'CONTOH BRAND';
  bodyRow.getCell(2).value = 100;
  bodyRow.getCell(2).numFmt = '#,##0';
  bodyRow.getCell(3).value = 1;
  bodyRow.getCell(3).numFmt = '0.0%';

  exWs.getColumn(1).width = 28;
  exWs.getColumn(2).width = 16;
  exWs.getColumn(3).width = 15;

  const rawBuf = await exampleWb.xlsx.writeBuffer();
  const u8 = new Uint8Array(rawBuf as ArrayBufferLike);
  const exampleBuf = new ArrayBuffer(u8.byteLength);
  new Uint8Array(exampleBuf).set(u8);

  // 2. Extract style template using fileProcessor.ts
  const styleTpl = await extractExcelStyleTemplate(exampleBuf, 'contoh_laporan_brand.xlsx');
  assert.ok(styleTpl);
  assert.equal(styleTpl.headerRowNumber, 3);
  assert.deepEqual(styleTpl.columns, ['Brand', 'Total Qty', 'Persentase']);
  assert.equal(styleTpl.headerStyle?.fillColor, 'FF1E3A8A');
  assert.equal(styleTpl.headerStyle?.fontName, 'Georgia');
  assert.equal(styleTpl.titleRows?.length, 1);
  assert.ok(styleTpl.merges?.includes('A1:C1'));
  assert.equal(styleTpl.columnNumFmts?.['Persentase'], '0.0%');

  // 3. Execute natural Indonesian command: "Buat format Excel seperti contoh yang saya upload dari template 1"
  const catalog = buildTemplateCatalog(INITIAL_APP_STATE);
  const uploadedExample: AiUploadedFile = {
    id: 'ex-1',
    name: 'contoh_laporan_brand.xlsx',
    extension: 'xlsx',
    sizeBytes: exampleBuf.byteLength,
    kind: 'spreadsheet',
    uploadedAt: new Date().toISOString(),
    dataset: {
      id: 'ds-ex-1',
      name: 'contoh_laporan_brand',
      columns: styleTpl.columns,
      rows: [{ Brand: 'CONTOH BRAND', 'Total Qty': 100, Persentase: 1 }],
      sourceType: 'uploaded-file',
    },
    excelStyleTemplate: styleTpl,
  };

  const plan = interpretCommandLocally({
    prompt: 'Buat format Excel seperti contoh yang saya upload dari template 2',
    selectedTemplateIds: [],
    catalog,
    uploadedFiles: [uploadedExample],
  });

  assert.equal(plan.outputSpec?.outputType, 'example_format');
  assert.ok(plan.steps.some((s) => s.action === 'apply_example_format'));

  const res = executeCommandPlan(plan, { catalog, uploadedFiles: [uploadedExample] });
  assert.equal(res.status, 'success');
  assert.ok(res.dataset);
  assert.deepEqual(res.dataset.columns, ['Brand', 'Total Qty', 'Persentase']);
  assert.ok(res.dataset.exampleStyleTemplate);

  // 4. Export to real .xlsx binary and verify styles/merges/title/header/formulas survived!
  const outBuffer = await buildExcelJsWorkbookBuffer(res.dataset);
  const verifyWb = new ExcelJS.Workbook();
  await verifyWb.xlsx.load(outBuffer);
  const outWs = verifyWb.worksheets[0];

  assert.equal(outWs.getCell('A1').value, 'LAPORAN STOK PER BRAND - PT. YUNA ASIA');
  assert.equal(outWs.getCell('A3').value, 'Brand');
  assert.equal(outWs.getCell('B3').value, 'Total Qty');
  assert.equal(outWs.getCell('C3').value, 'Persentase');
  assert.equal(
    (outWs.getCell('A3').fill as ExcelJS.FillPattern | undefined)?.fgColor?.argb,
    'FF1E3A8A'
  );
  assert.equal(outWs.getCell('A3').font?.name, 'Georgia');
  assert.equal(outWs.getColumn(1).width, 28);

  // Verify percentage formula on row 4 (shifted from row 2 by +2 header offset!)
  const pctCellVal = outWs.getCell('C4').value as { formula?: string; result?: unknown };
  assert.ok(pctCellVal && typeof pctCellVal === 'object' && typeof pctCellVal.formula === 'string');
  assert.match(pctCellVal.formula!, /B4\/SUM\(\$B\$4:/);
});

test('Smart Clarification: triggers clarification when summing generic "Qty" across opposing Qty columns (Qty Masuk & Qty Keluar)', () => {
  const catalog = buildTemplateCatalog(INITIAL_APP_STATE);
  const uploadedFiles: AiUploadedFile[] = [
    {
      id: 'amb-1',
      name: 'mutasi_stok.xlsx',
      extension: 'xlsx',
      sizeBytes: 400,
      kind: 'spreadsheet',
      uploadedAt: new Date().toISOString(),
      dataset: {
        id: 'ds-amb1',
        name: 'mutasi_stok',
        columns: ['Brand', 'Qty Masuk', 'Qty Keluar'],
        rows: [
          { Brand: 'HYDRO FLASK', 'Qty Masuk': 50, 'Qty Keluar': 20 },
          { Brand: 'COLUMBIA', 'Qty Masuk': 30, 'Qty Keluar': 10 },
        ],
        numericColumns: ['Qty Masuk', 'Qty Keluar'],
        sourceType: 'uploaded-file',
      },
    },
  ];

  const plan = interpretCommandLocally({
    prompt: 'Jumlahkan Qty berdasarkan Brand dari file ini',
    selectedTemplateIds: [],
    catalog,
    uploadedFiles,
  });

  assert.ok(plan.clarification, 'Expected smart clarification for ambiguous Qty Masuk vs Qty Keluar');
  assert.match(plan.clarification.question, /Qty Masuk/i);
  assert.match(plan.clarification.question, /Qty Keluar/i);
  assert.ok(plan.clarification.options.length >= 3);

  // When user clicks an option (e.g., "Jumlahkan Qty Masuk berdasarkan Brand..."), it executes cleanly!
  const resolvedPlan = interpretCommandLocally({
    prompt: plan.clarification.options[0].command,
    selectedTemplateIds: [],
    catalog,
    uploadedFiles,
  });
  assert.equal(resolvedPlan.clarification, undefined);
  const res = executeCommandPlan(resolvedPlan, { catalog, uploadedFiles });
  assert.equal(res.status, 'success');
  assert.ok(res.dataset?.columns.some((c) => /Qty Masuk/i.test(c)));
});

test('Iterative 5-turn Follow-Up Context Retention modifies the SAME table in-place: Brand+Qty -> +Persentase -> Sort -> +Total -> Download Excel', () => {
  const catalog = buildTemplateCatalog(INITIAL_APP_STATE);

  // Turn 1: "Buat tabel berdasarkan Brand dan Qty dari template 2" -> EXACTLY 2 columns
  const p1 = interpretCommandLocally({
    prompt: 'Buat tabel berdasarkan Brand dan Qty dari template 2',
    selectedTemplateIds: [],
    catalog,
    uploadedFiles: [],
  });
  const r1 = executeCommandPlan(p1, { catalog, uploadedFiles: [] });
  assert.equal(r1.status, 'success');
  assert.ok(r1.dataset);
  assert.deepEqual(r1.dataset.columns, ['Brand', 'Qty']);
  assert.equal(r1.dataset.hasTotalRow, false);
  const brandCount = r1.dataset.rows.length;

  // Turn 2: "Tambahkan persentase" -> adds Persentase to SAME table (now 3 columns)
  const p2 = interpretCommandLocally({
    prompt: 'Tambahkan persentase',
    selectedTemplateIds: [],
    catalog,
    uploadedFiles: [],
    activeDataset: r1.dataset,
  });
  const r2 = executeCommandPlan(p2, { catalog, uploadedFiles: [], activeDataset: r1.dataset });
  assert.equal(r2.status, 'success');
  assert.ok(r2.dataset);
  assert.deepEqual(r2.dataset.columns, ['Brand', 'Qty', 'Persentase']);
  assert.equal(r2.dataset.rows.length, brandCount);

  // Turn 3: "Urutkan dari Qty terbesar" -> sorts SAME 3-column table descending
  const p3 = interpretCommandLocally({
    prompt: 'Urutkan dari Qty terbesar',
    selectedTemplateIds: [],
    catalog,
    uploadedFiles: [],
    activeDataset: r2.dataset,
  });
  const r3 = executeCommandPlan(p3, { catalog, uploadedFiles: [], activeDataset: r2.dataset });
  assert.equal(r3.status, 'success');
  assert.ok(r3.dataset);
  assert.deepEqual(r3.dataset.columns, ['Brand', 'Qty', 'Persentase']);
  assert.ok(Number(r3.dataset.rows[0]['Qty']) >= Number(r3.dataset.rows[1]['Qty']));

  // Turn 4: "Tambahkan total di bagian bawah" -> appends TOTAL row to SAME 3-column table
  const p4 = interpretCommandLocally({
    prompt: 'Tambahkan total di bagian bawah',
    selectedTemplateIds: [],
    catalog,
    uploadedFiles: [],
    activeDataset: r3.dataset,
  });
  const r4 = executeCommandPlan(p4, { catalog, uploadedFiles: [], activeDataset: r3.dataset });
  assert.equal(r4.status, 'success');
  assert.ok(r4.dataset);
  assert.deepEqual(r4.dataset.columns, ['Brand', 'Qty', 'Persentase']);
  assert.equal(r4.dataset.hasTotalRow, true);
  assert.equal(r4.dataset.rows.length, brandCount + 1);
  assert.equal(r4.dataset.rows[r4.dataset.rows.length - 1]['Brand'], 'TOTAL');

  // Turn 5: "Download Excel" -> exports exact active table (.xlsx) without altering columns
  const p5 = interpretCommandLocally({
    prompt: 'Download Excel',
    selectedTemplateIds: [],
    catalog,
    uploadedFiles: [],
    activeDataset: r4.dataset,
  });
  const r5 = executeCommandPlan(p5, { catalog, uploadedFiles: [], activeDataset: r4.dataset });
  assert.equal(r5.requestedExport, 'xlsx');
  assert.deepEqual(r5.dataset?.columns, ['Brand', 'Qty', 'Persentase']);
  assert.equal(r5.dataset?.hasTotalRow, true);
});

test('Pre-Delivery Compliance Self-Check strips unrequested charts and repairs stray columns to match AiOutputSpecification', () => {
  const strayDataset: AiDataset = {
    id: 'ds-stray',
    name: 'Stray Output',
    columns: ['Brand', 'Jumlah Baris', 'Total Qty', 'Kontribusi (%)'],
    rows: [
      { Brand: 'HYDRO FLASK', 'Jumlah Baris': 4, 'Total Qty': 100, 'Kontribusi (%)': 1 },
    ],
    numericColumns: ['Jumlah Baris', 'Total Qty', 'Kontribusi (%)'],
    chart: {
      type: 'bar',
      title: 'Unrequested Chart',
      labelColumn: 'Brand',
      valueColumn: 'Total Qty',
      data: [{ label: 'HYDRO FLASK', value: 100 }],
    },
    sourceType: 'computed-result',
  };

  const audited = runSelfCheck({
    dataset: strayDataset,
    outputSpec: {
      outputType: 'custom_table',
      requestedColumns: ['Brand', 'Total Qty'],
      strictColumnMode: true,
      includeChart: false,
      includeRowCount: false,
      includePercentage: false,
      includeTotalRow: false,
      includeConclusion: false,
      includeSourceColumn: false,
      originalPrompt: 'Buatkan tabel dengan kolom Brand dan Total Qty',
    },
    inputRowCount: 4,
    duplicateRemovedCount: 0,
    mismatchCount: 0,
    hadFilterOrDedup: false,
  });

  assert.ok(audited.repairedDataset);
  assert.deepEqual(audited.repairedDataset.columns, ['Brand', 'Total Qty']);
  assert.equal(audited.repairedDataset.chart, undefined);
  assert.ok(audited.report.checks.some((c) => c.id === 'chk-spec-no-extra-chart' && c.status === 'repaired'));
  assert.ok(audited.report.checks.some((c) => c.id === 'chk-spec-columns' && c.status === 'repaired'));
});

test('Flexible Original-File Fidelity: custom uploaded file preserves exact original columns on filter, aggregates ONLY requested columns without Kontribusi (%), and switches seamlessly back to original columns', () => {
  const catalog = buildTemplateCatalog(INITIAL_APP_STATE);
  const customFile: AiUploadedFile = {
    id: 'upload-sales-1',
    name: 'penjualan_cabang.csv',
    extension: 'csv',
    sizeBytes: 1200,
    kind: 'spreadsheet',
    uploadedAt: new Date().toISOString(),
    dataset: {
      id: 'ds-sales-1',
      name: 'penjualan_cabang',
      columns: ['No Nota', 'Tanggal', 'Wilayah', 'Customer', 'Produk', 'Qty', 'Omzet'],
      rows: [
        { 'No Nota': 'INV-01', Tanggal: '10.04.24', Wilayah: 'Jakarta', Customer: 'PT Maju', Produk: 'Sepatu A', Qty: 5, Omzet: 2500000 },
        { 'No Nota': 'INV-02', Tanggal: '11.04.24', Wilayah: 'Bandung', Customer: 'CV Jaya', Produk: 'Jaket B', Qty: 3, Omzet: 1800000 },
        { 'No Nota': 'INV-03', Tanggal: '12.04.24', Wilayah: 'Jakarta', Customer: 'PT Maju', Produk: 'Tas C', Qty: 2, Omzet: 1200000 },
        { 'No Nota': 'INV-04', Tanggal: '13.04.24', Wilayah: 'Jakarta', Customer: 'Toko Sinar', Produk: 'Sepatu A', Qty: 4, Omzet: 2000000 },
      ],
      numericColumns: ['Qty', 'Omzet'],
      sourceType: 'uploaded-file',
    },
  };

  // Even if stale activeDataset holds an old ITR result, uploading customFile prioritizes customFile!
  const staleItrResult: AiDataset = {
    id: 'res-old-itr',
    name: 'Rekap ITR',
    columns: ['Brand', 'Total ITR Qty', 'Total TO Qty', 'Total TIn Qty'],
    rows: [{ Brand: 'HYDRO FLASK', 'Total ITR Qty': 100, 'Total TO Qty': 80, 'Total TIn Qty': 50 }],
    numericColumns: ['Total ITR Qty', 'Total TO Qty', 'Total TIn Qty'],
    originSourceId: 'tpl-itr',
    sourceType: 'computed-result',
  };

  // 1. Row-level filter on custom column "Wilayah" -> MUST preserve ALL 7 original columns!
  const pFilter = interpretCommandLocally({
    prompt: 'Tampilkan hanya Wilayah Jakarta',
    selectedTemplateIds: [],
    catalog,
    uploadedFiles: [customFile],
    activeDataset: staleItrResult,
  });
  const rFilter = executeCommandPlan(pFilter, {
    catalog,
    uploadedFiles: [customFile],
    activeDataset: staleItrResult,
  });
  assert.equal(rFilter.status, 'success');
  assert.ok(rFilter.dataset);
  assert.deepEqual(rFilter.dataset.columns, [
    'No Nota',
    'Tanggal',
    'Wilayah',
    'Customer',
    'Produk',
    'Qty',
    'Omzet',
  ]);
  assert.equal(rFilter.dataset.rows.length, 3);
  assert.ok(rFilter.dataset.rows.every((r) => r['Wilayah'] === 'Jakarta'));
  assert.equal(rFilter.dataset.columns.includes('Kontribusi (%)'), false);

  // 2. Sum ONLY "Omzet" by "Customer" on the filtered data -> ONLY Customer & Total Omzet (NO Qty, NO Kontribusi (%))
  const pSum = interpretCommandLocally({
    prompt: 'Jumlahkan Omzet berdasarkan Customer',
    selectedTemplateIds: [],
    catalog,
    uploadedFiles: [customFile],
    activeDataset: rFilter.dataset,
  });
  const rSum = executeCommandPlan(pSum, {
    catalog,
    uploadedFiles: [customFile],
    activeDataset: rFilter.dataset,
  });
  assert.equal(rSum.status, 'success');
  assert.ok(rSum.dataset);
  assert.deepEqual(rSum.dataset.columns, ['Customer', 'Total Omzet']);
  assert.equal(rSum.dataset.rows.length, 2);
  assert.equal(rSum.dataset.rows[0]['Customer'], 'PT Maju');
  assert.equal(rSum.dataset.rows[0]['Total Omzet'], 3700000);
  assert.equal(rSum.dataset.columns.includes('Kontribusi (%)'), false);

  // 3. Switch to selecting original file columns ("Tampilkan kolom Wilayah, Customer, Produk, Omzet")
  //    MUST auto-recover intact original file columns via originSourceId (no blank columns!)
  const pProj = interpretCommandLocally({
    prompt: 'Tampilkan kolom Wilayah, Customer, Produk, Omzet',
    selectedTemplateIds: [],
    catalog,
    uploadedFiles: [customFile],
    activeDataset: rSum.dataset,
  });
  const rProj = executeCommandPlan(pProj, {
    catalog,
    uploadedFiles: [customFile],
    activeDataset: rSum.dataset,
  });
  assert.equal(rProj.status, 'success');
  assert.ok(rProj.dataset);
  assert.deepEqual(rProj.dataset.columns, ['Wilayah', 'Customer', 'Produk', 'Omzet']);
  assert.equal(rProj.dataset.rows.length, 4);
  assert.equal(rProj.dataset.rows[0]['Produk'], 'Sepatu A');

  // 4. Recap WITHOUT asking for percentage -> MUST NOT inject Kontribusi (%) or bottom TOTAL!
  const pRecap = interpretCommandLocally({
    prompt: 'Rekap Omzet berdasarkan Wilayah',
    selectedTemplateIds: [],
    catalog,
    uploadedFiles: [customFile],
  });
  const rRecap = executeCommandPlan(pRecap, {
    catalog,
    uploadedFiles: [customFile],
  });
  assert.equal(rRecap.status, 'success');
  assert.ok(rRecap.dataset);
  assert.deepEqual(rRecap.dataset.columns, ['Wilayah', 'Total Omzet']);
  assert.equal(rRecap.dataset.columns.includes('Kontribusi (%)'), false);
  assert.equal(rRecap.dataset.hasTotalRow, undefined);

  // 5. Recap WITH explicit percentage request -> includes Kontribusi (%)
  const pRecapPct = interpretCommandLocally({
    prompt: 'Rekap Omzet berdasarkan Wilayah dengan persentase',
    selectedTemplateIds: [],
    catalog,
    uploadedFiles: [customFile],
  });
  const rRecapPct = executeCommandPlan(pRecapPct, {
    catalog,
    uploadedFiles: [customFile],
  });
  assert.equal(rRecapPct.status, 'success');
  assert.ok(rRecapPct.dataset);
  assert.deepEqual(rRecapPct.dataset.columns, ['Wilayah', 'Total Omzet', 'Kontribusi (%)']);
});

test('Multi-Sheet Checked Templates: "buatkan hasil dari pilihan yang di centang menjadi satu file namun masing masing sheet" exports 3 exact worksheets (including 0-row SO) into 1 real .xlsx file', async () => {
  const catalog = buildTemplateCatalog(INITIAL_APP_STATE);
  const selectedIds = ['tpl-itr', 'tpl-itr-report', 'tpl-so'];

  const plan = interpretCommandLocally({
    prompt: 'buatkan hasil dari pilihan yang di centang menjadi satu file namun masing masing sheet',
    selectedTemplateIds: selectedIds,
    catalog,
    uploadedFiles: [],
  });

  assert.equal(plan.steps.length, 1);
  assert.equal(plan.steps[0].action, 'combine_sheets');
  assert.deepEqual(plan.steps[0].sources, selectedIds);
  assert.equal(plan.outputSpec?.outputType, 'multi_sheet_excel');

  // Preview card lists all 3 sheets with exact row/column counts
  const preview = buildInstructionPreview({
    plan,
    originalPrompt: 'buatkan hasil dari pilihan yang di centang menjadi satu file namun masing masing sheet',
    selectedTemplateIds: selectedIds,
    execCtx: { catalog, uploadedFiles: [] },
  });
  assert.equal(preview.outputStructure.kind, 'multi_sheet');
  assert.equal(preview.outputStructure.sheets?.length, 3);
  assert.deepEqual(
    preview.outputStructure.sheets?.map((s) => s.name),
    ['ITR YUNA', 'ITR - TOut - TIn Report YUNA', 'SO YUNA']
  );

  // Actual execution creates 1 workbook dataset with Sheet 1 = ITR YUNA and extraSheets = [ITR - TOut - TIn Report YUNA, SO YUNA]
  const res = executeCommandPlan(plan, { catalog, uploadedFiles: [] });
  assert.equal(res.status, 'success');
  assert.equal(res.selfCheck?.overallStatus, 'pass');
  assert.ok(res.dataset);
  assert.equal(res.dataset.primarySheetName, 'ITR YUNA');
  assert.equal(res.dataset.extraSheets?.length, 2);
  assert.equal(res.dataset.extraSheets?.[0].primarySheetName, 'ITR - TOut - TIn Report YUNA');
  assert.equal(res.dataset.extraSheets?.[1].primarySheetName, 'SO YUNA');

  const itrTpl = catalog.datasetsById.get('tpl-itr')!;
  const reportTpl = catalog.datasetsById.get('tpl-itr-report')!;
  const soTpl = catalog.datasetsById.get('tpl-so')!;

  assert.deepEqual(res.dataset.columns, itrTpl.columns);
  assert.equal(res.dataset.rows.length, itrTpl.rows.length);
  assert.deepEqual(res.dataset.extraSheets?.[0].columns, reportTpl.columns);
  assert.equal(res.dataset.extraSheets?.[0].rows.length, reportTpl.rows.length);
  assert.deepEqual(res.dataset.extraSheets?.[1].columns, soTpl.columns);
  assert.equal(res.dataset.extraSheets?.[1].rows.length, soTpl.rows.length);
  assert.equal(res.outputRowCount, itrTpl.rows.length + reportTpl.rows.length + soTpl.rows.length);

  // Build genuine .xlsx buffer and verify every worksheet name, header, and row count via ExcelJS
  const xlsxBuf = await buildExcelJsWorkbookBuffer(res.dataset);
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(xlsxBuf);

  assert.equal(wb.worksheets.length, 3);
  assert.deepEqual(
    wb.worksheets.map((ws) => ws.name),
    ['ITR YUNA', 'ITR - TOut - TIn Report YUNA', 'SO YUNA']
  );
  // Sheet 1 header & rows
  assert.equal(wb.worksheets[0].getRow(1).getCell(1).value, itrTpl.columns[0]);
  assert.equal(wb.worksheets[0].rowCount, 1 + itrTpl.rows.length);
  // Sheet 2 header & rows
  assert.equal(wb.worksheets[1].getRow(1).getCell(1).value, reportTpl.columns[0]);
  assert.equal(wb.worksheets[1].rowCount, 1 + reportTpl.rows.length);
  // Sheet 3 (SO) still preserves its full header row even if 0 rows!
  assert.equal(wb.worksheets[2].getRow(1).getCell(1).value, soTpl.columns[0]);
  assert.equal(wb.worksheets[2].rowCount, 1 + soTpl.rows.length);
});

test('Multi-Sheet Uploaded Files: combining 2 custom uploaded spreadsheets into 1 workbook keeps each file on its own sheet', async () => {
  const catalog = buildTemplateCatalog(INITIAL_APP_STATE);
  const fileA: AiUploadedFile = {
    id: 'upload-a',
    name: 'Stok_Jakarta.xlsx',
    extension: 'xlsx',
    sizeBytes: 900,
    kind: 'spreadsheet',
    uploadedAt: new Date().toISOString(),
    dataset: {
      id: 'ds-a',
      name: 'Stok_Jakarta',
      columns: ['SKU', 'Nama Barang', 'Stok'],
      rows: [
        { SKU: 'A-01', 'Nama Barang': 'Botol 1L', Stok: 40 },
        { SKU: 'A-02', 'Nama Barang': 'Jaket Outdoor', Stok: 15 },
      ],
      numericColumns: ['Stok'],
      sourceType: 'uploaded-file',
    },
  };
  const fileB: AiUploadedFile = {
    id: 'upload-b',
    name: 'Stok_Bandung.xlsx',
    extension: 'xlsx',
    sizeBytes: 850,
    kind: 'spreadsheet',
    uploadedAt: new Date().toISOString(),
    dataset: {
      id: 'ds-b',
      name: 'Stok_Bandung',
      columns: ['Kode', 'Produk', 'Qty', 'Lokasi'],
      rows: [{ Kode: 'B-01', Produk: 'Tas Gunung', Qty: 22, Lokasi: 'Gudang B' }],
      numericColumns: ['Qty'],
      sourceType: 'uploaded-file',
    },
  };

  const plan = interpretCommandLocally({
    prompt: 'Jadikan kedua file ini satu file Excel tapi masing-masing sheet',
    selectedTemplateIds: [],
    catalog,
    uploadedFiles: [fileA, fileB],
  });

  assert.equal(plan.steps[0].action, 'combine_sheets');
  const res = executeCommandPlan(plan, { catalog, uploadedFiles: [fileA, fileB] });
  assert.equal(res.status, 'success');
  assert.ok(res.dataset);

  const xlsxBuf = await buildExcelJsWorkbookBuffer(res.dataset);
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(xlsxBuf);
  assert.deepEqual(
    wb.worksheets.map((ws) => ws.name),
    ['Stok_Jakarta', 'Stok_Bandung']
  );
  assert.equal(wb.worksheets[0].rowCount, 3);
  assert.equal(wb.worksheets[1].rowCount, 2);
});

test('Status: Open saja filters ALL sheets in a multi-sheet workbook using actual Status columns (not Cancel columns) and allows re-filtering to Closed', () => {
  const catalog = buildTemplateCatalog(INITIAL_APP_STATE);

  // Build 2-sheet workbook: Template 2 (ITR - TOut - TIn Report YUNA) + Template 4 (Intercompany Report)
  const combinePlan = interpretCommandLocally({
    prompt: 'Buatkan hasil dari pilihan yang dicentang menjadi 1 file namun masing-masing sheet',
    selectedTemplateIds: ['tpl-itr-report', 'tpl-intercompany'],
    catalog,
    uploadedFiles: [],
  });
  const combinedRes = executeCommandPlan(combinePlan, { catalog, uploadedFiles: [] });
  assert.equal(combinedRes.status, 'success');
  assert.ok(combinedRes.dataset);
  assert.equal(combinedRes.dataset.extraSheets?.length, 1);
  assert.ok(
    combinedRes.suggestedFollowUps.some((f) => f.toLowerCase() === 'status: open saja'),
    'Expected Status: Open saja quick action on workbook with Status columns'
  );

  // 1. Filter "Status: Open saja" on the 2-sheet workbook
  const openPlan = interpretCommandLocally({
    prompt: 'Status: Open saja',
    selectedTemplateIds: [],
    catalog,
    uploadedFiles: [],
    activeDataset: combinedRes.dataset,
  });
  assert.ok(openPlan.steps.some((s) => s.action === 'filter_rows'));
  const openRes = executeCommandPlan(openPlan, {
    catalog,
    uploadedFiles: [],
    activeDataset: combinedRes.dataset,
  });

  assert.equal(openRes.status, 'success');
  assert.equal(openRes.selfCheck?.overallStatus, 'pass');
  assert.ok(openRes.dataset);
  assert.equal(openRes.dataset.primarySheetName, 'ITR - TOut - TIn Report YUNA');
  assert.equal(openRes.dataset.extraSheets?.length, 1);
  assert.equal(openRes.dataset.extraSheets?.[0].primarySheetName, 'Intercompany Report');

  // Verify Sheet 1 filtered by ITR Status = Open (and NOT TO Status Cancel)
  const sheet1Orig = catalog.datasetsById.get('tpl-itr-report')!;
  const expectedOpenS1 = sheet1Orig.rows.filter(
    (r) => String(r['ITR Status'] ?? '').toLowerCase() === 'open'
  );
  assert.equal(openRes.dataset.rows.length, expectedOpenS1.length);
  assert.ok(openRes.dataset.rows.length > 0);
  assert.ok(openRes.dataset.rows.every((r) => String(r['ITR Status']).toLowerCase() === 'open'));

  // Verify Sheet 2 filtered by PO Status = Open (and NOT PO Status Cancel)
  const sheet2Orig = catalog.datasetsById.get('tpl-intercompany')!;
  const expectedOpenS2 = sheet2Orig.rows.filter(
    (r) => String(r['PO Status'] ?? '').toLowerCase() === 'open'
  );
  assert.equal(openRes.dataset.extraSheets?.[0].rows.length, expectedOpenS2.length);
  assert.ok(
    (openRes.dataset.extraSheets?.[0].rows ?? []).every(
      (r) => String(r['PO Status']).toLowerCase() === 'open'
    )
  );

  // 2. Follow-up manual re-filter: "Status: Closed saja" must re-base BOTH sheets back to full original data!
  const closedPlan = interpretCommandLocally({
    prompt: 'Status: Closed saja',
    selectedTemplateIds: [],
    catalog,
    uploadedFiles: [],
    activeDataset: openRes.dataset,
  });
  const closedRes = executeCommandPlan(closedPlan, {
    catalog,
    uploadedFiles: [],
    activeDataset: openRes.dataset,
  });

  assert.equal(closedRes.status, 'success');
  assert.equal(closedRes.dataset?.extraSheets?.length, 1);
  const expectedClosedS1 = sheet1Orig.rows.filter(
    (r) => String(r['ITR Status'] ?? '').toLowerCase() === 'closed'
  );
  const expectedClosedS2 = sheet2Orig.rows.filter(
    (r) => String(r['PO Status'] ?? '').toLowerCase() === 'closed'
  );
  assert.equal(closedRes.dataset?.rows.length, expectedClosedS1.length);
  assert.equal(closedRes.dataset?.extraSheets?.[0].rows.length, expectedClosedS2.length);
  assert.ok(
    (closedRes.dataset?.rows ?? []).every((r) => String(r['ITR Status']).toLowerCase() === 'closed')
  );
  assert.ok(
    (closedRes.dataset?.extraSheets?.[0].rows ?? []).every(
      (r) => String(r['PO Status']).toLowerCase() === 'closed'
    )
  );
});

test('Custom manual Status option parses arbitrary text (e.g. "Status bertuliskan Pending Review saja") and avoids Cancel columns', () => {
  const catalog = buildTemplateCatalog(INITIAL_APP_STATE);
  const customFile: AiUploadedFile = {
    id: 'upload-status-custom',
    name: 'Monitoring_Order.xlsx',
    extension: 'xlsx',
    sizeBytes: 700,
    kind: 'spreadsheet',
    uploadedAt: new Date().toISOString(),
    dataset: {
      id: 'ds-status-custom',
      name: 'Monitoring_Order',
      columns: ['Order No', 'TO Status Cancel', 'Order Status', 'Qty'],
      rows: [
        { 'Order No': 'ORD-1', 'TO Status Cancel': 'N', 'Order Status': 'Open', Qty: 10 },
        { 'Order No': 'ORD-2', 'TO Status Cancel': 'N', 'Order Status': 'Pending Review', Qty: 25 },
        { 'Order No': 'ORD-3', 'TO Status Cancel': 'Y', 'Order Status': 'Closed', Qty: 5 },
      ],
      numericColumns: ['Qty'],
      sourceType: 'uploaded-file',
    },
  };

  const plan = interpretCommandLocally({
    prompt: 'Status bertuliskan Pending Review saja',
    selectedTemplateIds: [],
    catalog,
    uploadedFiles: [customFile],
  });
  const filterStep = plan.steps.find((s) => s.action === 'filter_rows');
  assert.ok(filterStep?.filters && filterStep.filters.length > 0);
  assert.equal(filterStep.filters[0].column, 'Status');
  assert.equal(filterStep.filters[0].value, 'Pending Review');

  const res = executeCommandPlan(plan, { catalog, uploadedFiles: [customFile] });
  assert.equal(res.status, 'success');
  assert.equal(res.dataset?.rows.length, 1);
  assert.equal(res.dataset?.rows[0]['Order No'], 'ORD-2');
});

test('Template 7 ITR - TOut - TIn Report GPS resolves with exact 20 columns and 20 GPS rows in AI catalog', () => {
  const catalog = buildTemplateCatalog(INITIAL_APP_STATE);
  const gpsDescriptor = catalog.descriptors.find((t) => t.id === 'tpl-itr-report-gps');
  assert.ok(gpsDescriptor, 'Template 7 (tpl-itr-report-gps) harus terdaftar di katalog AI');
  assert.equal(gpsDescriptor.index, 7);
  assert.equal(gpsDescriptor.name, 'ITR - TOut - TIn Report GPS');
  assert.equal(gpsDescriptor.columns.length, 20);
  assert.equal(gpsDescriptor.columns[0], 'Brand');
  assert.equal(gpsDescriptor.columns[19], 'TO Remarks');
  assert.equal(gpsDescriptor.rowCount, 20);

  const gpsDataset = catalog.datasetsById.get('tpl-itr-report-gps');
  assert.ok(gpsDataset);
  assert.equal(gpsDataset.rows.length, 20);
  assert.equal(gpsDataset.rows[0]['Brand'], 'FITFLOP');
  assert.equal(gpsDataset.rows[0]['ITR Number'], '193300000');
  assert.equal(gpsDataset.rows[0]['From WH'], 'RTGDPPIM');
  assert.equal(gpsDataset.rows[0]['To WH'], 'GRG10001');
  assert.equal(gpsDataset.rows[0]['ITR Qty'], 126);
  assert.equal(gpsDataset.rows[19]['ITR Number'], '193300019');
  assert.equal(gpsDataset.rows[19]['TO Remarks'], 'FITFLOP KUNCIT - YELLOW 4');

  // Prompt referencing ITR - TOut - TIn Report GPS resolves specifically to Template 7 (not Template 2)
  const plan = interpretCommandLocally({
    prompt: 'Filter Brand COLUMBIA SPORTSWEAR dari ITR - TOut - TIn Report GPS',
    selectedTemplateIds: [],
    catalog,
    uploadedFiles: [],
  });
  assert.deepEqual(plan.steps[0]?.sources, ['tpl-itr-report-gps']);

  const res = executeCommandPlan(plan, { catalog, uploadedFiles: [] });
  assert.equal(res.status, 'success');
  assert.equal(res.dataset?.rows.length, 3);
  assert.ok(
    (res.dataset?.rows ?? []).every((r) => String(r['Brand']) === 'COLUMBIA SPORTSWEAR')
  );
});



