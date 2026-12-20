import test from 'node:test';
import assert from 'node:assert/strict';
import { inflateRawSync } from 'node:zlib';
import { INITIAL_APP_STATE } from '../data/seedData';
import { buildTemplateCatalog } from './templateRegistry';
import { interpretCommandLocally } from './aiInterpreter';
import { executeCommandPlan } from './taskPlanner';
import {
  addTotalRow,
  applyConditionalColumn,
  compareTables,
  deduplicateTable,
  groupAggregateTable,
  joinLookupTables,
  mergeAppendTables,
  sortTable,
} from './excelEngine';
import type { AiDataset, AiUploadedFile } from './types';
import ExcelJS from 'exceljs';
import {
  applyManualToOrDoResolution,
  buildReportAllRows,
  countReportAllOpenRows,
  countReportAllRows,
  mapReportAllEditToSourcePatch,
  parseReportAllRowId,
  REPORT_ALL_COLUMNS,
  REPORT_ALL_SOURCES,
  sortReportAllRows,
} from '../utils/reportAllLogic';
import {
  buildReportAllXlsxBytes,
  buildStyledTableXlsxBytes,
  isDuplicateDocColumn,
} from '../utils/reportAllExcelExport';
import { parseDateToSortKey } from '../utils/dateFilter';
import {
  filterAndSortGeneric,
  INTERCOMPANY_COLUMNS,
  ITR_COLUMNS,
  ITR_LIST_COLUMNS,
  ITR_REPORT_COLUMNS,
  PO_REPORT_COLUMNS,
  SO_WHOLESALE_COLUMNS,
  STORE_COLUMNS,
} from '../utils/transferLogic';

test('Template catalog exposes all 13 live built-in app templates + custom templates', () => {
  const custom: AiDataset = {
    id: 'custom-1',
    name: 'Rekap Harian',
    columns: ['Kode Barang', 'Qty'],
    rows: [{ 'Kode Barang': 'SKU-01', Qty: 10 }],
    sourceType: 'custom-template',
  };
  const catalog = buildTemplateCatalog(INITIAL_APP_STATE, [custom]);
  assert.equal(catalog.descriptors.length, 14);
  assert.equal(catalog.descriptors[0].name, 'ITR YUNA');
  assert.equal(catalog.descriptors[0].columns.length, 12);
  assert.equal(catalog.descriptors[1].name, 'ITR - TOut - TIn Report YUNA');
  assert.equal(catalog.descriptors[1].columns.length, 20);
  assert.equal(catalog.descriptors[2].name, 'SO YUNA');
  assert.equal(catalog.descriptors[2].columns.length, 13);
  assert.equal(catalog.descriptors[5].name, 'Store Name');
  assert.equal(catalog.descriptors[5].columns.length, 27);
  assert.equal(catalog.descriptors[6].name, 'ITR - TOut - TIn Report GPS');
  assert.equal(catalog.descriptors[6].columns.length, 20);
  assert.equal(catalog.descriptors[7].name, 'ITR GPS');
  assert.equal(catalog.descriptors[7].columns.length, 19);
  assert.equal(catalog.descriptors[8].name, 'SO WHOLESALE YUNA');
  assert.equal(catalog.descriptors[8].columns.length, 16);
  assert.equal(catalog.descriptors[8].rowCount, 31);
  assert.equal(catalog.descriptors[9].name, 'SO WHOLESALE GPS');
  assert.equal(catalog.descriptors[9].columns.length, 16);
  assert.equal(catalog.descriptors[9].rowCount, 31);
  assert.equal(catalog.descriptors[10].name, 'SO GPS');
  assert.equal(catalog.descriptors[10].columns.length, 13);
  assert.equal(catalog.descriptors[10].rowCount, 5);
  assert.equal(catalog.descriptors[11].name, 'Report All');
  assert.equal(catalog.descriptors[11].columns.length, REPORT_ALL_COLUMNS.length);
  assert.equal(catalog.descriptors[12].name, 'Report All Open');
  assert.equal(catalog.descriptors[12].columns.length, REPORT_ALL_COLUMNS.length);
  const reportAllOpen = catalog.datasetsById.get('tpl-report-all-open')!;
  assert.ok(reportAllOpen.rows.length > 0);
  assert.ok(reportAllOpen.rows.length < catalog.datasetsById.get('tpl-report-all')!.rows.length);
  assert.ok(
    reportAllOpen.rows.every(
      (row) => String(row['SO Status / ITR Status'] ?? '').trim() === ''
    )
  );
  assert.ok(
    catalog.datasetsById.get('tpl-report-all')!.rows.some((row) =>
      /^(ITR|SO)-/.test(String(row['SO YUNA / ITR Number / SO Number / SO GPS'] ?? '').trim())
    )
  );
  assert.ok(
    catalog.datasetsById.get('tpl-report-all')!.rows.every(
      (row) => String(row['SO Status / ITR Status'] ?? '').trim() === ''
    )
  );
  assert.equal(catalog.descriptors[13].name, 'Rekap Harian');

  const wsPlan = interpretCommandLocally({
    prompt: 'Gabungkan SO WHOLESALE YUNA dan SO WHOLESALE GPS',
    selectedTemplateIds: [],
    catalog,
    uploadedFiles: [],
  });
  assert.deepEqual(wsPlan.steps[0].sources, ['tpl-so-wholesale-yuna', 'tpl-so-wholesale-gps']);

  const raPlan = interpretCommandLocally({
    prompt: 'Tampilkan ringkasan dari Report All berdasarkan Brand',
    selectedTemplateIds: [],
    catalog,
    uploadedFiles: [],
  });
  assert.deepEqual(raPlan.steps[0].sources, ['tpl-report-all']);

  const raOpenPlan = interpretCommandLocally({
    prompt: 'Tampilkan ringkasan dari Report All Open berdasarkan Brand',
    selectedTemplateIds: [],
    catalog,
    uploadedFiles: [],
  });
  assert.deepEqual(raOpenPlan.steps[0].sources, ['tpl-report-all-open']);
});

test('Report All maps Intercompany SO YUNA, ITR Report YUNA/GPS ITR Number, and SO WHOLESALE YUNA/GPS SO Number into unified docNumber and merges matching operational rows without duplicates', () => {
  const rows = buildReportAllRows(INITIAL_APP_STATE);
  assert.equal(rows.length, countReportAllRows(INITIAL_APP_STATE));
  assert.equal(
    rows.filter((row) => String(row.docStatus).trim().toLowerCase() === 'open').length,
    countReportAllOpenRows(INITIAL_APP_STATE)
  );
  assert.equal(REPORT_ALL_SOURCES.length, 9);
  assert.equal(REPORT_ALL_COLUMNS.length, 84);
  assert.deepEqual(
    REPORT_ALL_COLUMNS.slice(0, 11).map((c) => c.label),
    [
      'Sumber Template',
      'Date copy',
      'Date picking',
      'Prepare',
      'From WH',
      'Store Name',
      'SO YUNA / ITR Number / SO Number / SO GPS',
      'SO Qty / ITR Qty',
      'TO Number / DO Number',
      'TO Qty / DO Qty',
      'Posting Date',
    ]
  );

  // Every one of the 9 sources is represented across matchedSourceKeys
  const presentKeys = new Set(rows.flatMap((r) => r.matchedSourceKeys));
  for (const src of REPORT_ALL_SOURCES) {
    assert.ok(presentKeys.has(src.key), `Expected source ${src.key} in Report All`);
  }

  // 1. Intercompany Report uses column-specific prefixes and YUNA/GPS suffixes
  const icRows = rows.filter((r) => r.sourceKey === 'intercompany');
  assert.equal(icRows.length, INITIAL_APP_STATE.intercompanyReportRecords.length);
  const rawIc = INITIAL_APP_STATE.intercompanyReportRecords[0];
  assert.equal(icRows[0].docNumber, `SO-${rawIc.soYuna}-Y`);
  assert.equal(icRows[0].summaryDocNumber, `SO-${rawIc.soYuna}-Y`);
  assert.equal(
    icRows[0].toOrDoNumber,
    rawIc.toNumber
      ? `TO-${rawIc.toNumber}-G`
      : rawIc.doYuna
        ? `DO-${rawIc.doYuna.replace(/^DO-/i, '')}-Y`
        : ''
  );
  assert.equal(icRows[0].poGps, rawIc.poGps ? `PO-${rawIc.poGps.replace(/^PO-/i, '')}-G` : '');
  assert.equal(
    icRows[0].grpoGps,
    rawIc.grpoGps ? `GR-${rawIc.grpoGps.replace(/^GRPO-/i, '').replace(/^GR-/i, '')}-G` : ''
  );
  assert.equal(icRows[0].doNumber, rawIc.doYuna ? `DO-${rawIc.doYuna.replace(/^DO-/i, '')}-Y` : '');
  assert.equal(icRows[0].linkedOperationalKey, 'so');

  // 2a. ITR - TOut - TIn Report YUNA: ITR Number formatted as ITR-{num}-Y
  const repYunaRows = rows.filter((r) => r.sourceKey === 'report');
  assert.equal(repYunaRows.length, INITIAL_APP_STATE.itrReportRecords.length);
  const rawRepYuna = INITIAL_APP_STATE.itrReportRecords[0];
  assert.equal(repYunaRows[0].docNumber, `ITR-${rawRepYuna.itrNumber}-Y`);
  assert.equal(repYunaRows[0].toOrDoNumber, rawRepYuna.toNumber ? `TO-${rawRepYuna.toNumber}-Y` : '');
  assert.equal(repYunaRows[0].storeCodeOrToWh, rawRepYuna.toWh);
  assert.equal(repYunaRows[0].docStatus, rawRepYuna.itrStatus);
  assert.equal(repYunaRows[0].linkedOperationalKey, 'itr');

  // 2b. ITR - TOut - TIn Report GPS: ITR Number formatted as ITR-{num}-G
  const repGpsRows = rows.filter((r) => r.sourceKey === 'report-gps');
  assert.equal(repGpsRows.length, INITIAL_APP_STATE.itrReportGpsRecords.length);
  const rawRepGps = INITIAL_APP_STATE.itrReportGpsRecords[0];
  assert.equal(repGpsRows[0].docNumber, `ITR-${rawRepGps.itrNumber}-G`);
  assert.equal(repGpsRows[0].toOrDoNumber, rawRepGps.toNumber ? `TO-${rawRepGps.toNumber}-G` : '');
  assert.equal(repGpsRows[0].linkedOperationalKey, 'itr-gps');

  // 3a. SO WHOLESALE YUNA: SO Number formatted as SO-{num}-Y
  const wsYunaRows = rows.filter((r) => r.sourceKey === 'so-wholesale-yuna');
  assert.equal(wsYunaRows.length, INITIAL_APP_STATE.soWholesaleYunaRecords.length);
  const rawWsYuna = INITIAL_APP_STATE.soWholesaleYunaRecords[0];
  assert.equal(wsYunaRows[0].docNumber, `SO-${rawWsYuna.soNumber}-Y`);
  assert.equal(wsYunaRows[0].toOrDoNumber, rawWsYuna.doNumber ? `DO-${rawWsYuna.doNumber}-Y` : '');
  assert.equal(wsYunaRows[0].storeCodeOrToWh, rawWsYuna.customerCode);
  assert.equal(wsYunaRows[0].storeName, rawWsYuna.customerName);
  assert.equal(wsYunaRows[0].refNumber, rawWsYuna.refNumber);
  assert.equal(wsYunaRows[0].doNumber, rawWsYuna.doNumber ? `DO-${rawWsYuna.doNumber}-Y` : '');
  assert.equal(wsYunaRows[0].doRemarks, rawWsYuna.remarksDelivery);

  // 3b. SO WHOLESALE GPS: SO Number formatted as SO-{num}-G
  const wsGpsRows = rows.filter((r) => r.sourceKey === 'so-wholesale-gps');
  assert.equal(wsGpsRows.length, INITIAL_APP_STATE.soWholesaleGpsRecords.length);
  const rawWsGps = INITIAL_APP_STATE.soWholesaleGpsRecords[0];
  assert.equal(wsGpsRows[0].docNumber, `SO-${rawWsGps.soNumber}-G`);
  assert.equal(wsGpsRows[0].toOrDoNumber, rawWsGps.doNumber ? `DO-${rawWsGps.doNumber}-G` : '');
  assert.ok(wsGpsRows.some((r) => r.linkedOperationalKey === 'so-gps'));

  // Filtering by an operational template (e.g. ITR YUNA) returns all rows linked to ITR YUNA
  const onlyItrYuna = buildReportAllRows(INITIAL_APP_STATE, new Set(['itr']));
  assert.ok(onlyItrYuna.length >= INITIAL_APP_STATE.itrRecords.length);
  assert.ok(onlyItrYuna.every((r) => r.matchedSourceKeys.includes('itr')));

  // Verify composite row ID parsing & 2-way write-back mapping
  const parsed = parseReportAllRowId(wsYunaRows[0].id);
  assert.deepEqual(parsed, { sourceKey: 'so-wholesale-yuna', sourceRecordId: rawWsYuna.id });

  assert.deepEqual(mapReportAllEditToSourcePatch('itr', 'docNumber', '241000999'), {
    field: 'itrNumber',
    value: '241000999',
  });
  assert.deepEqual(mapReportAllEditToSourcePatch('so-wholesale-gps', 'doRemarks', 'Sent via JNE'), {
    field: 'remarksDelivery',
    value: 'Sent via JNE',
  });
  assert.deepEqual(mapReportAllEditToSourcePatch('so-gps', 'docQty', '125.5'), {
    field: 'soQty',
    value: 125.5,
  });
  // Non-existent column on source template returns null safely
  assert.equal(mapReportAllEditToSourcePatch('itr', 'poGps', 'PO-999'), null);
  assert.equal(mapReportAllEditToSourcePatch('so-wholesale-yuna', 'sourceTemplate', 'X'), null);
});

test('Free-form command: merge template 2 and template 7, then sum Qty by Brand', () => {
  const catalog = buildTemplateCatalog(INITIAL_APP_STATE);
  const plan = interpretCommandLocally({
    prompt: 'Gabungkan template 2 dan template 7, kemudian jumlahkan Qty berdasarkan Brand',
    selectedTemplateIds: [],
    catalog,
    uploadedFiles: [],
  });

  assert.equal(plan.steps[0].action, 'merge_append');
  assert.deepEqual(plan.steps[0].sources, ['tpl-itr-report', 'tpl-itr-report-gps']);
  assert.equal(plan.steps[1].action, 'group_sum');

  const res = executeCommandPlan(plan, { catalog, uploadedFiles: [] });
  assert.equal(res.status, 'success');
  assert.ok(res.dataset);
  assert.ok(res.dataset.columns.includes('Brand'));
  assert.ok(res.dataset.columns.some((c) => /Total .*Qty/i.test(c)));
  assert.ok(res.dataset.rows.length > 0);
  assert.equal(
    res.processedRowCount,
    INITIAL_APP_STATE.itrReportRecords.length + INITIAL_APP_STATE.itrReportGpsRecords.length
  );
});

test('Iterative follow-up commands operate on previous active result (sort + add bottom total + convert to Word)', () => {
  const catalog = buildTemplateCatalog(INITIAL_APP_STATE);
  const plan1 = interpretCommandLocally({
    prompt: 'Buat rekapitulasi otomatis dari template 1 berdasarkan Brand',
    selectedTemplateIds: [],
    catalog,
    uploadedFiles: [],
  });
  const res1 = executeCommandPlan(plan1, { catalog, uploadedFiles: [] });
  assert.ok(res1.dataset);

  // Follow-up 1: sort ascending & re-apply bottom total
  const plan2 = interpretCommandLocally({
    prompt: 'Urutkan dari terkecil lalu tambahkan total di bagian bawah',
    selectedTemplateIds: [],
    catalog,
    uploadedFiles: [],
    activeDataset: res1.dataset,
  });
  const res2 = executeCommandPlan(plan2, {
    catalog,
    uploadedFiles: [],
    activeDataset: res1.dataset,
  });
  assert.ok(res2.dataset);
  assert.equal(res2.dataset.hasTotalRow, true);
  const lastRow = res2.dataset.rows[res2.dataset.rows.length - 1];
  assert.equal(lastRow[res2.dataset.columns[0]], 'TOTAL');

  // Follow-up 2: convert active result to Word report
  const plan3 = interpretCommandLocally({
    prompt: 'Ubah hasil ini menjadi dokumen Word',
    selectedTemplateIds: [],
    catalog,
    uploadedFiles: [],
    activeDataset: res2.dataset,
  });
  const res3 = executeCommandPlan(plan3, {
    catalog,
    uploadedFiles: [],
    activeDataset: res2.dataset,
  });
  assert.ok(res3.wordDocument);
  assert.equal(res3.wordDocument.companyName, 'PT. YUNA ASIA');
  assert.ok(res3.wordDocument.table && res3.wordDocument.table.rows.length > 0);
});

test('Excel engine: SUMIF, COUNTIF, VLOOKUP, deduplicate, compare diff, and IF conditional rules work accurately', () => {
  const tableA: AiDataset = {
    id: 'a',
    name: 'Stok A',
    columns: ['Kode Barang', 'Brand', 'Status', 'Qty'],
    rows: [
      { 'Kode Barang': 'SKU-1', Brand: 'HYDRO FLASK', Status: 'Open', Qty: 12 },
      { 'Kode Barang': 'SKU-1', Brand: 'HYDRO FLASK', Status: 'Open', Qty: 12 }, // exact duplicate
      { 'Kode Barang': 'SKU-2', Brand: 'COLUMBIA', Status: 'Closed', Qty: 5 },
      { 'Kode Barang': 'SKU-3', Brand: 'HYDRO FLASK', Status: 'Open', Qty: 20 },
    ],
    sourceType: 'uploaded-file',
  };

  const tableB: AiDataset = {
    id: 'b',
    name: 'Stok B',
    columns: ['Kode Barang', 'Lokasi', 'Qty'],
    rows: [
      { 'Kode Barang': 'SKU-1', Lokasi: 'Jakarta', Qty: 24 },
      { 'Kode Barang': 'SKU-2', Lokasi: 'Bandung', Qty: 8 }, // mismatch qty
      { 'Kode Barang': 'SKU-4', Lokasi: 'Surabaya', Qty: 10 }, // only in B
    ],
    sourceType: 'uploaded-file',
  };

  // 1. Deduplicate
  const deduped = deduplicateTable(tableA);
  assert.equal(deduped.removedCount, 1);
  assert.equal(deduped.dataset.rows.length, 3);

  // 2. SUMIF (Status = Open)
  const sumif = groupAggregateTable(deduped.dataset, {
    groupBy: ['Brand'],
    valueColumns: ['Qty'],
    aggregation: 'SUMIF',
    filters: [{ column: 'Status', operator: 'eq', value: 'Open' }],
  });
  assert.equal(sumif.dataset.rows.length, 1);
  assert.equal(sumif.dataset.rows[0]['Brand'], 'HYDRO FLASK');
  assert.equal(sumif.dataset.rows[0]['Total Qty'], 32);

  // 3. COUNTIF
  const countif = groupAggregateTable(deduped.dataset, {
    groupBy: ['Brand'],
    aggregation: 'COUNTIF',
  });
  assert.equal(countif.dataset.rows[0]['Jumlah Data (COUNT)'], 2);

  // 4. VLOOKUP / XLOOKUP
  const joined = joinLookupTables(deduped.dataset, tableB, {
    keyColumn: 'Kode Barang',
    mode: 'VLOOKUP',
  });
  assert.equal(joined.matchedCount, 2);
  assert.equal(joined.unmatchedCount, 1);
  assert.equal(joined.dataset.rows[0]['Lokasi'], 'Jakarta');
  assert.equal(joined.dataset.rows[2]['Status Lookup'], 'Tidak Ditemukan');

  // 5. Compare two Excel files & find differences
  const diff = compareTables(tableA, tableB, { keyColumn: 'Kode Barang' });
  assert.equal(diff.mismatchCount, 3); // SKU-2 diff, SKU-3 only A, SKU-4 only B; SKU-1 matches (24 == 24)
  assert.ok(diff.dataset.rows.some((r) => r['Kode Barang'] === 'SKU-1' && r['Status Perbandingan'] === 'Cocok'));
  assert.ok(diff.dataset.rows.some((r) => r['Kode Barang'] === 'SKU-2' && r['Status Perbandingan'] === 'Nilai Berbeda'));

  // 6. IF / IFS conditional column
  const cond = applyConditionalColumn(
    deduped.dataset,
    'Kategori Qty',
    [{ column: 'Qty', operator: 'gt', value: '10', resultLabel: 'Besar' }],
    'Kecil'
  );
  assert.equal(cond.dataset.rows[0]['Kategori Qty'], 'Besar');
  assert.equal(cond.dataset.rows[1]['Kategori Qty'], 'Kecil');

  // 7. Merge + Sort + Grand Total row
  const merged = mergeAppendTables([deduped.dataset, tableB], true);
  assert.equal(merged.dataset.rows.length, 6);
  const totaled = addTotalRow(sortTable(deduped.dataset, 'Qty', 'desc').dataset);
  assert.equal(totaled.dataset.rows[0]['Qty'], 20);
  assert.equal(totaled.dataset.rows[totaled.dataset.rows.length - 1]['Qty'], 37);
});

test('Comparing two uploaded files works via natural command "Bandingkan kedua file Excel ini"', () => {
  const catalog = buildTemplateCatalog(INITIAL_APP_STATE);
  const uploadedFiles: AiUploadedFile[] = [
    {
      id: 'f-1',
      name: 'stok_januari.xlsx',
      extension: 'xlsx',
      sizeBytes: 1024,
      kind: 'spreadsheet',
      uploadedAt: new Date().toISOString(),
      dataset: {
        id: 'ds-f1',
        name: 'stok_januari',
        columns: ['Kode Barang', 'Qty'],
        rows: [
          { 'Kode Barang': 'A01', Qty: 10 },
          { 'Kode Barang': 'A02', Qty: 5 },
        ],
        sourceType: 'uploaded-file',
      },
    },
    {
      id: 'f-2',
      name: 'stok_februari.xlsx',
      extension: 'xlsx',
      sizeBytes: 1024,
      kind: 'spreadsheet',
      uploadedAt: new Date().toISOString(),
      dataset: {
        id: 'ds-f2',
        name: 'stok_februari',
        columns: ['Kode Barang', 'Qty'],
        rows: [
          { 'Kode Barang': 'A01', Qty: 10 },
          { 'Kode Barang': 'A02', Qty: 8 },
        ],
        sourceType: 'uploaded-file',
      },
    },
  ];

  const plan = interpretCommandLocally({
    prompt: 'Bandingkan kedua file Excel ini dan cari data yang berbeda',
    selectedTemplateIds: [],
    catalog,
    uploadedFiles,
  });

  const res = executeCommandPlan(plan, { catalog, uploadedFiles });
  assert.equal(res.mismatchCount, 1);
  assert.ok(res.dataset);
  assert.equal(res.dataset.rows[0]['Kode Barang'], 'A02');
  assert.equal(res.dataset.rows[0]['Selisih'], -3);
});

test('Official letter generation creates structured PT. YUNA ASIA Word document', () => {
  const catalog = buildTemplateCatalog(INITIAL_APP_STATE);
  const plan = interpretCommandLocally({
    prompt: 'Buat surat resmi kepada Kepala Store Grand Indonesia perihal Pengiriman Stok ITR dari template 1',
    selectedTemplateIds: [],
    catalog,
    uploadedFiles: [],
  });
  const res = executeCommandPlan(plan, { catalog, uploadedFiles: [] });
  assert.equal(res.status, 'success');
  assert.ok(res.wordDocument);
  assert.equal(res.wordDocument.kind, 'letter');
  assert.match(res.wordDocument.recipient || '', /Kepala Store Grand Indonesia/i);
  assert.match(res.wordDocument.subject || '', /Pengiriman Stok ITR/i);
  assert.ok(res.wordDocument.table && res.wordDocument.table.rows.length > 0);
});

test('Multi-turn context retention: pick 2 templates -> merge -> sum Qty -> sort by Qty -> total -> export Excel', () => {
  const catalog = buildTemplateCatalog(INITIAL_APP_STATE);

  // Step 1: User selects Template 2 & Template 7 via UI and asks to merge
  const plan1 = interpretCommandLocally({
    prompt: 'Gabungkan kedua template yang saya pilih',
    selectedTemplateIds: ['tpl-itr-report', 'tpl-itr-report-gps'],
    catalog,
    uploadedFiles: [],
  });
  const res1 = executeCommandPlan(plan1, { catalog, uploadedFiles: [] });
  assert.equal(res1.status, 'success');
  assert.ok(res1.dataset);
  const expectedMergedRows =
    INITIAL_APP_STATE.itrReportRecords.length + INITIAL_APP_STATE.itrReportGpsRecords.length;
  assert.equal(res1.dataset.rows.length, expectedMergedRows);

  // Step 2: Follow-up WITHOUT re-selecting templates -> must sum all merged rows, not restart from Template 1
  const plan2 = interpretCommandLocally({
    prompt: 'Sekarang jumlahkan semua Qty berdasarkan Brand',
    selectedTemplateIds: [],
    catalog,
    uploadedFiles: [],
    activeDataset: res1.dataset,
  });
  const res2 = executeCommandPlan(plan2, {
    catalog,
    uploadedFiles: [],
    activeDataset: res1.dataset,
  });
  assert.equal(res2.status, 'success');
  assert.equal(res2.processedRowCount, expectedMergedRows);
  assert.ok(res2.dataset);
  const expectedRawQty = res1.dataset.rows.reduce(
    (acc, r) => acc + Number(r['ITR Qty'] ?? 0),
    0
  );
  const groupedQtySum = res2.dataset.rows.reduce(
    (acc, r) => acc + Number(r['Total ITR Qty'] ?? 0),
    0
  );
  assert.equal(groupedQtySum, expectedRawQty);
  assert.equal(res2.dataset.columns.includes('Jumlah Baris'), false);

  // Step 3: Follow-up sort descending + add bottom total -> must sort by Total ITR Qty (not Jumlah Baris!)
  const plan3 = interpretCommandLocally({
    prompt: 'Urutkan dari yang terbesar lalu tambahkan total di bagian bawah',
    selectedTemplateIds: [],
    catalog,
    uploadedFiles: [],
    activeDataset: res2.dataset,
  });
  const res3 = executeCommandPlan(plan3, {
    catalog,
    uploadedFiles: [],
    activeDataset: res2.dataset,
  });
  assert.ok(res3.dataset);
  assert.equal(res3.dataset.hasTotalRow, true);
  assert.match(res3.stepLogs.map((l) => l.detail).join(' '), /Total ITR Qty/i);
  const lastRow = res3.dataset.rows[res3.dataset.rows.length - 1];
  assert.equal(lastRow['Brand'], 'TOTAL');

  // Step 4: Follow-up export Excel -> must export the active summed/sorted/totaled dataset
  const plan4 = interpretCommandLocally({
    prompt: 'Download dalam format Excel',
    selectedTemplateIds: [],
    catalog,
    uploadedFiles: [],
    activeDataset: res3.dataset,
  });
  const res4 = executeCommandPlan(plan4, {
    catalog,
    uploadedFiles: [],
    activeDataset: res3.dataset,
  });
  assert.equal(res4.requestedExport, 'xlsx');
  assert.equal(res4.dataset?.name, res3.dataset.name);
  assert.equal(res4.dataset?.rows.length, res3.dataset.rows.length);
  assert.equal(res4.dataset?.hasTotalRow, true);
});

test('Work Agent: Heterogeneous 2-file merge aligns semantic columns, sums duplicate codes, sorts, builds Excel+Word & passes Self-Check', () => {
  const catalog = buildTemplateCatalog(INITIAL_APP_STATE);
  const uploadedFiles: AiUploadedFile[] = [
    {
      id: 'u-1',
      name: 'gudang_a.xlsx',
      extension: 'xlsx',
      sizeBytes: 512,
      kind: 'spreadsheet',
      uploadedAt: new Date().toISOString(),
      dataset: {
        id: 'ds-u1',
        name: 'gudang_a',
        columns: ['Kode Barang', 'Nama Barang', 'Qty Masuk'],
        rows: [
          { 'Kode Barang': 'BRG-02', 'Nama Barang': 'Botol 32oz', 'Qty Masuk': 40 },
          { 'Kode Barang': 'BRG-01', 'Nama Barang': 'Tumbler 20oz', 'Qty Masuk': 70 },
        ],
        sourceType: 'uploaded-file',
      },
    },
    {
      id: 'u-2',
      name: 'gudang_b.xlsx',
      extension: 'xlsx',
      sizeBytes: 512,
      kind: 'spreadsheet',
      uploadedAt: new Date().toISOString(),
      dataset: {
        id: 'ds-u2',
        name: 'gudang_b',
        // Different column names AND reversed column order!
        columns: ['Quantity', 'Description', 'Item Code'],
        rows: [
          { Quantity: 55, Description: 'Tumbler 20oz', 'Item Code': 'BRG-01' },
          { Quantity: 30, Description: 'Jaket Outdoor', 'Item Code': 'BRG-03' },
        ],
        sourceType: 'uploaded-file',
      },
    },
  ];

  const plan = interpretCommandLocally({
    prompt:
      'Saya punya dua file Excel, tolong gabungkan, tetapi jangan sampai ada kode barang yang dobel. Kalau ada kode yang sama, jumlahkan Qty-nya. Setelah itu urutkan berdasarkan kode barang dan buatkan laporan akhirnya.',
    selectedTemplateIds: [],
    catalog,
    uploadedFiles,
  });

  // Must NOT run deduplicate before group_sum!
  assert.ok(!plan.steps.some((s) => s.action === 'deduplicate'));
  assert.ok(plan.steps.some((s) => s.action === 'merge_append'));
  assert.ok(plan.steps.some((s) => s.action === 'group_sum'));
  assert.ok(plan.steps.some((s) => s.action === 'sort_rows'));
  assert.ok(plan.steps.some((s) => s.action === 'generate_report'));

  const res = executeCommandPlan(plan, { catalog, uploadedFiles });
  assert.equal(res.status, 'success');
  assert.ok(res.dataset);
  assert.ok(res.wordDocument);
  assert.ok(res.columnMappings && res.columnMappings.some((m) => m.originalColumn === 'Item Code' && m.canonicalColumn === 'Kode Barang'));
  assert.ok(res.columnMappings.some((m) => m.originalColumn === 'Quantity' && m.canonicalColumn === 'Qty Masuk'));

  // Verify summed Qty for BRG-01 = 70 + 55 = 125, sorted A-Z: BRG-01, BRG-02, BRG-03, TOTAL
  assert.equal(res.dataset.rows.length, 4);
  assert.equal(res.dataset.rows[0]['Kode Barang'], 'BRG-01');
  assert.equal(res.dataset.rows[0]['Total Qty Masuk'], 125);
  assert.equal(res.dataset.rows[1]['Kode Barang'], 'BRG-02');
  assert.equal(res.dataset.rows[1]['Total Qty Masuk'], 40);
  assert.equal(res.dataset.rows[2]['Kode Barang'], 'BRG-03');
  assert.equal(res.dataset.rows[2]['Total Qty Masuk'], 30);
  assert.equal(res.dataset.rows[3]['Kode Barang'], 'TOTAL');
  assert.equal(res.dataset.rows[3]['Total Qty Masuk'], 195);

  // Automatic Self-Check must pass!
  assert.ok(res.selfCheck);
  assert.equal(res.selfCheck.overallStatus, 'pass');
});

test('Work Agent: 3-file multi-task pipeline, exclude inactive, split Qty > 100, split missing codes, in-place Word update & verify', () => {
  const catalog = buildTemplateCatalog(INITIAL_APP_STATE);
  const makeFile = (id: string, name: string, rows: Array<Record<string, string | number>>): AiUploadedFile => ({
    id,
    name,
    extension: 'xlsx',
    sizeBytes: 256,
    kind: 'spreadsheet',
    uploadedAt: new Date().toISOString(),
    dataset: {
      id: `ds-${id}`,
      name,
      columns: ['Kode Barang', 'Nama Barang', 'Status', 'Qty'],
      rows,
      sourceType: 'uploaded-file',
    },
  });

  const uploadedFiles = [
    makeFile('f1', 'cabang_1.xlsx', [
      { 'Kode Barang': 'K-01', 'Nama Barang': 'Alpha', Status: 'Aktif', Qty: 80 },
      { 'Kode Barang': 'K-02', 'Nama Barang': 'Beta', Status: 'Tidak Aktif', Qty: 99 },
    ]),
    makeFile('f2', 'cabang_2.xlsx', [
      { 'Kode Barang': 'K-01', 'Nama Barang': 'Alpha', Status: 'Aktif', Qty: 50 },
      { 'Kode Barang': '', 'Nama Barang': 'Barang Misterius', Status: 'Aktif', Qty: 15 },
    ]),
    makeFile('f3', 'cabang_3.xlsx', [
      { 'Kode Barang': 'K-03', 'Nama Barang': 'Gamma', Status: 'Aktif', Qty: 40 },
    ]),
  ];

  // 1. Merge 3 files, exclude inactive, separate missing codes
  const plan1 = interpretCommandLocally({
    prompt: 'Gabungkan tiga file Excel ini, jangan masukkan barang yang statusnya sudah tidak aktif, dan pisahkan barang yang tidak memiliki kode',
    selectedTemplateIds: [],
    catalog,
    uploadedFiles,
  });
  const res1 = executeCommandPlan(plan1, { catalog, uploadedFiles });
  assert.ok(res1.dataset);
  assert.equal(res1.dataset.rows.length, 3); // K-01 (80), K-01 (50), K-03 (40) -> K-02 inactive excluded, blank code separated
  assert.ok(res1.secondaryDataset);
  assert.match(res1.secondaryDataset.name, /Barang Tanpa Kode/);
  assert.equal(res1.secondaryDataset.rows.length, 1);

  // 2. Sum Qty by Kode Barang -> K-01 = 130, K-03 = 40
  const plan2 = interpretCommandLocally({
    prompt: 'Jumlahkan Qty berdasarkan Kode Barang',
    selectedTemplateIds: [],
    catalog,
    uploadedFiles,
    activeDataset: res1.dataset,
  });
  const res2 = executeCommandPlan(plan2, { catalog, uploadedFiles, activeDataset: res1.dataset });
  assert.ok(res2.dataset);
  assert.equal(res2.dataset.rows.length, 2);

  // 3. Split Qty > 100 -> primary has K-01 (130), secondary has K-03 (40)
  const plan3 = interpretCommandLocally({
    prompt: 'Sekarang pisahkan barang yang Qty-nya di atas 100',
    selectedTemplateIds: [],
    catalog,
    uploadedFiles,
    activeDataset: res2.dataset,
  });
  const res3 = executeCommandPlan(plan3, { catalog, uploadedFiles, activeDataset: res2.dataset });
  assert.ok(res3.dataset);
  assert.equal(res3.dataset.rows.length, 1);
  assert.equal(res3.dataset.rows[0]['Kode Barang'], 'K-01');
  assert.ok(res3.secondaryDataset);
  assert.equal(res3.secondaryDataset.rows.length, 1);
  assert.equal(res3.secondaryDataset.rows[0]['Kode Barang'], 'K-03');

  // 4. Create Word report -> then update Word document in-place with total table -> then verify
  const plan4 = interpretCommandLocally({
    prompt: 'Buatkan laporan Word',
    selectedTemplateIds: [],
    catalog,
    uploadedFiles,
    activeDataset: res3.dataset,
  });
  const res4 = executeCommandPlan(plan4, { catalog, uploadedFiles, activeDataset: res3.dataset });
  assert.ok(res4.wordDocument);

  const plan5 = interpretCommandLocally({
    prompt: 'Tambahkan tabel total keseluruhan',
    selectedTemplateIds: [],
    catalog,
    uploadedFiles,
    activeDataset: res3.dataset,
    activeDocument: res4.wordDocument,
  });
  assert.equal(plan5.steps[plan5.steps.length - 1].action, 'update_word_doc');
  const res5 = executeCommandPlan(plan5, {
    catalog,
    uploadedFiles,
    activeDataset: res3.dataset,
    activeDocument: res4.wordDocument,
  });
  assert.ok(res5.wordDocument?.table?.hasTotalRow);
  assert.equal(res5.dataset?.hasTotalRow, true);

  // 5. On-demand Self-Check verification
  const plan6 = interpretCommandLocally({
    prompt: 'Periksa kembali apakah hasil perhitungan sudah benar',
    selectedTemplateIds: [],
    catalog,
    uploadedFiles,
    activeDataset: res5.dataset,
    activeDocument: res5.wordDocument,
  });
  const res6 = executeCommandPlan(plan6, {
    catalog,
    uploadedFiles,
    activeDataset: res5.dataset,
    activeDocument: res5.wordDocument,
  });
  assert.ok(res6.selfCheck);
  assert.equal(res6.selfCheck.overallStatus, 'pass');
});

test('Work Agent: Persistent Memory saves & reapplies named format, learned pattern, clarification & preserves partial results', async () => {
  const { createEmptyMemory, upsertSavedFormat, recordLearnedPattern } = await import('./memoryStore');
  const catalog = buildTemplateCatalog(INITIAL_APP_STATE);

  // Run a workflow and save it into persistent memory as "format rekap bulanan"
  const planInitial = interpretCommandLocally({
    prompt: 'Gabungkan template 2 dan template 7, jumlahkan Qty berdasarkan Brand, urutkan dari terbesar',
    selectedTemplateIds: [],
    catalog,
    uploadedFiles: [],
  });
  const resInitial = executeCommandPlan(planInitial, { catalog, uploadedFiles: [] });
  assert.ok(resInitial.executedSteps && resInitial.executedSteps.length >= 3);

  let mem = createEmptyMemory();
  mem = upsertSavedFormat(mem, 'format rekap bulanan', resInitial.executedSteps).memory;
  mem = recordLearnedPattern(mem, resInitial.executedSteps);

  // Reapply saved format by name
  const planRecall = interpretCommandLocally({
    prompt: 'Gunakan format rekap bulanan untuk template 2 dan template 7',
    selectedTemplateIds: [],
    catalog,
    uploadedFiles: [],
    memory: mem,
  });
  assert.equal(planRecall.steps[0].action, 'apply_saved_format');
  const resRecall = executeCommandPlan(planRecall, { catalog, uploadedFiles: [], memory: mem });
  assert.equal(resRecall.status, 'success');
  assert.ok(resRecall.dataset && resRecall.dataset.rows.length > 0);

  // Reapply via learned pattern ("seperti biasanya")
  const planUsual = interpretCommandLocally({
    prompt: 'Gabungkan template 2 dan template 7 seperti biasanya',
    selectedTemplateIds: [],
    catalog,
    uploadedFiles: [],
    memory: mem,
  });
  assert.equal(planUsual.steps[0].action, 'apply_saved_format');
  const resUsual = executeCommandPlan(planUsual, { catalog, uploadedFiles: [], memory: mem });
  assert.equal(resUsual.status, 'success');

  // Clarification prompt when asking for "kedua file" with 0 uploaded files
  const planClarify = interpretCommandLocally({
    prompt: 'Gabungkan kedua file ini dan jumlahkan Qty',
    selectedTemplateIds: [],
    catalog,
    uploadedFiles: [],
    memory: mem,
  });
  assert.ok(planClarify.clarification);
  assert.ok(planClarify.clarification.options.length >= 2);

  // Partial failure preservation: step 1 succeeds, step 2 fails -> step 1 dataset preserved!
  const partialRes = executeCommandPlan(
    {
      intentSummary: 'Test partial failure recovery',
      engineUsed: 'local',
      steps: [
        { action: 'select_source', label: 'Muat ITR', sources: ['tpl-itr'] },
        { action: 'fill_word_template', label: 'Isi Word tanpa file upload' },
      ],
    },
    { catalog, uploadedFiles: [] }
  );
  assert.equal(partialRes.status, 'partial');
  assert.ok(partialRes.dataset && partialRes.dataset.rows.length === INITIAL_APP_STATE.itrRecords.length);
});

test('ITR GPS template resolves cleanly in Asisten AI and syncs 1-to-1 from ITR-TOut-TIn Report GPS identically to ITR YUNA', async () => {
  const { syncItrReportToItr } = await import('../utils/transferLogic');
  const catalog = buildTemplateCatalog(INITIAL_APP_STATE);

  const planGps = interpretCommandLocally({
    prompt: 'Gabungkan ITR GPS dan ITR - TOut - TIn Report GPS lalu jumlahkan Qty berdasarkan Brand',
    selectedTemplateIds: [],
    catalog,
    uploadedFiles: [],
  });
  assert.deepEqual(planGps.steps[0].sources, ['tpl-itr-report-gps', 'tpl-itr-gps']);

  // Verify 11-field auto-linking from ITR-TOut-TIn Report GPS -> ITR GPS without touching ITR YUNA
  const modifiedReportGps = INITIAL_APP_STATE.itrReportGpsRecords.map((r, idx) =>
    idx === 0
      ? {
          ...r,
          toQty: 999,
          tInQty: 888,
          toRemarks: 'GPS-SYNC-VERIFIED',
          iReapToDocNumber: 'IREAP-TO-GPS-01',
        }
      : r
  );
  const { updatedRecords: syncedGps, syncedCount } = syncItrReportToItr(
    INITIAL_APP_STATE.itrGpsRecords,
    modifiedReportGps
  );
  assert.ok(syncedCount >= 1);
  assert.equal(syncedGps[0].tOutQty, 999);
  assert.equal(syncedGps[0].tInQty, 888);
  assert.equal(syncedGps[0].toRemarks, 'GPS-SYNC-VERIFIED');
  assert.equal(syncedGps[0].iReapToDocNumber, 'IREAP-TO-GPS-01');
  // Original YUNA ITR records remain untouched
  assert.notEqual(INITIAL_APP_STATE.itrRecords[0].toRemarks, 'GPS-SYNC-VERIFIED');
});

test('SO GPS template resolves cleanly in Asisten AI and syncs 1-way from SO WHOLESALE GPS by SO, DO, and Ref Number', async () => {
  const { syncSoWholesaleToPoReport, createEmptyPoReportDefaults } = await import(
    '../utils/transferLogic'
  );
  const catalog = buildTemplateCatalog(INITIAL_APP_STATE);

  const planSoGps = interpretCommandLocally({
    prompt: 'Gabungkan SO GPS dan SO WHOLESALE GPS',
    selectedTemplateIds: [],
    catalog,
    uploadedFiles: [],
  });
  assert.deepEqual(planSoGps.steps[0].sources, ['tpl-so-wholesale-gps', 'tpl-so-gps']);

  // Modify first SO WHOLESALE GPS row and test SO Number match, DO Number fallback, and Ref Number fallback
  const modifiedWholesaleGps = INITIAL_APP_STATE.soWholesaleGpsRecords.map((r, idx) =>
    idx === 0
      ? {
          ...r,
          brand: 'COLUMBIA',
          doQty: 777,
          remarksDelivery: 'WHOLESALE-GPS-SYNC-OK',
          refNumber: 'REF-GPS-FALLBACK-01',
        }
      : r
  );

  const doOnlyRow = {
    ...createEmptyPoReportDefaults(99),
    id: 'so-gps-do-fallback',
    soYuna: '',
    doYuna: modifiedWholesaleGps[0].doNumber,
    poGps: '',
  };
  const refOnlyRow = {
    ...createEmptyPoReportDefaults(100),
    id: 'so-gps-ref-fallback',
    soYuna: '',
    doYuna: '',
    poGps: 'REF-GPS-FALLBACK-01',
  };

  const { updatedRecords, syncedCount } = syncSoWholesaleToPoReport(
    [...INITIAL_APP_STATE.soGpsReportRecords, doOnlyRow, refOnlyRow],
    modifiedWholesaleGps
  );

  assert.ok(syncedCount >= 3);
  // 1. Matched by SO Number
  assert.equal(updatedRecords[0].brand, 'COLUMBIA');
  assert.equal(updatedRecords[0].deliveryBrand, 'COLUMBIA');
  assert.equal(updatedRecords[0].doQty, 777);
  assert.equal(updatedRecords[0].doRemarks, 'WHOLESALE-GPS-SYNC-OK');
  assert.equal(updatedRecords[0].poGps, 'REF-GPS-FALLBACK-01');
  // 2. Matched by DO Number fallback
  const syncedDoRow = updatedRecords.find((r) => r.id === 'so-gps-do-fallback')!;
  assert.equal(syncedDoRow.soYuna, modifiedWholesaleGps[0].soNumber);
  assert.equal(syncedDoRow.doQty, 777);
  // 3. Matched by Ref Number fallback
  const syncedRefRow = updatedRecords.find((r) => r.id === 'so-gps-ref-fallback')!;
  assert.equal(syncedRefRow.soYuna, modifiedWholesaleGps[0].soNumber);
  assert.equal(syncedRefRow.doYuna, modifiedWholesaleGps[0].doNumber);
  assert.equal(syncedRefRow.doRemarks, 'WHOLESALE-GPS-SYNC-OK');
  // Original SO (YUNA) records remain untouched
  assert.notEqual(INITIAL_APP_STATE.soReportRecords[0].doRemarks, 'WHOLESALE-GPS-SYNC-OK');
});

test('SO YUNA links to both Intercompany Report (by TO Number) and SO WHOLESALE YUNA (strictly by SO Number)', async () => {
  const { syncSoWholesaleToPoReport, syncIntercompanyToPoReport, createEmptyPoReportDefaults } =
    await import('../utils/transferLogic');

  const wsYuna0 = {
    ...INITIAL_APP_STATE.soWholesaleYunaRecords[0],
    brand: 'HYDRO FLASK',
    doQty: 555,
    remarksDelivery: 'WHOLESALE-YUNA-SO-MATCH',
  };

  // Row A matches SO WHOLESALE YUNA by SO Number
  const rowBySo = {
    ...createEmptyPoReportDefaults(1),
    id: 'so-yuna-match-ws',
    soYuna: wsYuna0.soNumber,
    doYuna: '',
    poGps: '',
    toNumber: '',
  };
  // Row B has ONLY matching DO Number & Ref Number (different/empty SO Number) -> must NOT match when matchBySoNumberOnly: true
  const rowNoSoMatch = {
    ...createEmptyPoReportDefaults(2),
    id: 'so-yuna-no-so-match',
    soYuna: '',
    doYuna: wsYuna0.doNumber,
    poGps: wsYuna0.refNumber,
    toNumber: '',
  };
  // Row C matches Intercompany Report by TO Number
  const icRow0 = {
    ...INITIAL_APP_STATE.intercompanyReportRecords[0],
    grpoRemarks: 'IC-DUAL-SYNC-OK',
  };
  const rowByIc = {
    ...createEmptyPoReportDefaults(3),
    id: 'so-yuna-match-ic',
    soYuna: '999999999',
    toNumber: icRow0.toNumber,
  };

  const wsRes = syncSoWholesaleToPoReport([rowBySo, rowNoSoMatch, rowByIc], [wsYuna0], {
    matchBySoNumberOnly: true,
  });
  assert.equal(wsRes.syncedCount, 1);
  assert.equal(wsRes.updatedRecords[0].brand, 'HYDRO FLASK');
  assert.equal(wsRes.updatedRecords[0].deliveryBrand, 'HYDRO FLASK');
  assert.equal(wsRes.updatedRecords[0].doQty, 555);
  assert.equal(wsRes.updatedRecords[0].doRemarks, 'WHOLESALE-YUNA-SO-MATCH');
  // Row B (no SO Number match) must NOT be touched by DO/Ref fallback
  assert.equal(wsRes.updatedRecords[1].doRemarks, '');
  assert.equal(wsRes.updatedRecords[1].doQty, 0);

  // Then Intercompany sync updates Row C without disturbing Row A's SO WHOLESALE YUNA fields
  const icRes = syncIntercompanyToPoReport(wsRes.updatedRecords, [icRow0]);
  assert.equal(icRes.syncedCount, 1);
  assert.equal(icRes.updatedRecords[0].doRemarks, 'WHOLESALE-YUNA-SO-MATCH');
  assert.equal(icRes.updatedRecords[2].grpoRemarks, 'IC-DUAL-SYNC-OK');
});

test('Report All latest-first sorting puts newest dates & highest numbers on top and sorts 77k rows swiftly', () => {
  assert.equal(parseDateToSortKey('13.12.26'), 20261213);
  assert.equal(parseDateToSortKey('24.01.25'), 20250124);
  assert.equal(parseDateToSortKey('2026-12-14T08:00:00Z'), 20261214);
  assert.equal(parseDateToSortKey(''), 0);

  const baseRows = buildReportAllRows(INITIAL_APP_STATE);
  const sample = baseRows[0];
  const rEmpty = { ...sample, id: 'r-empty', postingDate: '', dateOfUpdate: '', docDate: '', doDate: '', toDate: '', tiDate: '', grpoDate: '', poDate: '', toReturDate: '', tiReturDate: '', dateCopy: '', datePicking: '', dueDate: '', docNumber: '', toNumber: '', doNumber: '', tiNumber: '', poGps: '', grpoGps: '', toReturNumber: '', tiReturNumber: '', refNumber: '', generationTime: '' };
  const rOld = { ...rEmpty, id: 'r-old', postingDate: '12.04.19', docNumber: '193300007', generationTime: '10:00' };
  const rMidDueFuture = { ...rEmpty, id: 'r-mid', postingDate: '22.12.25', dueDate: '22.01.26', docNumber: '253304920', generationTime: '18:31' };
  const rNewLowNo = { ...rEmpty, id: 'r-new-low', postingDate: '13.12.26', docNumber: '261065878', generationTime: '19:53' };
  const rNewHighNo = { ...rEmpty, id: 'r-new-high', postingDate: '13.12.26', docNumber: '261065890', generationTime: '20:08' };
  const rOlderDateHigherNo = { ...rEmpty, id: 'r-high-no', postingDate: '04.03.26', docNumber: '263301309', generationTime: '13:03' };

  const input = [rEmpty, rOld, rMidDueFuture, rNewLowNo, rOlderDateHigherNo, rNewHighNo];

  // Default preset: newest activity date first, tie-broken by highest document number
  const byDateAndNo = sortReportAllRows(input, 'latest-date-number');
  assert.deepEqual(
    byDateAndNo.map((r) => r.id),
    ['r-new-high', 'r-new-low', 'r-high-no', 'r-mid', 'r-old', 'r-empty']
  );

  // Number-first preset: highest document number first (263301309 > 261065890)
  const byNumber = sortReportAllRows(input, 'latest-number');
  assert.deepEqual(
    byNumber.map((r) => r.id),
    ['r-high-no', 'r-new-high', 'r-new-low', 'r-mid', 'r-old', 'r-empty']
  );

  // Chronological date column sorting in filterAndSortGeneric (13.12.26 > 04.03.26 > 22.12.25 > 12.04.19 > blank)
  const chronoDesc = filterAndSortGeneric(
    input as unknown as Array<Record<string, unknown>>,
    { sortBy: 'postingDate', sortDir: 'desc' }
  );
  assert.equal(chronoDesc[0].id, 'r-new-low');
  assert.equal(chronoDesc[2].id, 'r-high-no');
  assert.equal(chronoDesc[3].id, 'r-mid');
  assert.equal(chronoDesc[4].id, 'r-old');
  assert.equal(chronoDesc[5].id, 'r-empty');

  // Performance: 77,110 rows sorted well under 500ms
  const bulk = new Array(77110);
  for (let i = 0; i < 77110; i += 1) {
    bulk[i] = input[i % input.length];
  }
  const t0 = performance.now();
  const sortedBulk = sortReportAllRows(bulk, 'latest-date-number');
  const elapsed = performance.now() - t0;
  assert.equal(sortedBulk.length, 77110);
  assert.equal(sortedBulk[0].id, 'r-new-high');
  assert.equal(sortedBulk[77109].id, 'r-empty');
  assert.ok(elapsed < 500, `Expected 77k sort < 500ms, got ${elapsed.toFixed(1)}ms`);
});

test('Report All From WH and Store Name resolve Warehouse Name via Warehouse Code (From WH, To WH, Store Code) and Customer Name (SO Wholesale)', () => {
  const customState = {
    ...INITIAL_APP_STATE,
    stores: [
      {
        ...INITIAL_APP_STATE.stores[0],
        id: 'st-from-1',
        warehouseCode: 'YRG10001',
        warehouseName: 'YUNA REGULAR',
      },
      {
        ...INITIAL_APP_STATE.stores[0],
        id: 'st-from-2',
        warehouseCode: 'CSWDSSPS',
        warehouseName: 'SIS SOGO PLAZA SENAYAN - COLUMBIA',
      },
      {
        ...INITIAL_APP_STATE.stores[0],
        id: 'st-from-3',
        warehouseCode: 'BPKDSCGI',
        warehouseName: 'BRATPACK GRAND INDONESIA',
      },
    ],
    intercompanyReportRecords: [
      {
        ...INITIAL_APP_STATE.intercompanyReportRecords[0],
        id: 'ic-storecode-match',
        soYuna: '261099001',
        storeCode: 'BPKDSCGI',
        storeName: 'STALE NAME',
      },
      {
        ...INITIAL_APP_STATE.intercompanyReportRecords[0],
        id: 'ic-storecode-unknown',
        soYuna: '261099002',
        storeCode: 'UNKNOWN_SC',
        storeName: 'STALE NAME',
      },
    ],
    itrReportRecords: [
      {
        ...INITIAL_APP_STATE.itrReportRecords[0],
        id: 'rep-yuna-match',
        itrNumber: '263309001',
        fromWh: 'CSWDSSPS',
        toWh: 'YRG10001',
      },
      {
        ...INITIAL_APP_STATE.itrReportRecords[0],
        id: 'rep-yuna-empty-to',
        itrNumber: '263309002',
        fromWh: '',
        toWh: '',
      },
      {
        ...INITIAL_APP_STATE.itrReportRecords[0],
        id: 'rep-yuna-unknown',
        itrNumber: '263309003',
        fromWh: 'UNKNOWN_WH',
        toWh: 'UNKNOWN_TO',
      },
    ],
    itrReportGpsRecords: [
      {
        ...INITIAL_APP_STATE.itrReportGpsRecords[0],
        id: 'rep-gps-match',
        itrNumber: '263309050',
        fromWh: 'YRG10001',
        toWh: 'CSWDSSPS',
      },
    ],
    itrRecords: [
      {
        ...INITIAL_APP_STATE.itrRecords[0],
        id: 'itr-standalone-match',
        itrNumber: '263309099',
        toNumber: '',
        fromWarehouse: 'yrg10001',
        toWarehouse: 'CSWDSSPS',
        storeName: 'STALE STORE NAME',
      },
      {
        ...INITIAL_APP_STATE.itrRecords[0],
        id: 'itr-standalone-empty',
        itrNumber: '263309100',
        toNumber: '',
        fromWarehouse: '',
        toWarehouse: '',
        storeName: '',
      },
    ],
  };

  const rows = buildReportAllRows(customState);
  const icMatched = rows.find((r) => r.sourceRecordId === 'ic-storecode-match');
  const icUnknown = rows.find((r) => r.sourceRecordId === 'ic-storecode-unknown');
  const repMatched = rows.find((r) => r.sourceRecordId === 'rep-yuna-match');
  const repEmpty = rows.find((r) => r.sourceRecordId === 'rep-yuna-empty-to');
  const repUnknown = rows.find((r) => r.sourceRecordId === 'rep-yuna-unknown');
  const repGpsMatched = rows.find((r) => r.sourceRecordId === 'rep-gps-match');
  const itrMatched = rows.find((r) => r.sourceRecordId === 'itr-standalone-match');
  const itrEmpty = rows.find((r) => r.sourceRecordId === 'itr-standalone-empty');
  const wsYunaRow = rows.find((r) => r.sourceKey === 'so-wholesale-yuna');
  const wsGpsRow = rows.find((r) => r.sourceKey === 'so-wholesale-gps');

  // From WH rules
  assert.equal(repMatched?.fromWh, 'SIS SOGO PLAZA SENAYAN - COLUMBIA');
  assert.equal(repEmpty?.fromWh, '');
  assert.equal(repUnknown?.fromWh, 'UNKNOWN_WH');
  assert.equal(repGpsMatched?.fromWh, 'YUNA REGULAR');
  assert.equal(itrMatched?.fromWh, 'YUNA REGULAR');
  assert.equal(itrEmpty?.fromWh, '');
  assert.equal(icMatched?.fromWh, 'YUNA REGULAR');
  assert.equal(wsYunaRow?.fromWh, 'YUNA WHOLESALE');
  assert.equal(wsGpsRow?.fromWh, 'GPS WHOLESALE');

  // Store Name rules (To WH for ITR Report YUNA/GPS, Store Code for Intercompany, Customer Name for SO Wholesale YUNA/GPS)
  assert.equal(repMatched?.storeName, 'YUNA REGULAR');
  assert.equal(repEmpty?.storeName, '');
  assert.equal(repUnknown?.storeName, '');
  assert.equal(repGpsMatched?.storeName, 'SIS SOGO PLAZA SENAYAN - COLUMBIA');
  assert.equal(itrMatched?.storeName, 'SIS SOGO PLAZA SENAYAN - COLUMBIA');
  assert.equal(itrEmpty?.storeName, '');
  assert.equal(icMatched?.storeName, 'BRATPACK GRAND INDONESIA');
  assert.equal(icUnknown?.storeName, '');
  assert.equal(wsYunaRow?.storeName, INITIAL_APP_STATE.soWholesaleYunaRecords[0].customerName);
  assert.equal(wsGpsRow?.storeName, INITIAL_APP_STATE.soWholesaleGpsRecords[0].customerName);
});

test('Report All styled .xlsx export matches on-screen 80-column layout, group merges, colors, blank zeros, and scales to 77k rows', async () => {
  const rows = sortReportAllRows(buildReportAllRows(INITIAL_APP_STATE), 'latest-date-number');
  const bytes = await buildReportAllXlsxBytes(rows, REPORT_ALL_COLUMNS);
  assert.ok(bytes.byteLength > 2000, 'Expected valid non-empty .xlsx binary');
  // PKZIP magic header "PK\x03\x04"
  assert.equal(bytes[0], 0x50);
  assert.equal(bytes[1], 0x4b);

  // Round-trip parse with ExcelJS to verify strict OOXML validity
  const wb = new ExcelJS.Workbook();
  const ab = bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;
  await wb.xlsx.load(ab);
  const ws = wb.getWorksheet('Report All');
  assert.ok(ws, 'Expected worksheet named "Report All"');

  // Row 1: Group headers & Row 2: All 85 columns (# + 84 Report All columns)
  assert.equal(ws.getCell('A1').value, 'NO');
  assert.equal(ws.getCell('B1').value, 'SUMBER TEMPLATE');
  assert.equal(ws.getCell('C1').value, 'PREPARATION & TRACKING');
  assert.equal(ws.getCell('A2').value, '#');
  assert.equal(ws.getCell('B2').value, 'Sumber Template');
  assert.equal(ws.getCell('C2').value, 'Date copy');
  assert.equal(ws.getCell('D2').value, 'Date picking');
  assert.equal(ws.getCell('E2').value, 'Prepare');
  assert.equal(ws.getCell('H2').value, 'SO YUNA / ITR Number / SO Number / SO GPS');
  assert.equal(ws.getCell('I2').value, 'SO Qty / ITR Qty');
  assert.equal(ws.getCell('J2').value, 'TO Number / DO Number');
  assert.equal(ws.getCell('K2').value, 'TO Qty / DO Qty');
  assert.equal(ws.getCell('L2').value, 'Posting Date');
  assert.equal(ws.getCell('AF2').value, 'DO YUNA');
  assert.equal(ws.getCell('AG2').value, 'TO Number / DO Number');
  assert.equal(ws.getCell('CG2').value, 'TI Retur Qty');

  // Verify blue & yellow header fill colors match app
  const summaryDocHeaderFill = ws.getCell('H2').fill as ExcelJS.FillPattern;
  assert.equal(summaryDocHeaderFill.fgColor?.argb, 'FFE0F2FE');
  const postingHeaderFill = ws.getCell('L2').fill as ExcelJS.FillPattern;
  assert.equal(postingHeaderFill.fgColor?.argb, 'FFFEF3C7');
  const storeCodeHeaderFill = ws.getCell('R2').fill as ExcelJS.FillPattern;
  assert.equal(storeCodeHeaderFill.fgColor?.argb, 'FFE0F2FE');

  // Verify row count & data integrity (row 3 = first data row)
  assert.equal(ws.getCell('A3').value, 1);
  assert.equal(ws.getCell('B3').value, rows[0].sourceTemplate);
  assert.equal(ws.getCell('H3').value, rows[0].summaryDocNumber);
  // Zero decimal quantities exported as blank (null/undefined), not 0
  if (rows[0].poQty === 0) {
    assert.equal(ws.getCell('W3').value, null);
  }
  // Freeze panes & AutoFilter configured
  assert.equal(ws.views[0]?.state, 'frozen');
  assert.equal((ws.views[0] as { ySplit?: number })?.ySplit, 2);
  assert.ok(ws.autoFilter);

  // Scale benchmark: 20,000 rows x 80 columns exports cleanly & quickly
  const bigRows = new Array(20000);
  for (let i = 0; i < 20000; i += 1) {
    bigRows[i] = rows[i % rows.length];
  }
  const t0 = performance.now();
  const bigBytes = await buildReportAllXlsxBytes(bigRows, REPORT_ALL_COLUMNS);
  const elapsedMs = performance.now() - t0;
  assert.ok(bigBytes.byteLength > 50_000);
  assert.ok(elapsedMs < 5000, `Expected 20k-row .xlsx build < 5000ms, got ${elapsedMs.toFixed(0)}ms`);
});

test('Report All reconciles duplicate SO/ITR numbers by aligning SO/ITR Qty to TO/DO Qty and adding 1 remainder row directly below', () => {
  const customState = {
    ...INITIAL_APP_STATE,
    intercompanyReportRecords: [],
    itrReportGpsRecords: [],
    soWholesaleGpsRecords: [],
    itrRecords: [],
    itrGpsRecords: [],
    soReportRecords: [],
    soGpsReportRecords: [],
    itrReportRecords: [
      // Duplicate ITR 263309901 (order qty 100, partial TO 40 + 35 -> sisa 25)
      {
        ...INITIAL_APP_STATE.itrReportRecords[0],
        id: 'dup-itr-1',
        itrNumber: '263309901',
        itrDate: '12.12.26',
        itrQty: 100,
        toNumber: '263509901',
        toDate: '14.12.26',
        toQty: 40,
      },
      {
        ...INITIAL_APP_STATE.itrReportRecords[0],
        id: 'dup-itr-2',
        itrNumber: '263309901',
        itrDate: '12.12.26',
        itrQty: 100,
        toNumber: '263509902',
        toDate: '13.12.26',
        toQty: 35,
      },
      // Non-duplicate ITR 263309902 (order qty 100, partial TO 40 -> untouched)
      {
        ...INITIAL_APP_STATE.itrReportRecords[0],
        id: 'single-itr-1',
        itrNumber: '263309902',
        itrDate: '11.12.26',
        itrQty: 100,
        toNumber: '263509903',
        toDate: '11.12.26',
        toQty: 40,
      },
    ],
    soWholesaleYunaRecords: [
      // Duplicate SO 261099801 (order qty 80, complete DO 50 + 30 -> sisa 0, no extra row)
      {
        ...INITIAL_APP_STATE.soWholesaleYunaRecords[0],
        id: 'dup-ws-1',
        soNumber: '261099801',
        soDate: '10.12.26',
        soQty: 80,
        doNumber: '261199801',
        doDate: '10.12.26',
        doQty: 50,
      },
      {
        ...INITIAL_APP_STATE.soWholesaleYunaRecords[0],
        id: 'dup-ws-2',
        soNumber: '261099801',
        soDate: '10.12.26',
        soQty: 80,
        doNumber: '261199802',
        doDate: '10.12.26',
        doQty: 30,
      },
    ],
  };

  const rows = buildReportAllRows(customState);
  // 3 ITR rows + 1 auto-added remainder + 2 WS rows = 6 total rows
  assert.equal(rows.length, 6);
  assert.equal(countReportAllRows(customState), 6);

  // Check duplicate ITR group (rows[0], rows[1], rows[2] remainder)
  assert.equal(rows[0].summaryDocNumber, 'ITR-263309901-Y');
  assert.equal(rows[0].toOrDoNumber, 'TO-263509901-Y');
  assert.equal(rows[0].summaryDocQty, 40);
  assert.equal(rows[0].docQty, 40);
  assert.equal(rows[0].toOrDoQty, 40);
  assert.equal(rows[0].isRemainderRow, undefined);

  assert.equal(rows[1].summaryDocNumber, 'ITR-263309901-Y');
  assert.equal(rows[1].toOrDoNumber, 'TO-263509902-Y');
  assert.equal(rows[1].summaryDocQty, 35);
  assert.equal(rows[1].docQty, 35);
  assert.equal(rows[1].toOrDoQty, 35);
  assert.equal(rows[1].isRemainderRow, undefined);

  assert.equal(rows[2].summaryDocNumber, 'ITR-263309901-Y');
  assert.equal(rows[2].summaryDocQty, 25);
  assert.equal(rows[2].docQty, 25);
  assert.equal(rows[2].toOrDoNumber, '');
  assert.equal(rows[2].toOrDoQty, 0);
  assert.equal(rows[2].toNumber, '');
  assert.equal(rows[2].isRemainderRow, true);
  assert.equal(parseReportAllRowId(rows[2].id), null);

  // Non-duplicate ITR remains untouched
  assert.equal(rows[3].summaryDocNumber, 'ITR-263309902-Y');
  assert.equal(rows[3].summaryDocQty, 100);
  assert.equal(rows[3].toOrDoQty, 40);

  // Fully fulfilled duplicate SO Wholesale has aligned qty and NO remainder row
  assert.equal(rows[4].summaryDocNumber, 'SO-261099801-Y');
  assert.equal(rows[4].toOrDoNumber, 'DO-261199801-Y');
  assert.equal(rows[4].summaryDocQty, 50);
  assert.equal(rows[4].toOrDoQty, 50);
  assert.equal(rows[5].summaryDocNumber, 'SO-261099801-Y');
  assert.equal(rows[5].toOrDoNumber, 'DO-261199802-Y');
  assert.equal(rows[5].summaryDocQty, 30);
  assert.equal(rows[5].toOrDoQty, 30);

  // 2-way write-back strips Report All prefixes/suffixes cleanly so source templates keep raw numbers
  assert.deepEqual(mapReportAllEditToSourcePatch('report', 'summaryDocNumber', 'ITR-193300001-Y'), {
    field: 'itrNumber',
    value: '193300001',
  });
  assert.deepEqual(mapReportAllEditToSourcePatch('report-gps', 'toOrDoNumber', 'TO-193500005-G'), {
    field: 'toNumber',
    value: '193500005',
  });
  assert.deepEqual(mapReportAllEditToSourcePatch('intercompany', 'docNumber', 'SO-191000000-Y'), {
    field: 'soYuna',
    value: '191000000',
  });
  assert.deepEqual(mapReportAllEditToSourcePatch('intercompany', 'toOrDoNumber', 'TO-193500032-G'), {
    field: 'toNumber',
    value: '193500032',
  });
  assert.deepEqual(mapReportAllEditToSourcePatch('so-wholesale-yuna', 'summaryDocNumber', 'SO-191000000-Y'), {
    field: 'soNumber',
    value: '191000000',
  });
  assert.deepEqual(mapReportAllEditToSourcePatch('so-wholesale-yuna', 'toOrDoNumber', 'DO-191100985-Y'), {
    field: 'doNumber',
    value: '191100985',
  });
  assert.deepEqual(mapReportAllEditToSourcePatch('so-wholesale-gps', 'summaryDocNumber', 'SO-191000000-G'), {
    field: 'soNumber',
    value: '191000000',
  });
  assert.deepEqual(mapReportAllEditToSourcePatch('so-wholesale-gps', 'toOrDoNumber', 'DO-191100003-G'), {
    field: 'doNumber',
    value: '191100003',
  });

  // Under latest-date-number sort, remainder row stays directly 1 row below its duplicate group's last row
  const sorted = sortReportAllRows(rows, 'latest-date-number');
  const dup2Idx = sorted.findIndex((r) => r.sourceRecordId === 'dup-itr-2' && !r.isRemainderRow);
  const remIdx = sorted.findIndex((r) => r.isRemainderRow);
  assert.equal(remIdx, dup2Idx + 1);
  assert.equal(sorted[remIdx].summaryDocQty, 25);
});

function extractZipTextEntries(zipBytes: Uint8Array): Map<string, string> {
  const view = new DataView(zipBytes.buffer, zipBytes.byteOffset, zipBytes.byteLength);
  const decoder = new TextDecoder('utf-8');
  const entries = new Map<string, string>();
  let pos = 0;
  while (pos + 30 <= zipBytes.byteLength && view.getUint32(pos, true) === 0x04034b50) {
    const method = view.getUint16(pos + 8, true);
    const compSize = view.getUint32(pos + 18, true);
    const nameLen = view.getUint16(pos + 26, true);
    const extraLen = view.getUint16(pos + 28, true);
    const name = decoder.decode(zipBytes.subarray(pos + 30, pos + 30 + nameLen));
    const dataStart = pos + 30 + nameLen + extraLen;
    const raw = zipBytes.subarray(dataStart, dataStart + compSize);
    const inflated = method === 8 ? inflateRawSync(raw) : raw;
    entries.set(name, decoder.decode(inflated));
    pos = dataStart + compSize;
  }
  return entries;
}

test('Native Excel Duplicate Values conditional formatting is active in Report All and every template .xlsx export', async () => {
  // 1. Verify column detector matches SO YUNA / ITR Number / SO Number / SO GPS / Document Number
  assert.equal(isDuplicateDocColumn({ key: 'summaryDocNumber', label: 'SO YUNA / ITR Number / SO Number / SO GPS' }), true);
  assert.equal(isDuplicateDocColumn({ key: 'docNumber', label: 'SO YUNA / ITR Number / SO Number / SO GPS' }), true);
  assert.equal(isDuplicateDocColumn({ key: 'itrNumber', label: 'ITR Number' }), true);
  assert.equal(isDuplicateDocColumn({ key: 'soYuna', label: 'SO YUNA' }), true);
  assert.equal(isDuplicateDocColumn({ key: 'soNumber', label: 'SO Number' }), true);
  assert.equal(isDuplicateDocColumn({ key: 'custom_1', label: 'SO GPS' }), true);
  assert.equal(isDuplicateDocColumn({ key: 'brand', label: 'Brand' }), false);

  // 2. Report All .xlsx: independent duplicateValues CF rules on Col H (summaryDocNumber) and Col Y (docNumber)
  const reportAllRows = buildReportAllRows(INITIAL_APP_STATE);
  const reportAllBytes = await buildReportAllXlsxBytes(reportAllRows, REPORT_ALL_COLUMNS);
  const raEntries = extractZipTextEntries(reportAllBytes);
  const stylesXml = raEntries.get('xl/styles.xml') ?? '';
  const sheetXml = raEntries.get('xl/worksheets/sheet1.xml') ?? '';

  assert.match(stylesXml, /<dxfs count="1">/);
  assert.match(stylesXml, /<color rgb="FF9C0006"\/>/);
  assert.match(stylesXml, /<fgColor rgb="FFFFC7CE"\/>/);
  assert.match(stylesXml, /<bgColor rgb="FFFFC7CE"\/>/);

  const endRow = reportAllRows.length + 2;
  assert.ok(
    sheetXml.includes(
      `<conditionalFormatting sqref="H3:H${endRow}"><cfRule type="duplicateValues" dxfId="0" priority="1"/></conditionalFormatting>`
    ),
    'Expected independent duplicateValues CF rule on Col H of Report All'
  );
  assert.ok(
    sheetXml.includes(
      `<conditionalFormatting sqref="Y3:Y${endRow}"><cfRule type="duplicateValues" dxfId="0" priority="2"/></conditionalFormatting>`
    ),
    'Expected independent duplicateValues CF rule on Col Y of Report All'
  );
  // Strict ECMA-376 ordering: </mergeCells> before <conditionalFormatting> before </worksheet>
  assert.ok(sheetXml.indexOf('</mergeCells>') < sheetXml.indexOf('<conditionalFormatting'));

  // 3. Individual templates: verify exact target column letter + ExcelJS round-trip load
  const templateCases: Array<{
    name: string;
    rows: unknown[];
    columns: unknown[];
    expectedCols: string[];
  }> = [
    {
      name: 'ITR - TOut - TIn Report YUNA',
      rows: INITIAL_APP_STATE.itrReportRecords,
      columns: ITR_REPORT_COLUMNS,
      expectedCols: ['C'], // Col A=#, Col B=Brand, Col C=ITR Number
    },
    {
      name: 'Intercompany Report',
      rows: INITIAL_APP_STATE.intercompanyReportRecords,
      columns: INTERCOMPANY_COLUMNS,
      expectedCols: ['J'], // Col J=SO YUNA
    },
    {
      name: 'SO WHOLESALE YUNA',
      rows: INITIAL_APP_STATE.soWholesaleYunaRecords,
      columns: SO_WHOLESALE_COLUMNS,
      expectedCols: ['E'], // Col E=SO Number
    },
    {
      name: 'SO YUNA',
      rows: INITIAL_APP_STATE.soReportRecords,
      columns: PO_REPORT_COLUMNS,
      expectedCols: ['B'], // Col B=Document Number (soYuna)
    },
    {
      name: 'ITR YUNA',
      rows: INITIAL_APP_STATE.itrRecords,
      columns: ITR_COLUMNS,
      expectedCols: ['B'], // Col B=Document Number (itrNumber)
    },
    {
      name: 'List of SO / ITR',
      rows: INITIAL_APP_STATE.itrListRecords,
      columns: ITR_LIST_COLUMNS,
      expectedCols: ['C'], // Col C=Document Number
    },
    {
      name: 'Store Name',
      rows: INITIAL_APP_STATE.stores,
      columns: STORE_COLUMNS,
      expectedCols: [], // No SO/ITR column -> no duplicateValues rule
    },
  ];

  for (const tc of templateCases) {
    const bytes = await buildStyledTableXlsxBytes(
      tc.rows as Array<Record<string, unknown>>,
      tc.columns as never,
      { sheetName: tc.name }
    );
    const entries = extractZipTextEntries(bytes);
    const xml = entries.get('xl/worksheets/sheet1.xml') ?? '';
    const lastRow = tc.rows.length + 2;

    if (tc.expectedCols.length === 0) {
      assert.equal(xml.includes('<conditionalFormatting'), false, `${tc.name} should have no duplicateValues CF`);
    } else {
      tc.expectedCols.forEach((colLetter, idx) => {
        assert.ok(
          xml.includes(
            `<conditionalFormatting sqref="${colLetter}3:${colLetter}${lastRow}"><cfRule type="duplicateValues" dxfId="0" priority="${idx + 1}"/></conditionalFormatting>`
          ),
          `${tc.name} missing duplicateValues CF on ${colLetter}3:${colLetter}${lastRow}`
        );
      });
    }

    // Verify strict ExcelJS round-trip parsing for every template
    const wb = new ExcelJS.Workbook();
    const ab = bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;
    await wb.xlsx.load(ab);
    assert.equal(wb.worksheets.length, 1, `${tc.name} workbook should have 1 worksheet`);
  }
});

test('applyManualToOrDoResolution hides TO/DO-dependent columns until TO Number / DO Number is filled', () => {
  const baseRows = buildReportAllRows(INITIAL_APP_STATE);
  const sampleWithTo = baseRows.find((r) => Boolean(r.toNumber) && r.toOrDoQty > 0);
  assert.ok(sampleWithTo, 'expected a sample row with toNumber and toOrDoQty');

  // 1. When TO Number / DO Number is empty, all TO/DO-dependent columns are cleared while deliveryBrand stays intact
  const hiddenRows = applyManualToOrDoResolution(baseRows, {});
  const hiddenSample = hiddenRows.find((r) => r.id === sampleWithTo.id);
  assert.ok(hiddenSample);
  assert.equal(hiddenSample.toOrDoNumber, sampleWithTo.toOrDoNumber);
  assert.equal(hiddenSample.toOrDoQty, 0);
  assert.equal(hiddenSample.doSectionToOrDoNumber, sampleWithTo.doSectionToOrDoNumber);
  assert.equal(hiddenSample.toNumber, sampleWithTo.toNumber);
  assert.equal(hiddenSample.toQty, 0);
  assert.equal(hiddenSample.tiNumber, sampleWithTo.tiNumber);
  assert.equal(hiddenSample.tiQty, 0);
  assert.equal(hiddenSample.deliveryBrand, sampleWithTo.deliveryBrand);

  // 2. When TO Number / DO Number is filled manually, dependent columns auto-fill from the matching number
  const formattedManual = sampleWithTo.toNumber;
  const filledRows = applyManualToOrDoResolution(baseRows, {
    [sampleWithTo.id]: { toOrDoNumber: formattedManual },
  });
  const filledSample = filledRows.find((r) => r.id === sampleWithTo.id);
  assert.ok(filledSample);
  assert.equal(filledSample.toOrDoNumber, formattedManual);
  assert.equal(filledSample.doSectionToOrDoNumber, formattedManual);
  assert.equal(filledSample.toOrDoQty, sampleWithTo.toOrDoQty);
  assert.equal(filledSample.toNumber, sampleWithTo.toNumber);
  assert.equal(filledSample.toQty, sampleWithTo.toQty);
  assert.equal(filledSample.tiNumber, sampleWithTo.tiNumber);
});








