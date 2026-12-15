import assert from 'node:assert/strict';
import { describe, it } from 'node:test';
import { interpretCommandLocally } from './aiInterpreter';
import { excludeColumnsExact } from './exactOutputEngine';
import {
  buildInstructionPreview,
  compareExecutionWithPreview,
  detectPendingPreviewIntent,
  doesDatasetMatchPreview,
  reviseInstructionPreview,
  shouldRequirePreview,
} from './previewEngine';
import { executeCommandPlan } from './taskPlanner';
import { buildTemplateCatalog } from './templateRegistry';
import type { AiDataset, AiUploadedFile } from './types';

function makeTestCatalog(): ReturnType<typeof buildTemplateCatalog> {
  const ds1: AiDataset = {
    id: 'tpl-1',
    name: 'Data ITR',
    description: 'Template 1',
    sourceType: 'app-template',
    columns: ['Date', 'Brand', 'Store Name', 'Qty', 'Status'],
    numericColumns: ['Qty'],
    rows: [
      { Date: '2026-01-02', Brand: 'Nike', 'Store Name': 'Store A', Qty: 10, Status: 'Aktif' },
      { Date: '2026-01-03', Brand: 'Adidas', 'Store Name': 'Store B', Qty: 25, Status: 'Aktif' },
      { Date: '2026-01-04', Brand: 'Nike', 'Store Name': 'Store C', Qty: 15, Status: 'Aktif' },
    ],
  };

  const ds2: AiDataset = {
    id: 'tpl-2',
    name: 'Data TOut',
    description: 'Template 2',
    sourceType: 'app-template',
    columns: ['Date', 'Brand', 'Store Name', 'Qty'],
    numericColumns: ['Qty'],
    rows: [
      { Date: '2026-01-05', Brand: 'Puma', 'Store Name': 'Store A', Qty: 8 },
      { Date: '2026-01-06', Brand: 'Nike', 'Store Name': 'Store D', Qty: 5 },
    ],
  };

  return {
    descriptors: [
      {
        id: 'tpl-1',
        index: 1,
        name: 'Data ITR',
        shortName: 'ITR',
        description: 'Template 1',
        sourceType: 'app-template',
        columns: ds1.columns,
        rowCount: ds1.rows.length,
      },
      {
        id: 'tpl-2',
        index: 2,
        name: 'Data TOut',
        shortName: 'TOut',
        description: 'Template 2',
        sourceType: 'app-template',
        columns: ds2.columns,
        rowCount: ds2.rows.length,
      },
    ],
    datasetsById: new Map<string, AiDataset>([
      ['tpl-1', ds1],
      ['tpl-2', ds2],
    ]),
  };
}

describe('Preview Instruksi dan Hasil Engine', () => {
  it('detects approval, cancellation, and revision intents accurately', () => {
    assert.equal(detectPendingPreviewIntent('Setuju, proses.'), 'approve');
    assert.equal(detectPendingPreviewIntent('Setujui dan Proses'), 'approve');
    assert.equal(detectPendingPreviewIntent('OK'), 'approve');
    assert.equal(detectPendingPreviewIntent('Jalankan'), 'approve');

    assert.equal(detectPendingPreviewIntent('Batalkan'), 'cancel');
    assert.equal(detectPendingPreviewIntent('Tidak jadi'), 'cancel');

    assert.equal(detectPendingPreviewIntent('Jangan masukkan kolom nama supplier.'), 'revise');
    assert.equal(detectPendingPreviewIntent('Tambahkan total di bagian bawah'), 'revise');
    assert.equal(detectPendingPreviewIntent('Ubah jadi laporan Word'), 'revise');
  });

  it('skips preview for simple read-only commands and requires preview for transforms', () => {
    const catalog = makeTestCatalog();

    const inspectPlan = interpretCommandLocally({
      prompt: 'Lihat daftar template yang tersedia',
      selectedTemplateIds: [],
      catalog,
      uploadedFiles: [],
    });
    assert.equal(shouldRequirePreview(inspectPlan), false);

    const compatPlan = interpretCommandLocally({
      prompt: 'Uji kompatibilitas 13 kategori rumus Excel',
      selectedTemplateIds: [],
      catalog,
      uploadedFiles: [],
    });
    assert.equal(shouldRequirePreview(compatPlan), false);

    const tablePlan = interpretCommandLocally({
      prompt: 'Buatkan tabel dengan kolom Brand, Total Qty, dan Persentase dari template 1',
      selectedTemplateIds: [],
      catalog,
      uploadedFiles: [],
    });
    assert.equal(shouldRequirePreview(tablePlan), true);
  });

  it('matches exact 3-column table preview with actual execution output', () => {
    const catalog = makeTestCatalog();
    const prompt = 'Buatkan tabel dengan kolom Brand, Total Qty, dan Persentase dari template 1';
    const plan = interpretCommandLocally({
      prompt,
      selectedTemplateIds: [],
      catalog,
      uploadedFiles: [],
    });
    const execCtx = { catalog, uploadedFiles: [] };
    const preview = buildInstructionPreview({
      plan,
      originalPrompt: prompt,
      selectedTemplateIds: [],
      execCtx,
    });

    assert.equal(preview.revision, 1);
    assert.equal(preview.status, 'pending');
    assert.deepEqual(preview.outputStructure.columns, ['Brand', 'Total Qty', 'Persentase']);
    assert.equal(preview.outputStructure.hasTotalRow, false);

    const execResult = executeCommandPlan(preview.plan, execCtx);
    assert.equal(doesDatasetMatchPreview(preview, execResult.dataset), true);
    assert.equal(compareExecutionWithPreview(preview, execResult), undefined);
  });

  it('previews Pivot Table, Word report, and Uploaded Example Excel faithfully', () => {
    const catalog = makeTestCatalog();

    // 1. Pivot Table
    const pivotPrompt = 'Buat Pivot Table berdasarkan Brand dan jumlahkan Qty dari template 1';
    const pivotPlan = interpretCommandLocally({
      prompt: pivotPrompt,
      selectedTemplateIds: [],
      catalog,
      uploadedFiles: [],
    });
    const pivotPreview = buildInstructionPreview({
      plan: pivotPlan,
      originalPrompt: pivotPrompt,
      selectedTemplateIds: [],
      execCtx: { catalog, uploadedFiles: [] },
    });
    assert.equal(pivotPreview.outputStructure.kind, 'pivot');
    assert.ok((pivotPreview.outputStructure.columns?.length ?? 0) >= 2);

    // 2. Word report with Kesimpulan
    const wordPrompt = 'Ubah data template 1 menjadi laporan Word dengan tabel dan kesimpulan';
    const wordPlan = interpretCommandLocally({
      prompt: wordPrompt,
      selectedTemplateIds: [],
      catalog,
      uploadedFiles: [],
    });
    const wordPreview = buildInstructionPreview({
      plan: wordPlan,
      originalPrompt: wordPrompt,
      selectedTemplateIds: [],
      execCtx: { catalog, uploadedFiles: [] },
    });
    assert.equal(wordPreview.outputStructure.kind, 'word');
    assert.ok(wordPreview.outputStructure.wordSections?.some((s) => /kesimpulan/i.test(s)));
    assert.match(wordPreview.outputFormat, /Word/i);

    // 3. Uploaded Example Excel
    const exampleFile: AiUploadedFile = {
      id: 'ex-1',
      name: 'Contoh_Format_Laporan.xlsx',
      extension: 'xlsx',
      kind: 'spreadsheet',
      sizeBytes: 2048,
      uploadedAt: new Date().toISOString(),
      dataset: {
        id: 'ex-ds',
        name: 'Contoh_Format_Laporan',
        description: 'Example',
        sourceType: 'uploaded-file',
        columns: ['Brand', 'Qty'],
        numericColumns: ['Qty'],
        rows: [{ Brand: 'Sample', Qty: 1 }],
      },
      excelStyleTemplate: {
        sourceFileName: 'Contoh_Format_Laporan.xlsx',
        columns: ['Brand', 'Qty'],
        headerRowNumber: 3,
        titleRows: [{ rowNumber: 1, values: ['LAPORAN CONTOH'] }],
        headerStyle: { fillColor: '1F4E79', fontName: 'Calibri', bold: true },
        columnWidths: { Brand: 24, Qty: 14 },
      },
    };

    const exPrompt = 'Ikuti format contoh file ini menggunakan data dari template 1';
    const exPlan = interpretCommandLocally({
      prompt: exPrompt,
      selectedTemplateIds: [],
      catalog,
      uploadedFiles: [exampleFile],
    });
    const exPreview = buildInstructionPreview({
      plan: exPlan,
      originalPrompt: exPrompt,
      selectedTemplateIds: [],
      execCtx: { catalog, uploadedFiles: [exampleFile] },
    });
    assert.equal(exPreview.outputStructure.kind, 'example_excel');
    assert.equal(exPreview.outputStructure.exampleFileName, 'Contoh_Format_Laporan.xlsx');
    assert.deepEqual(exPreview.outputStructure.columns, ['Brand', 'Qty']);
  });

  it('revises preview interactively (excluding Nama Supplier, adding Total row) and executes identically', () => {
    const catalog = makeTestCatalog();
    const supplierFile: AiUploadedFile = {
      id: 'sup-1',
      name: 'Pembelian_Supplier.xlsx',
      extension: 'xlsx',
      kind: 'spreadsheet',
      sizeBytes: 1024,
      uploadedAt: new Date().toISOString(),
      dataset: {
        id: 'sup-ds',
        name: 'Pembelian_Supplier',
        description: 'Uploaded',
        sourceType: 'uploaded-file',
        columns: ['Kode Barang', 'Nama Supplier', 'Brand', 'Qty'],
        numericColumns: ['Qty'],
        rows: [
          { 'Kode Barang': 'A1', 'Nama Supplier': 'PT Maju', Brand: 'Nike', Qty: 12 },
          { 'Kode Barang': 'A2', 'Nama Supplier': 'PT Jaya', Brand: 'Adidas', Qty: 18 },
        ],
      },
    };

    const execCtx = { catalog, uploadedFiles: [supplierFile] };
    const initialPrompt = 'Urutkan data Pembelian_Supplier.xlsx berdasarkan Qty terbesar';
    const plan1 = interpretCommandLocally({
      prompt: initialPrompt,
      selectedTemplateIds: [],
      catalog,
      uploadedFiles: [supplierFile],
    });

    const rev1 = buildInstructionPreview({
      plan: plan1,
      originalPrompt: initialPrompt,
      selectedTemplateIds: [],
      execCtx,
    });
    assert.ok(rev1.outputStructure.columns?.includes('Nama Supplier'));

    // User sends correction before approving: "Jangan masukkan kolom nama supplier."
    const rev2 = reviseInstructionPreview({
      currentPreview: rev1,
      correctionPrompt: 'Jangan masukkan kolom nama supplier.',
      interpretCtx: { catalog, uploadedFiles: [supplierFile] },
      execCtx,
    });

    assert.equal(rev2.revision, 2);
    assert.ok(!rev2.outputStructure.columns?.includes('Nama Supplier'));
    assert.deepEqual(rev2.outputStructure.columns, ['Kode Barang', 'Brand', 'Qty']);
    assert.ok(rev2.outputStructure.excludedColumns?.some((c) => /supplier/i.test(c)));

    // User adds another correction: "Tambahkan total di bagian bawah"
    const rev3 = reviseInstructionPreview({
      currentPreview: rev2,
      correctionPrompt: 'Tambahkan total di bagian bawah',
      interpretCtx: { catalog, uploadedFiles: [supplierFile] },
      execCtx,
    });

    assert.equal(rev3.revision, 3);
    assert.equal(rev3.outputStructure.hasTotalRow, true);
    assert.deepEqual(rev3.outputStructure.columns, ['Kode Barang', 'Brand', 'Qty']);

    // Now user approves Revisi 3 -> actual execution matches preview with zero discrepancy!
    const actualResult = executeCommandPlan(rev3.plan, execCtx);
    assert.equal(actualResult.status, 'success');
    assert.deepEqual(actualResult.dataset?.columns, ['Kode Barang', 'Brand', 'Qty']);
    assert.equal(actualResult.dataset?.hasTotalRow, true);
    assert.equal(compareExecutionWithPreview(rev3, actualResult), undefined);
  });

  it('excludeColumnsExact removes matched columns cleanly without dropping remaining columns', () => {
    const ds: AiDataset = {
      id: 'd1',
      name: 'Test',
      description: '',
      sourceType: 'computed-result',
      columns: ['Brand', 'Nama Supplier', 'Qty'],
      numericColumns: ['Qty'],
      rows: [{ Brand: 'Nike', 'Nama Supplier': 'PT X', Qty: 10 }],
    };
    const res = excludeColumnsExact(ds, ['nama supplier']);
    assert.deepEqual(res.removedColumns, ['Nama Supplier']);
    assert.deepEqual(res.dataset.columns, ['Brand', 'Qty']);
    assert.equal('Nama Supplier' in res.dataset.rows[0], false);
  });
});
