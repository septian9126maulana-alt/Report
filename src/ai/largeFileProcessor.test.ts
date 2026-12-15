import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import * as XLSX from 'xlsx';
import {
  ALLOWED_EXTENSIONS,
  MAX_UPLOAD_BYTES,
  formatFileSize,
  parseExcelWorkbookBuffer,
  processUploadedFile,
  streamParseDelimitedBlob,
  streamParseJsonLinesBlob,
} from './fileProcessor';

describe('Large & Multi-GB File Streaming Processor', () => {
  it('supports multi-GB limits (>= 10 GB), extended formats, and accurate human-readable sizes', () => {
    assert.ok(MAX_UPLOAD_BYTES >= 10 * 1024 * 1024 * 1024);
    assert.ok(ALLOWED_EXTENSIONS.has('xlsb'));
    assert.ok(ALLOWED_EXTENSIONS.has('jsonl'));
    assert.ok(ALLOWED_EXTENSIONS.has('ndjson'));
    assert.ok(ALLOWED_EXTENSIONS.has('csv'));
    assert.ok(ALLOWED_EXTENSIONS.has('xlsx'));

    assert.equal(formatFileSize(512), '512 B');
    assert.equal(formatFileSize(1536), '1.5 KB');
    assert.equal(formatFileSize(25 * 1024 * 1024), '25.0 MB');
    assert.equal(formatFileSize(2.5 * 1024 * 1024 * 1024), '2.50 GB');
  });

  it('streams CSV across tiny chunk boundaries preserving BOM, quoted commas, and escaped quotes', async () => {
    const csv =
      '\uFEFF"Kode Barang","Nama, Deskripsi","Brand","ITR Date","Qty"\r\n' +
      '00123,"Sepatu ""Pro"", Hitam",Nike,10.04.19,15\r\n' +
      '00456,"Tas Ransel, Biru",Herschel,12.04.19,25\r\n' +
      '00789,"Jaket Outdoor",Columbia,15.04.19,40\r\n';

    const blob = new Blob([csv], { type: 'text/csv' });
    const progressEvents: number[] = [];

    const res = await streamParseDelimitedBlob(blob, 'big_export.csv', {
      chunkSizeBytes: 32, // Force splits right in the middle of lines and quoted fields!
      onProgress: (p) => progressEvents.push(p.percent),
    });

    assert.equal(res.totalSourceRows, 3);
    assert.equal(res.isStreamSampled, false);
    assert.deepEqual(res.dataset.columns, [
      'Kode Barang',
      'Nama, Deskripsi',
      'Brand',
      'ITR Date',
      'Qty',
    ]);
    assert.equal(res.dataset.rows[0]['Kode Barang'], '00123'); // leading-zero preserved as string
    assert.equal(res.dataset.rows[0]['Nama, Deskripsi'], 'Sepatu "Pro", Hitam');
    assert.equal(res.dataset.rows[0].Qty, 15);
    assert.equal(res.dataset.rows[2].Brand, 'Columbia');
    assert.equal(res.dataset.rows[2].Qty, 40);
    assert.ok(progressEvents.length >= 2);
    assert.equal(progressEvents[progressEvents.length - 1], 100);
  });

  it('bounds in-memory rows on huge streamed files while counting all rows accurately', async () => {
    const lines = ['Brand,ITR Date,Qty'];
    for (let i = 1; i <= 2000; i += 1) {
      lines.push(`Brand_${i % 5},10.04.19,${i}`);
    }
    const file = new File([lines.join('\n')], 'multi_gb_sim.csv', { type: 'text/csv' });

    const uploaded = await processUploadedFile(file, {
      chunkSizeBytes: 4096,
      maxInMemoryRows: 500,
    });

    assert.equal(uploaded.totalSourceRows, 2000);
    assert.equal(uploaded.isStreamSampled, true);
    assert.equal(uploaded.dataset?.rows.length, 500);
    assert.ok(uploaded.streamNote?.includes('2.000'));
    assert.ok(uploaded.streamNote?.includes('500'));
  });

  it('aborts streaming cleanly when cancelled via AbortSignal', async () => {
    const lines = ['Brand,Qty'];
    for (let i = 0; i < 4000; i += 1) {
      lines.push(`Nike,${i}`);
    }
    const blob = new Blob([lines.join('\n')], { type: 'text/csv' });
    const controller = new AbortController();

    await assert.rejects(
      () =>
        streamParseDelimitedBlob(blob, 'cancel_test.csv', {
          chunkSizeBytes: 1024,
          signal: controller.signal,
          onProgress: (p) => {
            if (p.loadedBytes > 2048) controller.abort();
          },
        }),
      (err: unknown) => err instanceof DOMException && err.name === 'AbortError'
    );
  });

  it('streams JSONL/NDJSON dumps across chunks with row capping', async () => {
    const lines: string[] = [];
    for (let i = 1; i <= 300; i += 1) {
      lines.push(JSON.stringify({ Brand: i % 2 === 0 ? 'Nike' : 'Adidas', Qty: i, Date: '12.04.19' }));
    }
    const blob = new Blob([lines.join('\n')], { type: 'application/x-ndjson' });
    const res = await streamParseJsonLinesBlob(blob, 'dump.jsonl', {
      chunkSizeBytes: 512,
      maxInMemoryRows: 120,
    });

    assert.equal(res.totalSourceRows, 300);
    assert.equal(res.isStreamSampled, true);
    assert.equal(res.dataset.rows.length, 120);
    assert.equal(res.dataset.rows[0].Brand, 'Adidas');
    assert.equal(res.dataset.rows[0].Qty, 1);
  });

  it('parses Excel workbooks via fast dense mode accurately for large workbooks', () => {
    const wb = XLSX.utils.book_new();
    const aoa: Array<Array<string | number>> = [['Brand', 'ITR Date', 'Qty']];
    for (let i = 1; i <= 400; i += 1) {
      aoa.push([i % 2 === 0 ? 'HERSCHEL' : 'COLUMBIA', '12.04.19', i * 2]);
    }
    const ws = XLSX.utils.aoa_to_sheet(aoa);
    XLSX.utils.book_append_sheet(wb, ws, 'ITR_Big');
    const buf = XLSX.write(wb, { type: 'array', bookType: 'xlsx' }) as ArrayBuffer;

    const ds = parseExcelWorkbookBuffer(new Uint8Array(buf), 'huge_itr.xlsx', {
      isLargeFile: true,
      maxInMemoryRows: 150,
    });

    assert.deepEqual(ds.columns, ['Brand', 'ITR Date', 'Qty']);
    assert.equal(ds.rows.length, 150);
    assert.equal(ds.rows[0].Brand, 'COLUMBIA');
    assert.equal(ds.rows[0].Qty, 2);
  });
});
