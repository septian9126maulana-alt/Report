import test from 'node:test';
import assert from 'node:assert/strict';
import {
  createDefaultAppCustomization,
  hasCustomizationEdits,
  normalizeAppCustomization,
  pickNewerCustomization,
  slugifyColumnKey,
} from './customization';
import { buildTemplateCatalog } from '../ai/templateRegistry';
import { INITIAL_APP_STATE } from '../data/seedData';
import type { AiDataset } from '../ai/types';

test('normalizeAppCustomization preserves custom groups, renames, column overrides, and custom tables', () => {
  const input = {
    brandTitle: 'PT. YUNA CUSTOM',
    brandSubtitle: 'Manual Ops',
    groups: [
      { id: 'Analitik', label: 'Analitik Kustom' },
      { id: 'grp_ops2', label: 'Operasional Cabang', isCustom: true },
    ],
    navOverrides: {
      itr: { label: 'ITR Harian', groupId: 'grp_ops2', order: 2 },
      so: { hidden: true },
    },
    kpiLabels: {
      ALL: 'Semua Dokumen',
      Open: 'Masih Open',
    },
    columnLabelOverrides: {
      ITR: { prepare: 'PIC Prepare' },
    },
    hiddenColumns: {
      ITR: ['remarks', 'remarks'],
    },
    customTables: [
      {
        id: 'custom:tbl_stok',
        label: 'Stok Manual GPS',
        subtitle: 'Catatan stok harian',
        groupId: 'Laporan',
        columns: [
          { key: 'kode', label: 'Kode Barang', type: 'text' },
          { key: 'qty', label: 'Qty', type: 'number' },
        ],
        rows: [{ id: 'crow-1', rowNo: 1, kode: 'SKU-01', qty: '42', updatedAt: '2026-01-01T00:00:00Z' }],
      },
    ],
  };

  const norm = normalizeAppCustomization(input);
  assert.equal(norm.brandTitle, 'PT. YUNA CUSTOM');
  assert.equal(norm.brandSubtitle, 'Manual Ops');
  // Renamed Analitik + custom group + all missing default groups appended safely
  assert.equal(norm.groups[0].label, 'Analitik Kustom');
  assert.equal(norm.groups[1].id, 'grp_ops2');
  assert.ok(norm.groups.some((g) => g.id === 'Operasional'));
  assert.ok(norm.groups.some((g) => g.id === 'Laporan'));
  assert.equal(norm.navOverrides.itr?.label, 'ITR Harian');
  assert.equal(norm.navOverrides.itr?.groupId, 'grp_ops2');
  assert.equal(norm.navOverrides.so?.hidden, true);
  assert.equal(norm.kpiLabels.ALL, 'Semua Dokumen');
  assert.equal(norm.columnLabelOverrides.ITR?.prepare, 'PIC Prepare');
  assert.deepEqual(norm.hiddenColumns.ITR, ['remarks']);
  assert.equal(norm.customTables.length, 1);
  assert.equal(norm.customTables[0].rows[0].qty, 42);
});

test('normalizeAppCustomization falls back safely on invalid payloads', () => {
  const def = createDefaultAppCustomization();
  const norm = normalizeAppCustomization(null);
  assert.equal(norm.brandTitle, def.brandTitle);
  assert.equal(norm.groups.length, def.groups.length);
  assert.deepEqual(norm.customTables, []);
});

test('normalizeAppCustomization renames temporary company brand titles back to PT. YUNA ASIA', () => {
  assert.equal(normalizeAppCustomization({ brandTitle: 'PT. GPD' }).brandTitle, 'PT. YUNA ASIA');
  assert.equal(normalizeAppCustomization({ brandTitle: 'PT. GPS' }).brandTitle, 'PT. YUNA ASIA');
});

test('hasCustomizationEdits and pickNewerCustomization preserve saved Mode Edit changes over fresh server defaults', () => {
  const freshDefault = createDefaultAppCustomization();
  assert.equal(hasCustomizationEdits(freshDefault), false);

  const editedLocal = normalizeAppCustomization({
    ...freshDefault,
    brandTitle: 'PT. YUNA CUSTOM',
    navOverrides: { itr: { label: 'ITR YUNA CUSTOM' } },
    updatedAt: '2026-12-14T08:00:00.000Z',
  });
  assert.equal(hasCustomizationEdits(editedLocal), true);

  // Fresh default from restarted server (epoch 0) must NOT wipe newer local edits
  const res1 = pickNewerCustomization(editedLocal, freshDefault);
  assert.equal(res1.preferLocal, true);
  assert.equal(res1.chosen.brandTitle, 'PT. YUNA CUSTOM');

  // Explicit newer reset on server DOES override older local edits
  const newerRemoteReset = {
    ...freshDefault,
    updatedAt: '2026-12-14T09:00:00.000Z',
  };
  const res2 = pickNewerCustomization(editedLocal, newerRemoteReset);
  assert.equal(res2.preferLocal, false);
  assert.equal(res2.chosen.brandTitle, freshDefault.brandTitle);

  // Newer remote edit wins over older local edit
  const newerRemoteEdit = normalizeAppCustomization({
    ...freshDefault,
    brandTitle: 'PT. REMOTE NEW',
    updatedAt: '2026-12-14T09:30:00.000Z',
  });
  const res3 = pickNewerCustomization(editedLocal, newerRemoteEdit);
  assert.equal(res3.preferLocal, false);
  assert.equal(res3.chosen.brandTitle, 'PT. REMOTE NEW');
});

test('slugifyColumnKey produces unique non-reserved keys', () => {
  const existing = new Set<string>(['qty']);
  assert.equal(slugifyColumnKey('Qty', existing), 'qty_2');
  assert.equal(slugifyColumnKey('ID', existing), 'id_2');
  assert.equal(slugifyColumnKey('Nama Barang / SKU', existing), 'nama_barang_sku');
});

test('custom manual tables integrate cleanly into Asisten AI template catalog', () => {
  const manualDataset: AiDataset = {
    id: 'custom:tbl_stok',
    name: 'Stok Manual GPS',
    sourceType: 'custom-template',
    columns: ['Kode Barang', 'Qty'],
    rows: [{ 'Kode Barang': 'SKU-01', Qty: 42 }],
  };
  const catalog = buildTemplateCatalog(INITIAL_APP_STATE, [manualDataset]);
  const found = catalog.descriptors.find((d) => d.id === 'custom:tbl_stok');
  assert.ok(found, 'Expected custom manual table to appear in Asisten AI template catalog');
  assert.equal(found.rowCount, 1);
});
