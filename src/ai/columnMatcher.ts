import type { AiDataset, ColumnMatchReportItem } from './types';

function normHeader(value: string): string {
  return value.toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim();
}

interface SemanticColumnFamily {
  canonical: string;
  aliases: string[];
}

/**
 * Built-in semantic dictionary mapping Indonesian, English, and SAP warehouse headers
 * so heterogeneous templates/Excel files align automatically even with different column names/orders.
 */
const SEMANTIC_FAMILIES: SemanticColumnFamily[] = [
  {
    canonical: 'Kode Barang',
    aliases: [
      'kode barang',
      'item code',
      'product code',
      'sku',
      'kode item',
      'kode produk',
      'part number',
      'article',
      'article code',
      'material code',
      'kode sku',
    ],
  },
  {
    canonical: 'Nama Barang',
    aliases: [
      'nama barang',
      'description',
      'item description',
      'item name',
      'product name',
      'nama produk',
      'nama item',
      'deskripsi',
      'uraian barang',
    ],
  },
  {
    canonical: 'Qty',
    aliases: [
      'qty',
      'quantity',
      'qty masuk',
      'qty keluar',
      'jumlah',
      'jumlah barang',
      'kuantitas',
      'pcs',
      'unit qty',
      'stock qty',
    ],
  },
  {
    canonical: 'Harga',
    aliases: ['harga', 'price', 'unit price', 'harga satuan', 'harga terbaru', 'latest price', 'cost'],
  },
  {
    canonical: 'Kategori',
    aliases: ['kategori', 'category', 'grup', 'group', 'jenis barang', 'product category', 'divisi'],
  },
  {
    canonical: 'Brand',
    aliases: ['brand', 'merek', 'merk'],
  },
  {
    canonical: 'Store Name',
    aliases: ['store name', 'warehouse name', 'nama toko', 'nama gudang', 'cabang', 'outlet'],
  },
  {
    canonical: 'TOut Qty',
    aliases: ['to qty', 'tout qty', 'transfer out qty'],
  },
  {
    canonical: 'TOut Date',
    aliases: ['to date', 'tout date', 'transfer out date'],
  },
  {
    canonical: 'From Warehouse',
    aliases: ['from wh', 'from warehouse', 'gudang asal'],
  },
  {
    canonical: 'To Warehouse',
    aliases: ['to wh', 'to warehouse', 'gudang tujuan'],
  },
  {
    canonical: 'Status',
    aliases: ['status', 'itr status', 'status aktif', 'status barang', 'document status'],
  },
  {
    canonical: 'Remarks',
    aliases: ['remarks', 'itr remarks', 'keterangan', 'catatan', 'notes'],
  },
  {
    canonical: 'ITR Qty',
    aliases: ['itr qty', 'total quantity'],
  },
];

export interface SemanticAlignmentResult {
  canonicalByDatasetAndCol: Map<string, Map<string, string>>;
  unifiedColumns: string[];
  matchReport: ColumnMatchReportItem[];
  hasOverlap: boolean;
  ambiguousNote?: string;
}

/**
 * Aligns column names across 2+ datasets using exact matches, learned user aliases,
 * and built-in semantic families (e.g. Kode Barang <-> Item Code, Nama Barang <-> Description, Qty Masuk <-> Quantity).
 */
export function alignColumnsAcrossDatasets(
  datasets: AiDataset[],
  learnedAliases: Array<{ from: string; to: string }> = []
): SemanticAlignmentResult {
  const learnedMap = new Map<string, string>();
  for (const a of learnedAliases) {
    if (a.from.trim() && a.to.trim()) {
      learnedMap.set(normHeader(a.from), a.to.trim());
    }
  }

  // First dataset establishes preferred human-readable label for any semantic family it contains
  const familyPreferredLabel = new Map<string, string>();

  const findSemanticFamily = (rawCol: string): SemanticColumnFamily | null => {
    const n = normHeader(rawCol);
    for (const fam of SEMANTIC_FAMILIES) {
      if (fam.aliases.includes(n)) return fam;
    }
    return null;
  };

  if (datasets.length > 0) {
    for (const col of datasets[0].columns) {
      const fam = findSemanticFamily(col);
      if (fam && !familyPreferredLabel.has(fam.canonical)) {
        // Prefer standard canonical label for well-known SAP/warehouse pairs, or dataset 1's label for Kode Barang/Nama Barang/Qty
        const preserveFirst = ['Kode Barang', 'Nama Barang', 'Qty', 'Harga', 'Kategori'].includes(
          fam.canonical
        );
        familyPreferredLabel.set(fam.canonical, preserveFirst ? col : fam.canonical);
      }
    }
  }

  const canonicalByDatasetAndCol = new Map<string, Map<string, string>>();
  const unifiedColumns: string[] = [];
  const unifiedNormSet = new Map<string, string>();
  const matchReport: ColumnMatchReportItem[] = [];
  const datasetCanonicalSets: Array<Set<string>> = [];

  for (let dIdx = 0; dIdx < datasets.length; dIdx += 1) {
    const ds = datasets[dIdx];
    const colMap = new Map<string, string>();
    const dsCanonSet = new Set<string>();
    const usedInThisDataset = new Set<string>();

    for (const rawCol of ds.columns) {
      const n = normHeader(rawCol);
      let target = rawCol;
      let confidence: ColumnMatchReportItem['confidence'] = 'exact';

      // 1. Check learned aliases
      const learnedTarget = learnedMap.get(n);
      if (learnedTarget) {
        target = learnedTarget;
        confidence = 'learned';
      } else {
        // 2. Check semantic family
        const fam = findSemanticFamily(rawCol);
        if (fam) {
          const preferred = familyPreferredLabel.get(fam.canonical) ?? fam.canonical;
          // Only map to semantic target if it doesn't collide with another distinct column in the SAME dataset
          if (!usedInThisDataset.has(normHeader(preferred))) {
            target = preferred;
            if (normHeader(rawCol) !== normHeader(preferred)) {
              confidence = 'semantic';
            }
          }
        }
      }

      const normTarget = normHeader(target);
      const existingCanon = unifiedNormSet.get(normTarget);
      if (existingCanon) {
        target = existingCanon;
      } else {
        unifiedNormSet.set(normTarget, target);
        unifiedColumns.push(target);
      }

      colMap.set(rawCol, target);
      usedInThisDataset.add(normHeader(target));
      dsCanonSet.add(normHeader(target));

      if (dIdx > 0 && confidence !== 'exact') {
        matchReport.push({
          sourceName: ds.name,
          originalColumn: rawCol,
          canonicalColumn: target,
          confidence,
        });
      }
    }

    canonicalByDatasetAndCol.set(ds.id, colMap);
    datasetCanonicalSets.push(dsCanonSet);
  }

  // Detect whether datasets share at least 1 meaningful overlapping column (excluding "No")
  let hasOverlap = datasets.length <= 1;
  if (datasets.length >= 2) {
    const firstSet = datasetCanonicalSets[0];
    for (let i = 1; i < datasetCanonicalSets.length; i += 1) {
      for (const colKey of datasetCanonicalSets[i]) {
        if (colKey !== 'no' && colKey !== 'row no' && firstSet.has(colKey)) {
          hasOverlap = true;
          break;
        }
      }
    }
  }

  let ambiguousNote: string | undefined;
  if (!hasOverlap && datasets.length >= 2) {
    ambiguousNote = `Tidak ditemukan kolom yang sama atau setara antara "${datasets[0].name}" (${datasets[0].columns.slice(0, 4).join(', ')}) dan "${datasets[1].name}" (${datasets[1].columns.slice(0, 4).join(', ')}).`;
  }

  return {
    canonicalByDatasetAndCol,
    unifiedColumns,
    matchReport,
    hasOverlap,
    ambiguousNote,
  };
}
