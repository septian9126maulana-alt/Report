import type { KpiFilter } from './transfer';

export interface CustomNavGroup {
  id: string;
  label: string;
  isCustom?: boolean;
}

export interface CustomNavItemOverride {
  label?: string;
  subtitle?: string;
  groupId?: string;
  hidden?: boolean;
  order?: number;
}

export type CustomColumnType = 'text' | 'number' | 'decimal' | 'date' | 'status';

export interface CustomColumnDef {
  key: string;
  label: string;
  type: CustomColumnType;
  width?: string;
}

export interface CustomTableRow {
  id: string;
  rowNo: number;
  updatedAt: string;
  [key: string]: string | number;
}

export interface CustomTableDef {
  id: string;
  label: string;
  subtitle: string;
  groupId: string;
  columns: CustomColumnDef[];
  rows: CustomTableRow[];
  createdAt: string;
  updatedAt: string;
}

export interface AppCustomization {
  brandTitle: string;
  brandSubtitle: string;
  groups: CustomNavGroup[];
  navOverrides: Record<string, CustomNavItemOverride>;
  kpiLabels: Partial<Record<KpiFilter, string>>;
  /** tableKey (grid title or tab id) -> colKey -> renamed label */
  columnLabelOverrides: Record<string, Record<string, string>>;
  /** tableKey (grid title or tab id) -> hidden column keys */
  hiddenColumns: Record<string, string[]>;
  /** User-created custom spreadsheet tabs */
  customTables: CustomTableDef[];
  updatedAt: string;
}

export const DEFAULT_NAV_GROUPS_CONFIG: CustomNavGroup[] = [
  { id: 'Operasional', label: 'Operasional' },
  { id: 'Laporan', label: 'Laporan' },
  { id: 'Master Data', label: 'Master Data' },
  { id: 'Analitik', label: 'Analitik' },
  { id: 'Asisten', label: 'Asisten' },
];

export const DEFAULT_KPI_LABELS: Record<KpiFilter, string> = {
  ALL: 'Total Dokumen ITR',
  Open: 'Belum TOut (Open)',
  TIn: 'Dalam Perjalanan (TIn)',
  Closed: 'TIn Selesai (Closed)',
  'Cancel Y': 'Dibatalkan (Cancel Y)',
};

export function createDefaultAppCustomization(): AppCustomization {
  return {
    brandTitle: 'PT. YUNA ASIA',
    brandSubtitle: 'ITR · TOut · TIn',
    groups: DEFAULT_NAV_GROUPS_CONFIG.map((g) => ({ ...g })),
    navOverrides: {},
    kpiLabels: {},
    columnLabelOverrides: {},
    hiddenColumns: {},
    customTables: [],
    updatedAt: new Date(0).toISOString(),
  };
}

export function normalizeAppCustomization(raw: unknown): AppCustomization {
  const base = createDefaultAppCustomization();
  if (!raw || typeof raw !== 'object') return base;
  const obj = raw as Partial<AppCustomization>;

  const rawBrandTitle =
    typeof obj.brandTitle === 'string' && obj.brandTitle.trim()
      ? obj.brandTitle.trim().slice(0, 80)
      : base.brandTitle;
  const brandTitle =
    rawBrandTitle === 'PT. GPD' || rawBrandTitle === 'PT. GPS' ? 'PT. YUNA ASIA' : rawBrandTitle;
  const brandSubtitle =
    typeof obj.brandSubtitle === 'string'
      ? obj.brandSubtitle.trim().slice(0, 100)
      : base.brandSubtitle;

  // Ensure all default groups exist even if renamed, while preserving order & custom groups
  const rawGroups = Array.isArray(obj.groups) ? obj.groups : [];
  const seenGroupIds = new Set<string>();
  const groups: CustomNavGroup[] = [];
  for (const g of rawGroups) {
    if (!g || typeof g !== 'object') continue;
    const id = typeof g.id === 'string' ? g.id.trim().slice(0, 60) : '';
    const label = typeof g.label === 'string' ? g.label.trim().slice(0, 60) : '';
    if (!id || !label || seenGroupIds.has(id)) continue;
    seenGroupIds.add(id);
    groups.push({ id, label, isCustom: Boolean(g.isCustom) });
  }
  for (const def of DEFAULT_NAV_GROUPS_CONFIG) {
    if (!seenGroupIds.has(def.id)) {
      seenGroupIds.add(def.id);
      groups.push({ ...def });
    }
  }

  const navOverrides: Record<string, CustomNavItemOverride> = {};
  if (obj.navOverrides && typeof obj.navOverrides === 'object') {
    for (const [tabId, ov] of Object.entries(obj.navOverrides)) {
      if (!ov || typeof ov !== 'object') continue;
      const clean: CustomNavItemOverride = {};
      if (typeof ov.label === 'string' && ov.label.trim()) clean.label = ov.label.trim().slice(0, 80);
      if (typeof ov.subtitle === 'string') clean.subtitle = ov.subtitle.trim().slice(0, 160);
      if (typeof ov.groupId === 'string' && seenGroupIds.has(ov.groupId)) clean.groupId = ov.groupId;
      if (typeof ov.hidden === 'boolean') clean.hidden = ov.hidden;
      if (typeof ov.order === 'number' && Number.isFinite(ov.order)) clean.order = ov.order;
      if (Object.keys(clean).length > 0) navOverrides[tabId] = clean;
    }
  }

  const kpiLabels: Partial<Record<KpiFilter, string>> = {};
  if (obj.kpiLabels && typeof obj.kpiLabels === 'object') {
    const validKeys: KpiFilter[] = ['ALL', 'Open', 'TIn', 'Closed', 'Cancel Y'];
    for (const k of validKeys) {
      const val = obj.kpiLabels[k];
      if (typeof val === 'string' && val.trim()) {
        kpiLabels[k] = val.trim().slice(0, 60);
      }
    }
  }

  const columnLabelOverrides: Record<string, Record<string, string>> = {};
  if (obj.columnLabelOverrides && typeof obj.columnLabelOverrides === 'object') {
    for (const [tblKey, colMap] of Object.entries(obj.columnLabelOverrides)) {
      if (!colMap || typeof colMap !== 'object') continue;
      const cleanMap: Record<string, string> = {};
      for (const [colKey, label] of Object.entries(colMap)) {
        if (typeof label === 'string' && label.trim()) {
          cleanMap[colKey] = label.trim().slice(0, 80);
        }
      }
      if (Object.keys(cleanMap).length > 0) columnLabelOverrides[tblKey] = cleanMap;
    }
  }

  const hiddenColumns: Record<string, string[]> = {};
  if (obj.hiddenColumns && typeof obj.hiddenColumns === 'object') {
    for (const [tblKey, cols] of Object.entries(obj.hiddenColumns)) {
      if (!Array.isArray(cols)) continue;
      const cleanCols = Array.from(
        new Set(cols.filter((c): c is string => typeof c === 'string' && c.trim().length > 0))
      );
      if (cleanCols.length > 0) hiddenColumns[tblKey] = cleanCols;
    }
  }

  const customTables: CustomTableDef[] = [];
  if (Array.isArray(obj.customTables)) {
    const seenTableIds = new Set<string>();
    for (const tbl of obj.customTables) {
      if (!tbl || typeof tbl !== 'object') continue;
      const id = typeof tbl.id === 'string' ? tbl.id.trim().slice(0, 64) : '';
      const label = typeof tbl.label === 'string' ? tbl.label.trim().slice(0, 80) : '';
      if (!id || !label || seenTableIds.has(id)) continue;
      seenTableIds.add(id);

      const cols: CustomColumnDef[] = [];
      const seenColKeys = new Set<string>();
      if (Array.isArray(tbl.columns)) {
        for (const c of tbl.columns) {
          if (!c || typeof c !== 'object') continue;
          const key = typeof c.key === 'string' ? c.key.trim().slice(0, 64) : '';
          const cLabel = typeof c.label === 'string' ? c.label.trim().slice(0, 80) : '';
          if (!key || !cLabel || seenColKeys.has(key)) continue;
          seenColKeys.add(key);
          const type: CustomColumnType =
            c.type === 'number' || c.type === 'decimal' || c.type === 'date' || c.type === 'status'
              ? c.type
              : 'text';
          cols.push({
            key,
            label: cLabel,
            type,
            width: typeof c.width === 'string' ? c.width : '150px',
          });
        }
      }
      if (cols.length === 0) {
        cols.push({ key: 'col_1', label: 'Kolom 1', type: 'text', width: '160px' });
      }

      const rows: CustomTableRow[] = [];
      if (Array.isArray(tbl.rows)) {
        for (let i = 0; i < tbl.rows.length; i += 1) {
          const r = tbl.rows[i];
          if (!r || typeof r !== 'object') continue;
          const cleanRow: CustomTableRow = {
            id: typeof r.id === 'string' && r.id ? r.id : `crow-${i + 1}`,
            rowNo: typeof r.rowNo === 'number' && Number.isFinite(r.rowNo) ? r.rowNo : i + 1,
            updatedAt:
              typeof r.updatedAt === 'string' && r.updatedAt
                ? r.updatedAt
                : new Date().toISOString(),
          };
          for (const col of cols) {
            const v = (r as Record<string, unknown>)[col.key];
            if (col.type === 'number' || col.type === 'decimal') {
              const num = typeof v === 'number' ? v : Number.parseFloat(String(v ?? '').replace(/,/g, ''));
              cleanRow[col.key] = Number.isFinite(num) ? num : 0;
            } else {
              cleanRow[col.key] = v === undefined || v === null ? '' : String(v);
            }
          }
          rows.push(cleanRow);
        }
      }

      const groupId =
        typeof tbl.groupId === 'string' && seenGroupIds.has(tbl.groupId) ? tbl.groupId : 'Laporan';

      customTables.push({
        id,
        label,
        subtitle: typeof tbl.subtitle === 'string' ? tbl.subtitle.trim().slice(0, 160) : 'Tabel kustom manual',
        groupId,
        columns: cols,
        rows,
        createdAt: typeof tbl.createdAt === 'string' ? tbl.createdAt : new Date().toISOString(),
        updatedAt: typeof tbl.updatedAt === 'string' ? tbl.updatedAt : new Date().toISOString(),
      });
    }
  }

  return {
    brandTitle,
    brandSubtitle,
    groups,
    navOverrides,
    kpiLabels,
    columnLabelOverrides,
    hiddenColumns,
    customTables,
    updatedAt: typeof obj.updatedAt === 'string' ? obj.updatedAt : new Date().toISOString(),
  };
}

export function hasCustomizationEdits(config: AppCustomization): boolean {
  const def = createDefaultAppCustomization();
  if (config.brandTitle !== def.brandTitle || config.brandSubtitle !== def.brandSubtitle) {
    return true;
  }
  if (config.groups.length !== def.groups.length) return true;
  for (let i = 0; i < config.groups.length; i += 1) {
    if (
      config.groups[i].id !== def.groups[i].id ||
      config.groups[i].label !== def.groups[i].label ||
      Boolean(config.groups[i].isCustom) !== Boolean(def.groups[i].isCustom)
    ) {
      return true;
    }
  }
  if (Object.keys(config.navOverrides).length > 0) return true;
  if (Object.keys(config.kpiLabels).length > 0) return true;
  if (Object.keys(config.columnLabelOverrides).length > 0) return true;
  if (Object.keys(config.hiddenColumns).length > 0) return true;
  if (config.customTables.length > 0) return true;
  return false;
}

export function pickNewerCustomization(
  local: AppCustomization,
  remote: AppCustomization
): { chosen: AppCustomization; preferLocal: boolean } {
  const localHasEdits = hasCustomizationEdits(local);
  const remoteHasEdits = hasCustomizationEdits(remote);
  const localTime = Date.parse(local.updatedAt) || 0;
  const remoteTime = Date.parse(remote.updatedAt) || 0;

  if (localHasEdits && !remoteHasEdits) {
    // Only let a clean remote default override local if the remote reset happened strictly AFTER local edits
    if (remoteTime > localTime) {
      return { chosen: remote, preferLocal: false };
    }
    return { chosen: local, preferLocal: true };
  }
  if (!localHasEdits && remoteHasEdits) {
    if (localTime > remoteTime) {
      return { chosen: local, preferLocal: true };
    }
    return { chosen: remote, preferLocal: false };
  }
  if (localTime > remoteTime) {
    return { chosen: local, preferLocal: true };
  }
  return { chosen: remote, preferLocal: false };
}

export function slugifyColumnKey(label: string, existingKeys: Set<string>): string {
  const base =
    label
      .toLowerCase()
      .replace(/[^a-z0-9]+/g, '_')
      .replace(/^_+|_+$/g, '')
      .slice(0, 36) || 'kolom';
  let candidate = base;
  let suffix = 2;
  while (existingKeys.has(candidate) || candidate === 'id' || candidate === 'rowNo' || candidate === 'updatedAt') {
    candidate = `${base}_${suffix}`;
    suffix += 1;
  }
  return candidate;
}
