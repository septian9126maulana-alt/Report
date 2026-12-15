import React, { createContext, useCallback, useContext, useMemo, useRef, useState } from 'react';
import {
  createDefaultAppCustomization,
  slugifyColumnKey,
  type AppCustomization,
  type CustomColumnDef,
  type CustomColumnType,
  type CustomNavItemOverride,
  type CustomTableDef,
  type CustomTableRow,
} from '../types/customization';
import type { KpiFilter } from '../types/transfer';

export interface CreateCustomTableInput {
  label: string;
  subtitle: string;
  groupId: string;
  columns: Array<{ label: string; type: CustomColumnType }>;
}

export interface ManualEditContextValue {
  editMode: boolean;
  setEditMode: (next: boolean) => void;
  toggleEditMode: () => void;
  isSaving: boolean;
  hasUnsavedChanges: boolean;
  lastSavedAt: string | null;
  saveChanges: (options?: { exitAfterSave?: boolean }) => Promise<boolean>;
  registerDraftFlusher: (flusher: () => void) => () => void;
  markDirty: () => void;
  customization: AppCustomization;
  updateBrand: (title: string, subtitle: string) => void;
  renameGroup: (groupId: string, label: string) => void;
  addGroup: (label: string) => string | null;
  deleteGroup: (groupId: string) => void;
  moveGroup: (groupId: string, dir: -1 | 1) => void;
  updateNavItem: (tabId: string, patch: Partial<CustomNavItemOverride>) => void;
  reorderNavItemsInGroup: (orderedTabIds: string[]) => void;
  renameKpiLabel: (kpiKey: KpiFilter, label: string) => void;
  getColumnLabel: (tableKey: string, colKey: string, fallback: string) => string;
  renameColumnHeader: (tableKey: string, colKey: string, label: string) => void;
  isColumnHidden: (tableKey: string, colKey: string) => boolean;
  getHiddenColumns: (tableKey: string) => string[];
  toggleHideColumn: (tableKey: string, colKey: string) => void;
  restoreAllHiddenColumns: (tableKey: string) => void;
  addCustomTable: (input: CreateCustomTableInput) => CustomTableDef;
  updateCustomTableMeta: (
    tableId: string,
    patch: Partial<Pick<CustomTableDef, 'label' | 'subtitle' | 'groupId'>>
  ) => void;
  deleteCustomTable: (tableId: string) => void;
  addCustomTableColumn: (tableId: string, label: string, type: CustomColumnType) => void;
  renameCustomTableColumn: (tableId: string, colKey: string, label: string) => void;
  deleteCustomTableColumn: (tableId: string, colKey: string) => void;
  updateCustomTableCell: (
    tableId: string,
    rowId: string,
    colKey: string,
    value: string
  ) => Promise<void>;
  bulkUpdateCustomTableCells: (
    tableId: string,
    updates: Array<{ rowId: string; colKey: string; value: string }>
  ) => Promise<void>;
  appendCustomTableRows: (
    tableId: string,
    rows: Array<Record<string, unknown>>,
    mode?: 'append' | 'replace'
  ) => Promise<number>;
  bulkDeleteCustomTableRows: (tableId: string, ids: string[]) => Promise<number>;
  resetCustomTableRows: (tableId: string) => Promise<void>;
  resetCustomization: (keepCustomTables: boolean) => void;
}

const DEFAULT_CUSTOMIZATION = createDefaultAppCustomization();

const FALLBACK_CONTEXT: ManualEditContextValue = {
  editMode: false,
  setEditMode: () => {},
  toggleEditMode: () => {},
  isSaving: false,
  hasUnsavedChanges: false,
  lastSavedAt: null,
  saveChanges: async () => true,
  registerDraftFlusher: () => () => {},
  markDirty: () => {},
  customization: DEFAULT_CUSTOMIZATION,
  updateBrand: () => {},
  renameGroup: () => {},
  addGroup: () => null,
  deleteGroup: () => {},
  moveGroup: () => {},
  updateNavItem: () => {},
  reorderNavItemsInGroup: () => {},
  renameKpiLabel: () => {},
  getColumnLabel: (_t, _c, fallback) => fallback,
  renameColumnHeader: () => {},
  isColumnHidden: () => false,
  getHiddenColumns: () => [],
  toggleHideColumn: () => {},
  restoreAllHiddenColumns: () => {},
  addCustomTable: () => ({
    id: 'custom:empty',
    label: 'Tabel',
    subtitle: '',
    groupId: 'Laporan',
    columns: [],
    rows: [],
    createdAt: '',
    updatedAt: '',
  }),
  updateCustomTableMeta: () => {},
  deleteCustomTable: () => {},
  addCustomTableColumn: () => {},
  renameCustomTableColumn: () => {},
  deleteCustomTableColumn: () => {},
  updateCustomTableCell: async () => {},
  bulkUpdateCustomTableCells: async () => {},
  appendCustomTableRows: async () => 0,
  bulkDeleteCustomTableRows: async () => 0,
  resetCustomTableRows: async () => {},
  resetCustomization: () => {},
};

const ManualEditContext = createContext<ManualEditContextValue>(FALLBACK_CONTEXT);

interface ManualEditProviderProps {
  customization: AppCustomization;
  onSaveCustomization: (
    next: AppCustomization
  ) => Promise<{ savedTo: 'cloud' | 'local'; savedAt: string } | void>;
  onNotify?: (msg: string) => void;
  children: React.ReactNode;
}

function coerceCustomCellValue(type: CustomColumnType, raw: unknown): string | number {
  if (type === 'number' || type === 'decimal') {
    if (typeof raw === 'number') return Number.isFinite(raw) ? raw : 0;
    const cleaned = String(raw ?? '')
      .trim()
      .replace(/,/g, '');
    if (!cleaned) return 0;
    const parsed = Number.parseFloat(cleaned);
    return Number.isFinite(parsed) ? parsed : 0;
  }
  return raw === undefined || raw === null ? '' : String(raw);
}

function makeShortId(prefix: string): string {
  return `${prefix}_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 6)}`;
}

export function ManualEditProvider({
  customization,
  onSaveCustomization,
  onNotify,
  children,
}: ManualEditProviderProps) {
  const [editMode, setEditMode] = useState(false);
  const [isSaving, setIsSaving] = useState(false);
  const [hasUnsavedChanges, setHasUnsavedChanges] = useState(false);
  const [lastSavedAt, setLastSavedAt] = useState<string | null>(null);
  const latestRef = useRef<AppCustomization>(customization);
  latestRef.current = customization;
  const draftFlushersRef = useRef<Set<() => void>>(new Set());
  const flushingDraftsRef = useRef(false);

  const registerDraftFlusher = useCallback((flusher: () => void) => {
    draftFlushersRef.current.add(flusher);
    return () => {
      draftFlushersRef.current.delete(flusher);
    };
  }, []);

  const markDirty = useCallback(() => {
    setHasUnsavedChanges(true);
  }, []);

  const commit = useCallback(
    async (updater: (prev: AppCustomization) => AppCustomization): Promise<AppCustomization> => {
      const next = updater(latestRef.current);
      latestRef.current = next;
      // When flushing active inline inputs inside saveChanges(), defer the single network write to saveChanges()
      if (flushingDraftsRef.current) {
        return next;
      }
      setHasUnsavedChanges(true);
      try {
        const result = await onSaveCustomization(next);
        if (result && typeof result === 'object' && 'savedAt' in result) {
          setLastSavedAt(result.savedAt);
        }
      } catch (err) {
        onNotify?.(
          err instanceof Error ? err.message : 'Gagal menyimpan perubahan mode edit manual.'
        );
      }
      return next;
    },
    [onSaveCustomization, onNotify]
  );

  const saveChanges = useCallback(
    async (options?: { exitAfterSave?: boolean }): Promise<boolean> => {
      if (isSaving) return false;
      setIsSaving(true);
      try {
        // Flush any open inline inputs (Brand, Group, Menu, KPI, Column Header) synchronously into latestRef
        flushingDraftsRef.current = true;
        try {
          for (const flusher of Array.from(draftFlushersRef.current)) {
            flusher();
          }
        } finally {
          flushingDraftsRef.current = false;
        }

        const result = await onSaveCustomization(latestRef.current);
        const savedAt =
          result && typeof result === 'object' && 'savedAt' in result
            ? result.savedAt
            : new Date().toISOString();
        const savedTo =
          result && typeof result === 'object' && 'savedTo' in result ? result.savedTo : 'local';

        setLastSavedAt(savedAt);
        setHasUnsavedChanges(false);
        onNotify?.(
          savedTo === 'cloud'
            ? 'Perubahan Mode Edit berhasil disimpan ke Cloud.'
            : 'Perubahan Mode Edit berhasil disimpan.'
        );
        if (options?.exitAfterSave) {
          setEditMode(false);
        }
        return true;
      } catch (err) {
        setHasUnsavedChanges(true);
        onNotify?.(
          err instanceof Error ? err.message : 'Gagal menyimpan perubahan Mode Edit. Silakan coba lagi.'
        );
        return false;
      } finally {
        setIsSaving(false);
      }
    },
    [isSaving, onSaveCustomization, onNotify]
  );

  const toggleEditMode = useCallback(() => {
    setEditMode((prev) => {
      if (!prev) {
        setHasUnsavedChanges(false);
      }
      return !prev;
    });
  }, []);

  const updateBrand = useCallback(
    (title: string, subtitle: string) => {
      const cleanTitle = title.trim();
      const cleanSub = subtitle.trim();
      void commit((prev) => ({
        ...prev,
        brandTitle: cleanTitle || prev.brandTitle,
        brandSubtitle: cleanSub,
      }));
    },
    [commit]
  );

  const renameGroup = useCallback(
    (groupId: string, label: string) => {
      const clean = label.trim();
      if (!clean) return;
      void commit((prev) => ({
        ...prev,
        groups: prev.groups.map((g) => (g.id === groupId ? { ...g, label: clean } : g)),
      }));
    },
    [commit]
  );

  const addGroup = useCallback(
    (label: string): string | null => {
      const clean = label.trim().slice(0, 60);
      if (!clean) return null;
      const id = makeShortId('grp');
      void commit((prev) => ({
        ...prev,
        groups: [...prev.groups, { id, label: clean, isCustom: true }],
      }));
      return id;
    },
    [commit]
  );

  const deleteGroup = useCallback(
    (groupId: string) => {
      void commit((prev) => {
        const target = prev.groups.find((g) => g.id === groupId);
        if (!target || !target.isCustom) return prev;
        const fallbackGroupId = prev.groups.find((g) => g.id !== groupId)?.id ?? 'Laporan';
        const nextOverrides: Record<string, CustomNavItemOverride> = {};
        for (const [tabId, ov] of Object.entries(prev.navOverrides)) {
          nextOverrides[tabId] =
            ov.groupId === groupId ? { ...ov, groupId: fallbackGroupId } : ov;
        }
        const nextTables = prev.customTables.map((t) =>
          t.groupId === groupId ? { ...t, groupId: fallbackGroupId } : t
        );
        return {
          ...prev,
          groups: prev.groups.filter((g) => g.id !== groupId),
          navOverrides: nextOverrides,
          customTables: nextTables,
        };
      });
    },
    [commit]
  );

  const moveGroup = useCallback(
    (groupId: string, dir: -1 | 1) => {
      void commit((prev) => {
        const idx = prev.groups.findIndex((g) => g.id === groupId);
        if (idx === -1) return prev;
        const targetIdx = idx + dir;
        if (targetIdx < 0 || targetIdx >= prev.groups.length) return prev;
        const nextGroups = [...prev.groups];
        const [item] = nextGroups.splice(idx, 1);
        nextGroups.splice(targetIdx, 0, item);
        return { ...prev, groups: nextGroups };
      });
    },
    [commit]
  );

  const updateNavItem = useCallback(
    (tabId: string, patch: Partial<CustomNavItemOverride>) => {
      void commit((prev) => {
        const existing = prev.navOverrides[tabId] ?? {};
        const nextOverrides = {
          ...prev.navOverrides,
          [tabId]: { ...existing, ...patch },
        };
        // Also keep customTable metadata in sync if tabId is a custom table
        const nextCustomTables = tabId.startsWith('custom:')
          ? prev.customTables.map((t) =>
              t.id === tabId
                ? {
                    ...t,
                    label: patch.label?.trim() || t.label,
                    subtitle: patch.subtitle !== undefined ? patch.subtitle : t.subtitle,
                    groupId: patch.groupId || t.groupId,
                    updatedAt: new Date().toISOString(),
                  }
                : t
            )
          : prev.customTables;
        return {
          ...prev,
          navOverrides: nextOverrides,
          customTables: nextCustomTables,
        };
      });
    },
    [commit]
  );

  const reorderNavItemsInGroup = useCallback(
    (orderedTabIds: string[]) => {
      void commit((prev) => {
        const nextOverrides = { ...prev.navOverrides };
        orderedTabIds.forEach((tabId, index) => {
          nextOverrides[tabId] = {
            ...(nextOverrides[tabId] ?? {}),
            order: index + 1,
          };
        });
        return {
          ...prev,
          navOverrides: nextOverrides,
        };
      });
    },
    [commit]
  );

  const renameKpiLabel = useCallback(
    (kpiKey: KpiFilter, label: string) => {
      const clean = label.trim();
      void commit((prev) => {
        const nextKpi = { ...prev.kpiLabels };
        if (clean) {
          nextKpi[kpiKey] = clean.slice(0, 60);
        } else {
          delete nextKpi[kpiKey];
        }
        return { ...prev, kpiLabels: nextKpi };
      });
    },
    [commit]
  );

  const getColumnLabel = useCallback(
    (tableKey: string, colKey: string, fallback: string) => {
      return customization.columnLabelOverrides[tableKey]?.[colKey] || fallback;
    },
    [customization.columnLabelOverrides]
  );

  const renameColumnHeader = useCallback(
    (tableKey: string, colKey: string, label: string) => {
      const clean = label.trim();
      void commit((prev) => {
        const currentTableMap = { ...(prev.columnLabelOverrides[tableKey] ?? {}) };
        if (clean) {
          currentTableMap[colKey] = clean.slice(0, 80);
        } else {
          delete currentTableMap[colKey];
        }
        const nextMap = { ...prev.columnLabelOverrides };
        if (Object.keys(currentTableMap).length > 0) {
          nextMap[tableKey] = currentTableMap;
        } else {
          delete nextMap[tableKey];
        }
        // If this tableKey matches a custom table label or id, keep its column definition label synced too
        const nextCustomTables = prev.customTables.map((t) => {
          if (t.label !== tableKey && t.id !== tableKey) return t;
          return {
            ...t,
            columns: t.columns.map((c) =>
              c.key === colKey && clean ? { ...c, label: clean.slice(0, 80) } : c
            ),
            updatedAt: new Date().toISOString(),
          };
        });
        return {
          ...prev,
          columnLabelOverrides: nextMap,
          customTables: nextCustomTables,
        };
      });
    },
    [commit]
  );

  const isColumnHidden = useCallback(
    (tableKey: string, colKey: string) => {
      return Boolean(customization.hiddenColumns[tableKey]?.includes(colKey));
    },
    [customization.hiddenColumns]
  );

  const getHiddenColumns = useCallback(
    (tableKey: string) => {
      return customization.hiddenColumns[tableKey] ?? [];
    },
    [customization.hiddenColumns]
  );

  const toggleHideColumn = useCallback(
    (tableKey: string, colKey: string) => {
      void commit((prev) => {
        const existing = prev.hiddenColumns[tableKey] ?? [];
        const has = existing.includes(colKey);
        const nextList = has ? existing.filter((k) => k !== colKey) : [...existing, colKey];
        const nextHidden = { ...prev.hiddenColumns };
        if (nextList.length > 0) {
          nextHidden[tableKey] = nextList;
        } else {
          delete nextHidden[tableKey];
        }
        return { ...prev, hiddenColumns: nextHidden };
      });
    },
    [commit]
  );

  const restoreAllHiddenColumns = useCallback(
    (tableKey: string) => {
      void commit((prev) => {
        if (!prev.hiddenColumns[tableKey]?.length) return prev;
        const nextHidden = { ...prev.hiddenColumns };
        delete nextHidden[tableKey];
        return { ...prev, hiddenColumns: nextHidden };
      });
    },
    [commit]
  );

  const addCustomTable = useCallback(
    (input: CreateCustomTableInput): CustomTableDef => {
      const nowIso = new Date().toISOString();
      const id = `custom:${makeShortId('tbl')}`;
      const existingKeys = new Set<string>();
      const columns: CustomColumnDef[] = [];
      for (const col of input.columns) {
        const lbl = col.label.trim();
        if (!lbl) continue;
        const key = slugifyColumnKey(lbl, existingKeys);
        existingKeys.add(key);
        columns.push({
          key,
          label: lbl.slice(0, 80),
          type: col.type,
          width: col.type === 'number' || col.type === 'decimal' ? '120px' : '160px',
        });
      }
      if (columns.length === 0) {
        columns.push({ key: 'kolom_1', label: 'Kolom 1', type: 'text', width: '160px' });
      }
      const newTable: CustomTableDef = {
        id,
        label: input.label.trim().slice(0, 80) || 'Tabel Baru',
        subtitle: input.subtitle.trim().slice(0, 160) || 'Tabel spreadsheet kustom manual',
        groupId: input.groupId || 'Laporan',
        columns,
        rows: [],
        createdAt: nowIso,
        updatedAt: nowIso,
      };
      void commit((prev) => ({
        ...prev,
        customTables: [...prev.customTables, newTable],
      }));
      return newTable;
    },
    [commit]
  );

  const updateCustomTableMeta = useCallback(
    (tableId: string, patch: Partial<Pick<CustomTableDef, 'label' | 'subtitle' | 'groupId'>>) => {
      void commit((prev) => ({
        ...prev,
        customTables: prev.customTables.map((t) =>
          t.id === tableId
            ? {
                ...t,
                label: patch.label !== undefined ? patch.label.trim() || t.label : t.label,
                subtitle: patch.subtitle !== undefined ? patch.subtitle.trim() : t.subtitle,
                groupId: patch.groupId ?? t.groupId,
                updatedAt: new Date().toISOString(),
              }
            : t
        ),
      }));
    },
    [commit]
  );

  const deleteCustomTable = useCallback(
    (tableId: string) => {
      void commit((prev) => {
        const nextOverrides = { ...prev.navOverrides };
        delete nextOverrides[tableId];
        return {
          ...prev,
          navOverrides: nextOverrides,
          customTables: prev.customTables.filter((t) => t.id !== tableId),
        };
      });
    },
    [commit]
  );

  const addCustomTableColumn = useCallback(
    (tableId: string, label: string, type: CustomColumnType) => {
      const clean = label.trim().slice(0, 80);
      if (!clean) return;
      void commit((prev) => ({
        ...prev,
        customTables: prev.customTables.map((t) => {
          if (t.id !== tableId) return t;
          const existingKeys = new Set(t.columns.map((c) => c.key));
          const key = slugifyColumnKey(clean, existingKeys);
          const newCol: CustomColumnDef = {
            key,
            label: clean,
            type,
            width: type === 'number' || type === 'decimal' ? '120px' : '160px',
          };
          const defaultVal = type === 'number' || type === 'decimal' ? 0 : '';
          return {
            ...t,
            columns: [...t.columns, newCol],
            rows: t.rows.map((r) => ({ ...r, [key]: defaultVal })),
            updatedAt: new Date().toISOString(),
          };
        }),
      }));
    },
    [commit]
  );

  const renameCustomTableColumn = useCallback(
    (tableId: string, colKey: string, label: string) => {
      const clean = label.trim().slice(0, 80);
      if (!clean) return;
      void commit((prev) => ({
        ...prev,
        customTables: prev.customTables.map((t) =>
          t.id === tableId
            ? {
                ...t,
                columns: t.columns.map((c) => (c.key === colKey ? { ...c, label: clean } : c)),
                updatedAt: new Date().toISOString(),
              }
            : t
        ),
      }));
    },
    [commit]
  );

  const deleteCustomTableColumn = useCallback(
    (tableId: string, colKey: string) => {
      void commit((prev) => ({
        ...prev,
        customTables: prev.customTables.map((t) => {
          if (t.id !== tableId || t.columns.length <= 1) return t;
          const nextCols = t.columns.filter((c) => c.key !== colKey);
          const nextRows = t.rows.map((r) => {
            const copy = { ...r };
            delete copy[colKey];
            return copy;
          });
          return {
            ...t,
            columns: nextCols,
            rows: nextRows,
            updatedAt: new Date().toISOString(),
          };
        }),
      }));
    },
    [commit]
  );

  const updateCustomTableCell = useCallback(
    async (tableId: string, rowId: string, colKey: string, value: string) => {
      const nowIso = new Date().toISOString();
      await commit((prev) => ({
        ...prev,
        customTables: prev.customTables.map((t) => {
          if (t.id !== tableId) return t;
          const col = t.columns.find((c) => c.key === colKey);
          const coerced = col ? coerceCustomCellValue(col.type, value) : value;
          return {
            ...t,
            rows: t.rows.map((r) =>
              r.id === rowId ? { ...r, [colKey]: coerced, updatedAt: nowIso } : r
            ),
            updatedAt: nowIso,
          };
        }),
      }));
    },
    [commit]
  );

  const bulkUpdateCustomTableCells = useCallback(
    async (tableId: string, updates: Array<{ rowId: string; colKey: string; value: string }>) => {
      if (updates.length === 0) return;
      const nowIso = new Date().toISOString();
      const byRow = new Map<string, Array<{ colKey: string; value: string }>>();
      for (const u of updates) {
        const list = byRow.get(u.rowId) ?? [];
        list.push({ colKey: u.colKey, value: u.value });
        byRow.set(u.rowId, list);
      }
      await commit((prev) => ({
        ...prev,
        customTables: prev.customTables.map((t) => {
          if (t.id !== tableId) return t;
          const colTypeMap = new Map(t.columns.map((c) => [c.key, c.type]));
          return {
            ...t,
            rows: t.rows.map((r) => {
              const rowUpdates = byRow.get(r.id);
              if (!rowUpdates) return r;
              const nextRow: CustomTableRow = { ...r, updatedAt: nowIso };
              for (const u of rowUpdates) {
                const cType = colTypeMap.get(u.colKey) ?? 'text';
                nextRow[u.colKey] = coerceCustomCellValue(cType, u.value);
              }
              return nextRow;
            }),
            updatedAt: nowIso,
          };
        }),
      }));
    },
    [commit]
  );

  const appendCustomTableRows = useCallback(
    async (
      tableId: string,
      rows: Array<Record<string, unknown>>,
      mode: 'append' | 'replace' = 'append'
    ): Promise<number> => {
      const nowIso = new Date().toISOString();
      let insertedCount = 0;
      await commit((prev) => ({
        ...prev,
        customTables: prev.customTables.map((t) => {
          if (t.id !== tableId) return t;
          const startNo = mode === 'replace' ? 0 : t.rows.length;
          const prepared: CustomTableRow[] = rows.map((raw, idx) => {
            const row: CustomTableRow = {
              id: makeShortId('crow'),
              rowNo: startNo + idx + 1,
              updatedAt: nowIso,
            };
            for (const col of t.columns) {
              row[col.key] = coerceCustomCellValue(col.type, raw[col.key]);
            }
            return row;
          });
          insertedCount = prepared.length;
          return {
            ...t,
            rows: mode === 'replace' ? prepared : [...t.rows, ...prepared],
            updatedAt: nowIso,
          };
        }),
      }));
      return insertedCount;
    },
    [commit]
  );

  const bulkDeleteCustomTableRows = useCallback(
    async (tableId: string, ids: string[]): Promise<number> => {
      if (ids.length === 0) return 0;
      const idSet = new Set(ids);
      let deletedCount = 0;
      const nowIso = new Date().toISOString();
      await commit((prev) => ({
        ...prev,
        customTables: prev.customTables.map((t) => {
          if (t.id !== tableId) return t;
          const remaining = t.rows.filter((r) => !idSet.has(r.id));
          deletedCount = t.rows.length - remaining.length;
          return {
            ...t,
            rows: remaining.map((r, i) => ({ ...r, rowNo: i + 1 })),
            updatedAt: nowIso,
          };
        }),
      }));
      return deletedCount;
    },
    [commit]
  );

  const resetCustomTableRows = useCallback(
    async (tableId: string): Promise<void> => {
      const nowIso = new Date().toISOString();
      await commit((prev) => ({
        ...prev,
        customTables: prev.customTables.map((t) =>
          t.id === tableId ? { ...t, rows: [], updatedAt: nowIso } : t
        ),
      }));
    },
    [commit]
  );

  const resetCustomization = useCallback(
    (keepCustomTables: boolean) => {
      void commit((prev) => {
        const fresh = createDefaultAppCustomization();
        return {
          ...fresh,
          customTables: keepCustomTables ? prev.customTables : [],
          updatedAt: new Date().toISOString(),
        };
      });
    },
    [commit]
  );

  const contextValue = useMemo<ManualEditContextValue>(
    () => ({
      editMode,
      setEditMode,
      toggleEditMode,
      isSaving,
      hasUnsavedChanges,
      lastSavedAt,
      saveChanges,
      registerDraftFlusher,
      markDirty,
      customization,
      updateBrand,
      renameGroup,
      addGroup,
      deleteGroup,
      moveGroup,
      updateNavItem,
      reorderNavItemsInGroup,
      renameKpiLabel,
      getColumnLabel,
      renameColumnHeader,
      isColumnHidden,
      getHiddenColumns,
      toggleHideColumn,
      restoreAllHiddenColumns,
      addCustomTable,
      updateCustomTableMeta,
      deleteCustomTable,
      addCustomTableColumn,
      renameCustomTableColumn,
      deleteCustomTableColumn,
      updateCustomTableCell,
      bulkUpdateCustomTableCells,
      appendCustomTableRows,
      bulkDeleteCustomTableRows,
      resetCustomTableRows,
      resetCustomization,
    }),
    [
      editMode,
      toggleEditMode,
      isSaving,
      hasUnsavedChanges,
      lastSavedAt,
      saveChanges,
      registerDraftFlusher,
      markDirty,
      customization,
      updateBrand,
      renameGroup,
      addGroup,
      deleteGroup,
      moveGroup,
      updateNavItem,
      reorderNavItemsInGroup,
      renameKpiLabel,
      getColumnLabel,
      renameColumnHeader,
      isColumnHidden,
      getHiddenColumns,
      toggleHideColumn,
      restoreAllHiddenColumns,
      addCustomTable,
      updateCustomTableMeta,
      deleteCustomTable,
      addCustomTableColumn,
      renameCustomTableColumn,
      deleteCustomTableColumn,
      updateCustomTableCell,
      bulkUpdateCustomTableCells,
      appendCustomTableRows,
      bulkDeleteCustomTableRows,
      resetCustomTableRows,
      resetCustomization,
    ]
  );

  return (
    <ManualEditContext.Provider value={contextValue}>
      {children}
    </ManualEditContext.Provider>
  );
}

export function useManualEdit(): ManualEditContextValue {
  return useContext(ManualEditContext);
}
