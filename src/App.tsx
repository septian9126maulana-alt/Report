import React, { useCallback, useDeferredValue, useEffect, useMemo, useRef, useState, useTransition } from 'react';
import {
  ArrowDown,
  ArrowUp,
  BarChart3,
  Building2,
  Check,
  CheckCircle2,
  ClipboardList,
  Cloud,
  Eye,
  EyeOff,
  FileSpreadsheet,
  FolderPlus,
  FolderUp,
  Layers,
  ListChecks,
  Loader2,
  LogOut,
  Menu,
  PackageCheck,
  PanelLeftClose,
  PanelLeftOpen,
  Pencil,
  Plus,
  RefreshCw,
  RotateCcw,
  Save,
  Search,
  Share2,
  Sparkles,
  Store,
  Table2,
  Trash2,
  Truck,
  Wifi,
  WifiOff,
  X,
} from 'lucide-react';
import { useAuth } from './contexts/AuthContext';
import { ManualEditProvider, useManualEdit } from './contexts/ManualEditContext';
import { useRealtimeTransfers } from './hooks/useRealtimeTransfers';
import {
  computeKpiStats,
  ITR_GPS_COLUMNS,
  SO_WHOLESALE_GPS_COLUMNS,
} from './utils/transferLogic';
import {
  countDisplayedReportAllOpenRows,
  countDisplayedReportAllRows,
  REPORT_ALL_MANUAL_LOOKUP_EVENT,
} from './utils/reportAllLogic';
import { TABLE_KEYS, type TableKey } from './lib/tableChunkCodec';
import type { ActiveTab, BuiltinTab, ITRRecord, KpiFilter } from './types/transfer';
import { DEFAULT_KPI_LABELS, type CustomTableDef } from './types/customization';
import { TransferGrid } from './components/TransferGrid';
import { ItrTOutTInReportGrid } from './components/ItrTOutTInReportGrid';
import { SoWholesaleGrid } from './components/SoWholesaleGrid';
import { PoReportGrid } from './components/PoReportGrid';
import { IntercompanyReportGrid } from './components/IntercompanyReportGrid';
import { ReportAllGrid, type ReportAllWriteBackHandlers } from './components/ReportAllGrid';
import { ItrListView } from './components/ItrListView';
import { StoreListView } from './components/StoreListView';
import { WarehouseSummaryView } from './components/WarehouseSummaryView';
import { ReportTabsView } from './components/ReportTabsView';
import { CreateItrModal } from './components/CreateItrModal';
import { ItrDetailDrawer } from './components/ItrDetailDrawer';
import { CloudSyncModal } from './components/CloudSyncModal';
import { AiAssistantView } from './components/AiAssistantView';
import { CreateCustomTableModal } from './components/CreateCustomTableModal';
import { CustomTableGrid } from './components/CustomTableGrid';
import { MultiSheetImportView } from './components/MultiSheetImportView';
import {
  BulkResetTemplatesModal,
  type BulkResetHandlers,
} from './components/BulkResetTemplatesModal';
import type { CurrentTemplateRowCounts, MultiSheetImportHandlers } from './utils/multiSheetImport';

interface NavItemConfig {
  id: ActiveTab;
  label: string;
  group: string;
  subtitle: string;
  icon: React.ComponentType<{ className?: string }>;
  isCustomTable?: boolean;
  hidden?: boolean;
  defaultOrder: number;
}

const BUILTIN_NAV_ITEMS: Array<Omit<NavItemConfig, 'defaultOrder'>> = [
  {
    id: 'itr',
    label: 'ITR YUNA',
    group: 'Operasional',
    subtitle: 'Template 12 kolom ITR YUNA (Document Number s/d Document Status)',
    icon: FileSpreadsheet,
  },
  {
    id: 'itr-gps',
    label: 'ITR GPS',
    group: 'Operasional',
    subtitle: 'Template 19 kolom ITR GPS (Document Number s/d Document Date)',
    icon: FileSpreadsheet,
  },
  {
    id: 'sj-keluar',
    label: 'SJ Keluar (TOut)',
    group: 'Operasional',
    subtitle: 'Penerbitan surat jalan keluar antar gudang',
    icon: Truck,
  },
  {
    id: 'sj-masuk',
    label: 'SJ Masuk (TIn)',
    group: 'Operasional',
    subtitle: 'Konfirmasi penerimaan barang di tujuan',
    icon: PackageCheck,
  },
  {
    id: 'report',
    label: 'ITR - TOut - TIn Report YUNA',
    group: 'Laporan',
    subtitle: 'Rekapitulasi 20 kolom SAP dan sinkronisasi TO',
    icon: Table2,
  },
  {
    id: 'report-gps',
    label: 'ITR - TOut - TIn Report GPS',
    group: 'Laporan',
    subtitle: 'Rekapitulasi 20 kolom SAP GPS (ITR, TOut, TIn & iReap)',
    icon: Table2,
  },
  {
    id: 'so',
    label: 'SO YUNA',
    group: 'Laporan',
    subtitle: 'Template 13 kolom SO YUNA (Document Number s/d BRAND)',
    icon: ClipboardList,
  },
  {
    id: 'so-gps',
    label: 'SO GPS',
    group: 'Laporan',
    subtitle: 'Template 13 kolom SO GPS (Document Number s/d BRAND · sinkron ke SO WHOLESALE GPS)',
    icon: ClipboardList,
  },
  {
    id: 'so-wholesale-yuna',
    label: 'SO WHOLESALE YUNA',
    group: 'Laporan',
    subtitle: 'Rekapitulasi 16 kolom SO & DO Wholesale YUNA (SO Qty & DO Qty)',
    icon: ClipboardList,
  },
  {
    id: 'so-wholesale-gps',
    label: 'SO WHOLESALE GPS',
    group: 'Laporan',
    subtitle: 'Rekapitulasi 16 kolom SO & DO Wholesale GPS (Qty SO & Qty Delivery)',
    icon: ClipboardList,
  },
  {
    id: 'intercompany',
    label: 'Intercompany Report',
    group: 'Laporan',
    subtitle: 'Rekonsiliasi dokumen intercompany 41 kolom',
    icon: Building2,
  },
  {
    id: 'report-all',
    label: 'Report All',
    group: 'Laporan',
    subtitle: 'Isi nomor manual, lalu baris dan kolom lain muncul sesuai kesamaan di semua template',
    icon: Layers,
  },
  {
    id: 'report-all-open',
    label: 'Report All Open',
    group: 'Laporan',
    subtitle: 'Sama seperti Report All, hanya baris status Open yang muncul setelah nomor diisi',
    icon: Layers,
  },
  {
    id: 'so-itr-list',
    label: 'List of SO / ITR',
    group: 'Master Data',
    subtitle: 'Daftar referensi nomor dokumen SAP dan jadwal',
    icon: ListChecks,
  },
  {
    id: 'store-name',
    label: 'Store Name',
    group: 'Master Data',
    subtitle: 'Master 27 kolom gudang SAP (Warehouse Code s/d Creation Date - History)',
    icon: Store,
  },
  {
    id: 'multi-sheet-import',
    label: 'Import Multi-Sheet',
    group: 'Master Data',
    subtitle: 'Import file Excel banyak sheet dan otomatis paste ke masing-masing template sesuai nama sheet',
    icon: FolderUp,
  },
  {
    id: 'ringkasan',
    label: 'Ringkasan Gudang',
    group: 'Analitik',
    subtitle: 'Performa volume transfer per Store Name dan Brand',
    icon: BarChart3,
  },
  {
    id: 'ai-assistant',
    label: 'Asisten AI',
    group: 'Asisten',
    subtitle: 'Perintah otomatis pengolahan Excel, template, dan dokumen Word',
    icon: Sparkles,
  },
];

const TAB_REQUIRED_TABLES: Partial<Record<ActiveTab, readonly TableKey[] | 'all'>> = {
  itr: ['itrRecords'],
  'itr-gps': ['itrGpsRecords'],
  'sj-keluar': ['itrRecords'],
  'sj-masuk': ['itrRecords'],
  report: ['itrReportRecords'],
  'report-gps': ['itrReportGpsRecords'],
  so: ['soReportRecords'],
  'so-gps': ['soGpsReportRecords'],
  'so-wholesale-yuna': ['soWholesaleYunaRecords'],
  'so-wholesale-gps': ['soWholesaleGpsRecords'],
  intercompany: ['intercompanyReportRecords'],
  'report-all': 'all',
  'report-all-open': 'all',
  'so-itr-list': ['itrListRecords'],
  'store-name': ['stores'],
  ringkasan: ['itrRecords'],
  'multi-sheet-import': 'all',
  'ai-assistant': 'all',
};

function isTabDataReady(
  tab: ActiveTab,
  readyTables: Record<TableKey, boolean>
): boolean {
  const needed = TAB_REQUIRED_TABLES[tab];
  if (!needed) return true;
  if (needed === 'all') return TABLE_KEYS.every((key) => readyTables[key]);
  return needed.every((key) => readyTables[key]);
}

const ITR_KPI_TABS = new Set<ActiveTab>([
  'itr',
  'itr-gps',
  'report',
  'report-gps',
  'sj-keluar',
  'sj-masuk',
  'ringkasan',
]);

type RealtimeStore = ReturnType<typeof useRealtimeTransfers>;

interface AppWorkspaceProps {
  rt: RealtimeStore;
  bannerMessage: string | null;
  setBannerMessage: React.Dispatch<React.SetStateAction<string | null>>;
  showBanner: (msg: string) => void;
}

function AppWorkspace({ rt, bannerMessage, setBannerMessage, showBanner }: AppWorkspaceProps) {
  const {
    state,
    loading,
    readyTables,
    syncInfo,
    workspaceCode,
    invitedWorkspaceCode,
    workspaceRole,
    switchingWorkspace,
    uploadingToCloud,
    localSummary,
    switchWorkspace,
    uploadLocalToCloud,
    refreshLocalSummary,
    refresh,
    cloudSaveProgress,
    clearCloudSaveError,
    // 1. ITR
    createItr,
    updateItr,
    bulkUpdateItrCells,
    bulkDeleteItr,
    importItrRows,
    syncToFromReport,
    resetItrTable,
    // 1b. ITR GPS
    createItrGps,
    updateItrGps,
    bulkUpdateItrGpsCells,
    bulkDeleteItrGps,
    importItrGpsRows,
    syncGpsToFromReportGps,
    resetItrGpsTable,
    // 2. ITR - TOut - TIn Report
    updateItrReport,
    bulkUpdateItrReportCells,
    bulkDeleteItrReport,
    importItrReportRows,
    resetItrReportTable,
    // 2b. ITR-TOut-TIn Report GPS
    updateItrReportGps,
    bulkUpdateItrReportGpsCells,
    bulkDeleteItrReportGps,
    importItrReportGpsRows,
    resetItrReportGpsTable,
    // 3. SO
    updateSoReport,
    bulkUpdateSoReportCells,
    bulkDeleteSoReport,
    importSoReportRows,
    syncSoItrAndStores,
    syncSoFromIntercompany,
    syncSoFromSoWholesaleYuna,
    resetSoReportTable,
    // 3a. SO GPS (sinkron otomatis ke SO WHOLESALE GPS)
    updateSoGpsReport,
    bulkUpdateSoGpsReportCells,
    bulkDeleteSoGpsReport,
    importSoGpsReportRows,
    syncSoGpsItrAndStores,
    syncSoGpsFromSoWholesaleGps,
    resetSoGpsReportTable,
    // 3b. SO WHOLESALE YUNA
    updateSoWholesaleYuna,
    bulkUpdateSoWholesaleYunaCells,
    bulkDeleteSoWholesaleYuna,
    importSoWholesaleYunaRows,
    resetSoWholesaleYunaTable,
    // 3c. SO WHOLESALE GPS
    updateSoWholesaleGps,
    bulkUpdateSoWholesaleGpsCells,
    bulkDeleteSoWholesaleGps,
    importSoWholesaleGpsRows,
    resetSoWholesaleGpsTable,
    // 4. Intercompany Report
    updateIntercompany,
    bulkUpdateIntercompanyCells,
    bulkDeleteIntercompany,
    importIntercompanyRows,
    resetIntercompanyTable,
    // 5. List of SO / ITR
    updateItrList,
    bulkUpdateItrListCells,
    bulkDeleteItrList,
    importItrListRows,
    syncItrListToTargets,
    resetItrListTable,
    // 6. Store Name
    createStore,
    updateStore,
    bulkUpdateStoreCells,
    bulkDeleteStores,
    importStores,
    syncStoresToTargets,
    resetStoresTable,
  } = rt;

  const {
    editMode,
    toggleEditMode,
    isSaving: isSavingEditMode,
    hasUnsavedChanges: hasUnsavedEditModeChanges,
    saveChanges,
    registerDraftFlusher,
    markDirty: markEditModeDirty,
    customization,
    updateBrand,
    renameGroup,
    addGroup,
    deleteGroup,
    moveGroup,
    updateNavItem,
    reorderNavItemsInGroup,
    renameKpiLabel,
    addCustomTable,
    deleteCustomTable,
    appendCustomTableRows,
    resetCustomTableRows,
    resetCustomization,
  } = useManualEdit();

  const { user, signingIn, authError, signInWithGoogle, signOutUser, clearAuthError } = useAuth();

  const [activeTab, setActiveTab] = useState<ActiveTab>('itr');
  const [, startTransition] = useTransition();
  const [sidebarOpen, setSidebarOpen] = useState(true);
  const [mobileMenuOpen, setMobileMenuOpen] = useState(false);
  const [lookupQuery, setLookupQuery] = useState('');
  const [lookupOpen, setLookupOpen] = useState(false);

  const [kpiFilter, setKpiFilter] = useState<KpiFilter>('ALL');
  const [itrJumpSearch, setItrJumpSearch] = useState('');
  const [createModalOpen, setCreateModalOpen] = useState(false);
  const [cloudModalOpen, setCloudModalOpen] = useState(false);
  const [bulkResetModalOpen, setBulkResetModalOpen] = useState(false);
  const [detailRecordId, setDetailRecordId] = useState<string | null>(null);
  const [detailRecordSource, setDetailRecordSource] = useState<'itr' | 'itr-gps'>('itr');

  // Manual edit inline states
  const [editingBrand, setEditingBrand] = useState(false);
  const [brandTitleDraft, setBrandTitleDraft] = useState('');
  const [brandSubtitleDraft, setBrandSubtitleDraft] = useState('');
  const [editingGroupId, setEditingGroupId] = useState<string | null>(null);
  const [groupDraft, setGroupDraft] = useState('');
  const [editingNavId, setEditingNavId] = useState<ActiveTab | null>(null);
  const [navDraft, setNavDraft] = useState('');
  const [editingKpiKey, setEditingKpiKey] = useState<KpiFilter | null>(null);
  const [kpiDraft, setKpiDraft] = useState('');
  const [addingGroup, setAddingGroup] = useState(false);
  const [newGroupLabel, setNewGroupLabel] = useState('');
  const [createTableModalOpen, setCreateTableModalOpen] = useState(false);
  const [createTableDefaultGroup, setCreateTableDefaultGroup] = useState<string>('Laporan');
  const [confirmResetOpen, setConfirmResetOpen] = useState(false);

  const sidebarNavRef = useRef<HTMLElement>(null);
  const lookupRef = useRef<HTMLDivElement>(null);
  const lookupInputRef = useRef<HTMLInputElement>(null);

  // Flush any open inline edit drafts (Brand, Group, Menu, KPI, New Group) when Save is clicked
  useEffect(() => {
    if (!editMode) return;
    return registerDraftFlusher(() => {
      if (editingBrand) {
        updateBrand(brandTitleDraft, brandSubtitleDraft);
        setEditingBrand(false);
      }
      if (editingGroupId) {
        if (groupDraft.trim()) renameGroup(editingGroupId, groupDraft);
        setEditingGroupId(null);
      }
      if (editingNavId) {
        if (navDraft.trim()) updateNavItem(editingNavId, { label: navDraft.trim() });
        setEditingNavId(null);
      }
      if (editingKpiKey) {
        renameKpiLabel(editingKpiKey, kpiDraft);
        setEditingKpiKey(null);
      }
      if (addingGroup) {
        if (newGroupLabel.trim()) addGroup(newGroupLabel);
        setNewGroupLabel('');
        setAddingGroup(false);
      }
    });
  }, [
    editMode,
    registerDraftFlusher,
    editingBrand,
    brandTitleDraft,
    brandSubtitleDraft,
    updateBrand,
    editingGroupId,
    groupDraft,
    renameGroup,
    editingNavId,
    navDraft,
    updateNavItem,
    editingKpiKey,
    kpiDraft,
    renameKpiLabel,
    addingGroup,
    newGroupLabel,
    addGroup,
  ]);

  // Reset inline edit states when turning off editMode
  useEffect(() => {
    if (!editMode) {
      setEditingBrand(false);
      setEditingGroupId(null);
      setEditingNavId(null);
      setEditingKpiKey(null);
      setAddingGroup(false);
      setConfirmResetOpen(false);
    }
  }, [editMode]);

  useEffect(() => {
    const handleGlobalKeys = (e: KeyboardEvent) => {
      if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === 'k') {
        e.preventDefault();
        setLookupOpen(true);
        lookupInputRef.current?.focus();
      }
      if (editMode && (e.metaKey || e.ctrlKey) && e.key.toLowerCase() === 's') {
        e.preventDefault();
        void saveChanges();
      }
      if (e.key === 'Escape') {
        if (lookupOpen) setLookupOpen(false);
        if (mobileMenuOpen) setMobileMenuOpen(false);
      }
    };
    document.addEventListener('keydown', handleGlobalKeys);
    return () => document.removeEventListener('keydown', handleGlobalKeys);
  }, [editMode, saveChanges, lookupOpen, mobileMenuOpen]);

  useEffect(() => {
    if (!lookupOpen) return;
    const handleOutside = (e: MouseEvent) => {
      if (lookupRef.current && !lookupRef.current.contains(e.target as Node)) {
        setLookupOpen(false);
      }
    };
    document.addEventListener('mousedown', handleOutside);
    return () => document.removeEventListener('mousedown', handleOutside);
  }, [lookupOpen]);

  const kpiStats = useMemo(() => {
    if (activeTab === 'itr-gps') {
      return computeKpiStats(state.itrGpsRecords);
    }
    if (activeTab === 'report') {
      return computeKpiStats(state.itrReportRecords);
    }
    if (activeTab === 'report-gps') {
      return computeKpiStats(state.itrReportGpsRecords);
    }
    return computeKpiStats(state.itrRecords);
  }, [
    activeTab,
    state.itrGpsRecords,
    state.itrReportRecords,
    state.itrReportGpsRecords,
    state.itrRecords,
  ]);

  // Dynamic grouped navigation merging built-in items + user-created custom tables + manual overrides
  const resolvedNavGroups = useMemo(() => {
    const groupIdSet = new Set(customization.groups.map((g) => g.id));
    const fallbackGroupId = customization.groups[0]?.id ?? 'Operasional';

    const allItems: NavItemConfig[] = [
      ...BUILTIN_NAV_ITEMS.map((item, idx) => {
        const ov = customization.navOverrides[item.id];
        const targetGroup =
          ov?.groupId && groupIdSet.has(ov.groupId) ? ov.groupId : item.group;
        return {
          ...item,
          label: ov?.label || item.label,
          subtitle: ov?.subtitle ?? item.subtitle,
          group: groupIdSet.has(targetGroup) ? targetGroup : fallbackGroupId,
          hidden: Boolean(ov?.hidden),
          defaultOrder: ov?.order ?? idx + 1,
        };
      }),
      ...customization.customTables.map((tbl, idx) => {
        const ov = customization.navOverrides[tbl.id];
        const targetGroup =
          ov?.groupId && groupIdSet.has(ov.groupId)
            ? ov.groupId
            : groupIdSet.has(tbl.groupId)
              ? tbl.groupId
              : fallbackGroupId;
        return {
          id: tbl.id as ActiveTab,
          label: ov?.label || tbl.label,
          subtitle: ov?.subtitle ?? tbl.subtitle,
          group: targetGroup,
          icon: Table2,
          isCustomTable: true,
          hidden: Boolean(ov?.hidden),
          defaultOrder: ov?.order ?? 100 + idx + 1,
        };
      }),
    ];

    return customization.groups.map((grp) => {
      const items = allItems
        .filter((item) => item.group === grp.id && (editMode || !item.hidden))
        .sort((a, b) => a.defaultOrder - b.defaultOrder);
      return {
        id: grp.id,
        label: grp.label,
        isCustom: Boolean(grp.isCustom),
        items,
      };
    });
  }, [customization.groups, customization.navOverrides, customization.customTables, editMode]);

  const flatResolvedNavItems = useMemo(
    () => resolvedNavGroups.flatMap((g) => g.items),
    [resolvedNavGroups]
  );

  const deferredStateForCounts = useDeferredValue(state);
  const allTablesReady = TABLE_KEYS.every((key) => readyTables[key]);
  const [reportAllLookupTick, setReportAllLookupTick] = useState(0);
  useEffect(() => {
    const refresh = () => setReportAllLookupTick((tick) => tick + 1);
    window.addEventListener(REPORT_ALL_MANUAL_LOOKUP_EVENT, refresh);
    return () => window.removeEventListener(REPORT_ALL_MANUAL_LOOKUP_EVENT, refresh);
  }, []);
  const reportAllCount = useMemo(
    () => (allTablesReady ? countDisplayedReportAllRows(deferredStateForCounts) : 0),
    [allTablesReady, deferredStateForCounts, reportAllLookupTick]
  );
  const reportAllOpenCount = useMemo(
    () => (allTablesReady ? countDisplayedReportAllOpenRows(deferredStateForCounts) : 0),
    [allTablesReady, deferredStateForCounts, reportAllLookupTick]
  );

  const tabCounts = useMemo<Partial<Record<ActiveTab, number>>>(() => {
    const counts: Partial<Record<ActiveTab, number>> = {
      itr: state.itrRecords.length,
      'itr-gps': state.itrGpsRecords.length,
      report: state.itrReportRecords.length,
      'report-gps': state.itrReportGpsRecords.length,
      so: state.soReportRecords.length,
      'so-gps': state.soGpsReportRecords.length,
      'so-wholesale-yuna': state.soWholesaleYunaRecords.length,
      'so-wholesale-gps': state.soWholesaleGpsRecords.length,
      intercompany: state.intercompanyReportRecords.length,
      'report-all': reportAllCount,
      'report-all-open': reportAllOpenCount,
      'so-itr-list': state.itrListRecords.length,
      'store-name': state.stores.length,
    };
    for (const tbl of customization.customTables) {
      counts[tbl.id as ActiveTab] = tbl.rows.length;
    }
    return counts;
  }, [
    state.itrRecords.length,
    state.itrGpsRecords.length,
    state.itrReportRecords.length,
    state.itrReportGpsRecords.length,
    state.soReportRecords.length,
    state.soGpsReportRecords.length,
    state.soWholesaleYunaRecords.length,
    state.soWholesaleGpsRecords.length,
    state.intercompanyReportRecords.length,
    state.itrListRecords.length,
    state.stores.length,
    reportAllCount,
    reportAllOpenCount,
    customization.customTables,
  ]);

  const multiSheetImportHandlers = useMemo<MultiSheetImportHandlers>(
    () => ({
      importItrRows,
      importItrGpsRows,
      importItrReportRows,
      importItrReportGpsRows,
      importSoReportRows,
      importSoGpsReportRows,
      importSoWholesaleYunaRows,
      importSoWholesaleGpsRows,
      importIntercompanyRows,
      importItrListRows,
      importStores,
      importCustomTableRows: appendCustomTableRows,
    }),
    [
      importItrRows,
      importItrGpsRows,
      importItrReportRows,
      importItrReportGpsRows,
      importSoReportRows,
      importSoGpsReportRows,
      importSoWholesaleYunaRows,
      importSoWholesaleGpsRows,
      importIntercompanyRows,
      importItrListRows,
      importStores,
      appendCustomTableRows,
    ]
  );

  const multiSheetRowCounts = useMemo<CurrentTemplateRowCounts>(
    () => ({
      itr: state.itrRecords.length,
      'itr-gps': state.itrGpsRecords.length,
      report: state.itrReportRecords.length,
      'report-gps': state.itrReportGpsRecords.length,
      so: state.soReportRecords.length,
      'so-gps': state.soGpsReportRecords.length,
      'so-wholesale-yuna': state.soWholesaleYunaRecords.length,
      'so-wholesale-gps': state.soWholesaleGpsRecords.length,
      intercompany: state.intercompanyReportRecords.length,
      'so-itr-list': state.itrListRecords.length,
      'store-name': state.stores.length,
    }),
    [
      state.itrRecords.length,
      state.itrGpsRecords.length,
      state.itrReportRecords.length,
      state.itrReportGpsRecords.length,
      state.soReportRecords.length,
      state.soGpsReportRecords.length,
      state.soWholesaleYunaRecords.length,
      state.soWholesaleGpsRecords.length,
      state.intercompanyReportRecords.length,
      state.itrListRecords.length,
      state.stores.length,
    ]
  );

  const bulkResetHandlers = useMemo<BulkResetHandlers>(
    () => ({
      resetItrTable,
      resetItrGpsTable,
      resetItrReportTable,
      resetItrReportGpsTable,
      resetSoReportTable,
      resetSoGpsReportTable,
      resetSoWholesaleYunaTable,
      resetSoWholesaleGpsTable,
      resetIntercompanyTable,
      resetItrListTable,
      resetStoresTable,
      resetCustomTableRows,
    }),
    [
      resetItrTable,
      resetItrGpsTable,
      resetItrReportTable,
      resetItrReportGpsTable,
      resetSoReportTable,
      resetSoGpsReportTable,
      resetSoWholesaleYunaTable,
      resetSoWholesaleGpsTable,
      resetIntercompanyTable,
      resetItrListTable,
      resetStoresTable,
      resetCustomTableRows,
    ]
  );

  const reportAllWriteBack = useMemo<ReportAllWriteBackHandlers>(
    () => ({
      updateItr,
      bulkUpdateItrCells,
      bulkDeleteItr,
      updateItrGps,
      bulkUpdateItrGpsCells,
      bulkDeleteItrGps,
      updateItrReport,
      bulkUpdateItrReportCells,
      bulkDeleteItrReport,
      updateItrReportGps,
      bulkUpdateItrReportGpsCells,
      bulkDeleteItrReportGps,
      updateSoReport,
      bulkUpdateSoReportCells,
      bulkDeleteSoReport,
      updateSoGpsReport,
      bulkUpdateSoGpsReportCells,
      bulkDeleteSoGpsReport,
      updateSoWholesaleYuna,
      bulkUpdateSoWholesaleYunaCells,
      bulkDeleteSoWholesaleYuna,
      updateSoWholesaleGps,
      bulkUpdateSoWholesaleGpsCells,
      bulkDeleteSoWholesaleGps,
      updateIntercompany,
      bulkUpdateIntercompanyCells,
      bulkDeleteIntercompany,
    }),
    [
      updateItr,
      bulkUpdateItrCells,
      bulkDeleteItr,
      updateItrGps,
      bulkUpdateItrGpsCells,
      bulkDeleteItrGps,
      updateItrReport,
      bulkUpdateItrReportCells,
      bulkDeleteItrReport,
      updateItrReportGps,
      bulkUpdateItrReportGpsCells,
      bulkDeleteItrReportGps,
      updateSoReport,
      bulkUpdateSoReportCells,
      bulkDeleteSoReport,
      updateSoGpsReport,
      bulkUpdateSoGpsReportCells,
      bulkDeleteSoGpsReport,
      updateSoWholesaleYuna,
      bulkUpdateSoWholesaleYunaCells,
      bulkDeleteSoWholesaleYuna,
      updateSoWholesaleGps,
      bulkUpdateSoWholesaleGpsCells,
      bulkDeleteSoWholesaleGps,
      updateIntercompany,
      bulkUpdateIntercompanyCells,
      bulkDeleteIntercompany,
    ]
  );

  const activeCustomTable = useMemo<CustomTableDef | null>(() => {
    if (!activeTab.startsWith('custom:')) return null;
    return customization.customTables.find((t) => t.id === activeTab) ?? null;
  }, [activeTab, customization.customTables]);

  // If the active custom table was deleted, return safely to ITR
  useEffect(() => {
    if (activeTab.startsWith('custom:') && !activeCustomTable) {
      setActiveTab('itr');
    }
  }, [activeTab, activeCustomTable]);

  const activeNavMeta = useMemo(() => {
    const found = flatResolvedNavItems.find((item) => item.id === activeTab);
    if (found) {
      const grpLabel =
        customization.groups.find((g) => g.id === found.group)?.label ?? found.group;
      return { ...found, groupLabel: grpLabel };
    }
    return {
      ...BUILTIN_NAV_ITEMS[0],
      defaultOrder: 1,
      groupLabel: customization.groups[0]?.label ?? 'Operasional',
    };
  }, [flatResolvedNavItems, activeTab, customization.groups]);

  const detailRecord = useMemo(() => {
    if (!detailRecordId) return null;
    const pool = detailRecordSource === 'itr-gps' ? state.itrGpsRecords : state.itrRecords;
    return pool.find((r) => r.id === detailRecordId) ?? null;
  }, [state.itrRecords, state.itrGpsRecords, detailRecordId, detailRecordSource]);

  const handleSelectTab = useCallback((tabId: ActiveTab) => {
    setMobileMenuOpen(false);
    setLookupOpen(false);
    startTransition(() => {
      setActiveTab(tabId);
    });
  }, []);

  const focusActiveGrid = useCallback(() => {
    requestAnimationFrame(() => {
      requestAnimationFrame(() => {
        const gridEl = document.querySelector<HTMLElement>('[data-spreadsheet-grid="true"]');
        gridEl?.focus({ preventScroll: true });
      });
    });
  }, []);

  const handleKpiClick = useCallback((targetFilter: KpiFilter) => {
    startTransition(() => {
      setKpiFilter(targetFilter);
      setActiveTab((prev) =>
        prev !== 'itr' && prev !== 'itr-gps' && prev !== 'report' && prev !== 'report-gps'
          ? 'itr'
          : prev
      );
    });
  }, []);

  const handleClearKpiFilter = useCallback(() => setKpiFilter('ALL'), []);

  const handleJumpToItr = useCallback((query: string) => {
    startTransition(() => {
      setItrJumpSearch(query);
      setKpiFilter('ALL');
      setActiveTab('itr');
    });
  }, []);

  const handleSelectItrDetail = useCallback((rec: ITRRecord) => {
    setDetailRecordSource('itr');
    setDetailRecordId(rec.id);
  }, []);

  const handleSelectItrGpsDetail = useCallback((rec: ITRRecord) => {
    setDetailRecordSource('itr-gps');
    setDetailRecordId(rec.id);
  }, []);

  const handleRefresh = useCallback(() => {
    refresh();
  }, [refresh]);

  const handleOpenCloudModal = useCallback(() => {
    setMobileMenuOpen(false);
    void refreshLocalSummary();
    setCloudModalOpen(true);
  }, [refreshLocalSummary]);

  const lookupOptions = useMemo(() => {
    const q = lookupQuery.trim().toLowerCase();
    const moduleEntries = flatResolvedNavItems.map((item) => {
      const grpLabel =
        customization.groups.find((g) => g.id === item.group)?.label ?? item.group;
      return {
        key: `mod-${item.id}`,
        label: item.label,
        meta: grpLabel,
        action: () => {
          handleSelectTab(item.id);
          setLookupQuery('');
          focusActiveGrid();
        },
      };
    });
    const quickEntries = [
      {
        key: 'act-edit-mode',
        label: editMode ? 'Simpan & Selesai Mode Edit Manual' : 'Aktifkan Mode Edit Manual',
        meta: 'Edit',
        action: () => {
          setLookupOpen(false);
          setLookupQuery('');
          if (editMode) {
            void saveChanges({ exitAfterSave: true });
          } else {
            toggleEditMode();
          }
        },
      },
      {
        key: 'act-new-custom-table',
        label: 'Tambah Tabel / Menu Manual Baru',
        meta: 'Edit',
        action: () => {
          setLookupOpen(false);
          setLookupQuery('');
          setCreateTableModalOpen(true);
        },
      },
      {
        key: 'act-bulk-reset',
        label: 'Reset Kosong Masal Semua Template',
        meta: 'Aksi',
        action: () => {
          setLookupOpen(false);
          setLookupQuery('');
          setBulkResetModalOpen(true);
        },
      },
      {
        key: 'act-new-itr',
        label: 'Buat ITR Baru',
        meta: 'Aksi',
        action: () => {
          setLookupOpen(false);
          setLookupQuery('');
          setCreateModalOpen(true);
        },
      },
      {
        key: 'act-cloud',
        label: 'Share Live & Sinkronisasi Cloud',
        meta: 'Ruang Kerja',
        action: () => {
          setLookupOpen(false);
          setLookupQuery('');
          handleOpenCloudModal();
        },
      },
      {
        key: 'act-refresh',
        label: 'Refresh Data Real-Time',
        meta: 'Aksi',
        action: () => {
          setLookupOpen(false);
          setLookupQuery('');
          handleRefresh();
          showBanner('Data disinkronkan ulang.');
        },
      },
    ];
    const all = [...moduleEntries, ...quickEntries];
    if (!q) return all;
    return all.filter(
      (entry) => entry.label.toLowerCase().includes(q) || entry.meta.toLowerCase().includes(q)
    );
  }, [
    lookupQuery,
    flatResolvedNavItems,
    customization.groups,
    editMode,
    toggleEditMode,
    handleSelectTab,
    focusActiveGrid,
    handleOpenCloudModal,
    handleRefresh,
    showBanner,
  ]);

  const handleSidebarItemKeyDown = useCallback(
    (e: React.KeyboardEvent<HTMLButtonElement>, currentId: ActiveTab) => {
      if (editMode) return;
      if (e.key !== 'ArrowDown' && e.key !== 'ArrowUp' && e.key !== 'Enter') return;
      const idx = flatResolvedNavItems.findIndex((item) => item.id === currentId);
      if (idx === -1) return;

      if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
        e.preventDefault();
        const nextIdx =
          e.key === 'ArrowDown'
            ? (idx + 1) % flatResolvedNavItems.length
            : (idx - 1 + flatResolvedNavItems.length) % flatResolvedNavItems.length;
        const nextItem = flatResolvedNavItems[nextIdx];
        handleSelectTab(nextItem.id);
        requestAnimationFrame(() => {
          const nextBtn = sidebarNavRef.current?.querySelector<HTMLButtonElement>(
            `button[data-nav-tab="${nextItem.id}"]`
          );
          nextBtn?.focus();
        });
      } else if (e.key === 'Enter') {
        e.preventDefault();
        handleSelectTab(currentId);
        focusActiveGrid();
      }
    },
    [editMode, flatResolvedNavItems, handleSelectTab, focusActiveGrid]
  );

  const handleMoveNavItem = useCallback(
    (groupItems: NavItemConfig[], index: number, dir: -1 | 1) => {
      const targetIdx = index + dir;
      if (targetIdx < 0 || targetIdx >= groupItems.length) return;
      const ids = groupItems.map((i) => i.id);
      const [moved] = ids.splice(index, 1);
      ids.splice(targetIdx, 0, moved);
      reorderNavItemsInGroup(ids);
    },
    [reorderNavItemsInGroup]
  );

  const handleAddGroupSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    const clean = newGroupLabel.trim();
    if (!clean) return;
    addGroup(clean);
    setNewGroupLabel('');
    setAddingGroup(false);
    showBanner(`Grup menu "${clean}" ditambahkan.`);
  };

  const showItrKpiStrip = ITR_KPI_TABS.has(activeTab);
  const activeCount = tabCounts[activeTab];

  const renderSidebarContent = (isMobile = false) => {
    const syncStatusText = syncInfo.connected
      ? syncInfo.mode === 'cloud'
        ? `Cloud · ${workspaceCode ?? 'Live'}`
        : `Lokal · ${syncInfo.activeClients} aktif`
      : 'Menghubungkan...';

    return (
      <div className="flex flex-col h-full bg-[var(--surface-sidebar)]">
        {/* Brand Header (editable inline in Mode Edit) */}
        <div className="min-h-12 px-3.5 py-2 flex items-center justify-between border-b border-neutral-200/75 shrink-0">
          <div className="flex items-center gap-2.5 min-w-0 flex-1">
            <div className="w-7 h-7 rounded-md bg-neutral-900 text-white flex items-center justify-center shrink-0">
              <Layers className="w-3.5 h-3.5" />
            </div>
            {editMode && editingBrand ? (
              <form
                onSubmit={(e) => {
                  e.preventDefault();
                  updateBrand(brandTitleDraft, brandSubtitleDraft);
                  setEditingBrand(false);
                  showBanner('Nama aplikasi diperbarui.');
                }}
                className="min-w-0 flex-1 space-y-1"
              >
                <input
                  type="text"
                  data-testid="brand-title-input"
                  value={brandTitleDraft}
                  onChange={(e) => {
                    setBrandTitleDraft(e.target.value);
                    markEditModeDirty();
                  }}
                  autoFocus
                  placeholder="Nama Aplikasi"
                  className="h-6 w-full rounded border border-amber-400 bg-white px-1.5 text-[12px] font-semibold text-neutral-900 focus:outline-none"
                />
                <div className="flex items-center gap-1">
                  <input
                    type="text"
                    data-testid="brand-subtitle-input"
                    value={brandSubtitleDraft}
                    onChange={(e) => {
                      setBrandSubtitleDraft(e.target.value);
                      markEditModeDirty();
                    }}
                    placeholder="Subjudul"
                    className="h-5 flex-1 min-w-0 rounded border border-amber-300 bg-white px-1.5 text-[10.5px] text-neutral-600 focus:outline-none"
                  />
                  <button
                    type="submit"
                    className="h-5 px-1.5 rounded bg-amber-600 text-white text-[10px] font-medium hover:bg-amber-700"
                  >
                    <Check className="w-3 h-3" />
                  </button>
                </div>
              </form>
            ) : editMode ? (
              <button
                type="button"
                data-testid="edit-brand-btn"
                onClick={() => {
                  setBrandTitleDraft(customization.brandTitle);
                  setBrandSubtitleDraft(customization.brandSubtitle);
                  setEditingBrand(true);
                }}
                title="Klik untuk edit nama & subjudul aplikasi"
                className="min-w-0 flex-1 text-left rounded px-1.5 py-0.5 -mx-1 border border-dashed border-amber-400/90 bg-amber-50/70 hover:bg-amber-100/70 transition-colors"
              >
                <div className="flex items-center gap-1 text-[13px] font-semibold tracking-tight text-neutral-900 truncate leading-tight">
                  <span className="truncate">{customization.brandTitle}</span>
                  <Pencil className="w-2.5 h-2.5 text-amber-600 shrink-0" />
                </div>
                <div className="text-[11px] text-neutral-500 truncate leading-tight mt-0.5">
                  {customization.brandSubtitle}
                </div>
              </button>
            ) : (
              <div className="min-w-0">
                <div className="text-[14px] font-semibold tracking-tight text-neutral-900 truncate leading-tight">
                  {customization.brandTitle}
                </div>
                <div className="text-[12px] text-neutral-500 truncate leading-tight mt-0.5">
                  {customization.brandSubtitle}
                </div>
              </div>
            )}
          </div>
          {isMobile && (
            <button
              type="button"
              onClick={() => setMobileMenuOpen(false)}
              aria-label="Tutup menu navigasi"
              className="p-1.5 rounded-md text-neutral-500 hover:text-neutral-900 hover:bg-black/[0.05] transition-colors"
            >
              <X className="w-4 h-4" />
            </button>
          )}
        </div>

        {/* Grouped Navigation */}
        <nav
          ref={isMobile ? undefined : sidebarNavRef}
          aria-label="Navigasi Utama"
          className="flex-1 overflow-y-auto sidebar-scroll px-2.5 py-3.5 space-y-5"
        >
          {resolvedNavGroups.map((section, groupIdx) => {
            // Outside edit mode, hide completely empty groups
            if (!editMode && section.items.length === 0) return null;
            const isEditingThisGroup = editMode && editingGroupId === section.id;

            return (
              <div key={section.id} data-nav-group={section.id}>
                {/* Group Header */}
                <div className="px-2 mb-1 flex items-center justify-between gap-1">
                  {isEditingThisGroup ? (
                    <input
                      type="text"
                      data-edit-group-input={section.id}
                      value={groupDraft}
                      autoFocus
                      onChange={(e) => {
                        setGroupDraft(e.target.value);
                        markEditModeDirty();
                      }}
                      onBlur={() => {
                        if (groupDraft.trim()) renameGroup(section.id, groupDraft);
                        setEditingGroupId(null);
                      }}
                      onKeyDown={(e) => {
                        if (e.key === 'Enter') {
                          e.preventDefault();
                          if (groupDraft.trim()) renameGroup(section.id, groupDraft);
                          setEditingGroupId(null);
                        } else if (e.key === 'Escape') {
                          e.preventDefault();
                          setEditingGroupId(null);
                        }
                      }}
                      className="h-6 flex-1 min-w-0 rounded border border-amber-400 bg-white px-1.5 text-[11.5px] font-semibold text-neutral-900 focus:outline-none"
                    />
                  ) : editMode ? (
                    <button
                      type="button"
                      data-edit-group-btn={section.id}
                      onClick={() => {
                        setGroupDraft(section.label);
                        setEditingGroupId(section.id);
                      }}
                      title="Klik untuk ubah nama grup"
                      className="inline-flex items-center gap-1 min-w-0 rounded px-1.5 py-0.5 -ml-1.5 border border-dashed border-amber-400/90 bg-amber-50/80 text-[11.5px] font-semibold text-amber-950 hover:bg-amber-100/80 truncate"
                    >
                      <Pencil className="w-2.5 h-2.5 text-amber-600 shrink-0" />
                      <span className="truncate">{section.label}</span>
                    </button>
                  ) : (
                    <div className="text-[12px] font-medium text-neutral-500 truncate">
                      {section.label}
                    </div>
                  )}

                  {editMode && !isEditingThisGroup && (
                    <div className="flex items-center gap-0.5 shrink-0">
                      <button
                        type="button"
                        disabled={groupIdx === 0}
                        onClick={() => moveGroup(section.id, -1)}
                        title="Geser grup ke atas"
                        className="p-0.5 rounded text-neutral-400 hover:text-neutral-800 hover:bg-black/[0.05] disabled:opacity-25"
                      >
                        <ArrowUp className="w-3 h-3" />
                      </button>
                      <button
                        type="button"
                        disabled={groupIdx === resolvedNavGroups.length - 1}
                        onClick={() => moveGroup(section.id, 1)}
                        title="Geser grup ke bawah"
                        className="p-0.5 rounded text-neutral-400 hover:text-neutral-800 hover:bg-black/[0.05] disabled:opacity-25"
                      >
                        <ArrowDown className="w-3 h-3" />
                      </button>
                      <button
                        type="button"
                        onClick={() => {
                          setCreateTableDefaultGroup(section.id);
                          setCreateTableModalOpen(true);
                        }}
                        title={`Tambah tabel baru di grup ${section.label}`}
                        className="p-0.5 rounded text-blue-600 hover:bg-blue-50"
                      >
                        <Plus className="w-3 h-3" />
                      </button>
                      {section.isCustom && (
                        <button
                          type="button"
                          onClick={() => {
                            deleteGroup(section.id);
                            showBanner(`Grup "${section.label}" dihapus.`);
                          }}
                          title="Hapus grup kustom"
                          className="p-0.5 rounded text-rose-500 hover:bg-rose-50"
                        >
                          <Trash2 className="w-3 h-3" />
                        </button>
                      )}
                    </div>
                  )}
                </div>

                {/* Group Items */}
                <div className="space-y-0.5">
                  {section.items.map((tab, itemIdx) => {
                    const isActive = activeTab === tab.id;
                    const Icon = tab.icon;
                    const count = tabCounts[tab.id];
                    const isEditingThisNav = editMode && editingNavId === tab.id;

                    if (editMode) {
                      return (
                        <div
                          key={tab.id}
                          className={`rounded-md border px-2 py-1.5 transition-colors ${
                            tab.hidden
                              ? 'border-dashed border-neutral-300 bg-neutral-100/70 opacity-60'
                              : isActive
                                ? 'border-amber-300 bg-amber-50/60'
                                : 'border-neutral-200/80 bg-white'
                          }`}
                        >
                          <div className="flex items-center justify-between gap-1.5">
                            {isEditingThisNav ? (
                              <input
                                type="text"
                                data-edit-nav-input={tab.id}
                                value={navDraft}
                                autoFocus
                                onChange={(e) => {
                                  setNavDraft(e.target.value);
                                  markEditModeDirty();
                                }}
                                onBlur={() => {
                                  if (navDraft.trim()) {
                                    updateNavItem(tab.id, { label: navDraft.trim() });
                                  }
                                  setEditingNavId(null);
                                }}
                                onKeyDown={(e) => {
                                  if (e.key === 'Enter') {
                                    e.preventDefault();
                                    if (navDraft.trim()) {
                                      updateNavItem(tab.id, { label: navDraft.trim() });
                                    }
                                    setEditingNavId(null);
                                  } else if (e.key === 'Escape') {
                                    e.preventDefault();
                                    setEditingNavId(null);
                                  }
                                }}
                                className="h-6 flex-1 min-w-0 rounded border border-amber-400 bg-white px-1.5 text-[12px] font-medium text-neutral-900 focus:outline-none"
                              />
                            ) : (
                              <button
                                type="button"
                                data-nav-tab={tab.id}
                                onClick={() => handleSelectTab(tab.id)}
                                className="flex items-center gap-2 min-w-0 flex-1 text-left text-[12.5px] font-medium text-neutral-800 hover:text-neutral-950"
                              >
                                <Icon className="w-3.5 h-3.5 text-neutral-500 shrink-0" />
                                <span className="truncate">{tab.label}</span>
                              </button>
                            )}

                            {!isEditingThisNav && (
                              <div className="flex items-center gap-0.5 shrink-0">
                                <button
                                  type="button"
                                  data-edit-nav-btn={tab.id}
                                  onClick={() => {
                                    setNavDraft(tab.label);
                                    setEditingNavId(tab.id);
                                  }}
                                  title="Ubah nama menu"
                                  className="p-0.5 rounded text-amber-600 hover:bg-amber-100"
                                >
                                  <Pencil className="w-3 h-3" />
                                </button>
                                <button
                                  type="button"
                                  disabled={itemIdx === 0}
                                  onClick={() => handleMoveNavItem(section.items, itemIdx, -1)}
                                  title="Geser ke atas"
                                  className="p-0.5 rounded text-neutral-400 hover:text-neutral-800 disabled:opacity-25"
                                >
                                  <ArrowUp className="w-3 h-3" />
                                </button>
                                <button
                                  type="button"
                                  disabled={itemIdx === section.items.length - 1}
                                  onClick={() => handleMoveNavItem(section.items, itemIdx, 1)}
                                  title="Geser ke bawah"
                                  className="p-0.5 rounded text-neutral-400 hover:text-neutral-800 disabled:opacity-25"
                                >
                                  <ArrowDown className="w-3 h-3" />
                                </button>
                                <button
                                  type="button"
                                  onClick={() => updateNavItem(tab.id, { hidden: !tab.hidden })}
                                  title={tab.hidden ? 'Tampilkan menu ini' : 'Sembunyikan menu ini'}
                                  className="p-0.5 rounded text-neutral-400 hover:text-neutral-800"
                                >
                                  {tab.hidden ? (
                                    <Eye className="w-3 h-3 text-emerald-600" />
                                  ) : (
                                    <EyeOff className="w-3 h-3" />
                                  )}
                                </button>
                                {tab.isCustomTable && (
                                  <button
                                    type="button"
                                    onClick={() => {
                                      deleteCustomTable(tab.id);
                                      showBanner(`Tabel kustom "${tab.label}" dihapus.`);
                                    }}
                                    title="Hapus tabel kustom"
                                    className="p-0.5 rounded text-rose-500 hover:bg-rose-50"
                                  >
                                    <Trash2 className="w-3 h-3" />
                                  </button>
                                )}
                              </div>
                            )}
                          </div>
                          {/* Move between groups dropdown */}
                          {!isEditingThisNav && customization.groups.length > 1 && (
                            <div className="mt-1 flex items-center justify-between gap-1 text-[10.5px] text-neutral-400">
                              <span>Grup:</span>
                              <select
                                value={tab.group}
                                onChange={(e) =>
                                  updateNavItem(tab.id, { groupId: e.target.value })
                                }
                                aria-label={`Pindahkan grup untuk ${tab.label}`}
                                className="h-5 max-w-[130px] rounded border border-neutral-200 bg-neutral-50 px-1 text-[10.5px] text-neutral-700 focus:border-amber-400 focus:outline-none"
                              >
                                {customization.groups.map((g) => (
                                  <option key={g.id} value={g.id}>
                                    {g.label}
                                  </option>
                                ))}
                              </select>
                            </div>
                          )}
                        </div>
                      );
                    }

                    return (
                      <button
                        key={tab.id}
                        type="button"
                        data-nav-tab={tab.id}
                        aria-current={isActive ? 'page' : undefined}
                        title={tab.label}
                        onClick={(e) => {
                          handleSelectTab(tab.id);
                          if (e.detail > 0) focusActiveGrid();
                        }}
                        onKeyDown={(e) => handleSidebarItemKeyDown(e, tab.id)}
                        className={`w-full px-2.5 py-2 rounded-md flex items-center justify-between gap-2 text-left text-[14px] transition-colors focus:outline-none focus-visible:ring-2 focus-visible:ring-indigo-500/35 ${
                          isActive
                            ? 'bg-black/[0.06] text-neutral-950 font-semibold'
                            : 'text-neutral-600 hover:text-neutral-950 hover:bg-black/[0.035] font-medium'
                        }`}
                      >
                        <span className="flex items-center gap-2.5 min-w-0">
                          <Icon
                            className={`w-[15px] h-[15px] shrink-0 ${
                              isActive ? 'text-neutral-900' : 'text-neutral-400'
                            }`}
                          />
                          <span className="truncate">{tab.label}</span>
                        </span>
                        {count !== undefined && (
                          <span
                            className={`font-mono tabular-nums text-[12px] shrink-0 ${
                              isActive ? 'text-neutral-800 font-semibold' : 'text-neutral-400'
                            }`}
                          >
                            {count}
                          </span>
                        )}
                      </button>
                    );
                  })}
                  {editMode && section.items.length === 0 && (
                    <div className="px-2 py-1 text-[11px] italic text-neutral-400">
                      Kosong — klik + di kanan untuk tambah tabel
                    </div>
                  )}
                </div>
              </div>
            );
          })}

          {/* Inline Sidebar Quick-Add in Mode Edit */}
          {editMode && (
            <div className="pt-2 border-t border-neutral-200/80 space-y-1.5">
              {addingGroup ? (
                <form onSubmit={handleAddGroupSubmit} className="space-y-1.5 px-1">
                  <input
                    type="text"
                    data-testid="new-group-input"
                    value={newGroupLabel}
                    onChange={(e) => setNewGroupLabel(e.target.value)}
                    placeholder="Nama grup baru..."
                    autoFocus
                    className="h-7 w-full rounded border border-amber-400 bg-white px-2 text-[12px] text-neutral-900 focus:outline-none"
                  />
                  <div className="flex items-center gap-1">
                    <button
                      type="submit"
                      className="h-6 flex-1 rounded bg-amber-600 text-[11px] font-medium text-white hover:bg-amber-700"
                    >
                      Simpan Grup
                    </button>
                    <button
                      type="button"
                      onClick={() => {
                        setAddingGroup(false);
                        setNewGroupLabel('');
                      }}
                      className="h-6 px-2 rounded border border-neutral-200 bg-white text-[11px] text-neutral-600"
                    >
                      Batal
                    </button>
                  </div>
                </form>
              ) : (
                <button
                  type="button"
                  data-testid="sidebar-add-group-btn"
                  onClick={() => setAddingGroup(true)}
                  className="w-full px-2.5 py-1.5 rounded-md border border-dashed border-neutral-300 bg-white text-[12px] font-medium text-neutral-700 hover:border-amber-400 hover:bg-amber-50/70 flex items-center gap-2 transition-colors"
                >
                  <FolderPlus className="w-3.5 h-3.5 text-amber-600" />
                  <span>+ Tambah Grup Menu</span>
                </button>
              )}
              <button
                type="button"
                data-testid="sidebar-add-table-btn"
                onClick={() => {
                  setCreateTableDefaultGroup('Laporan');
                  setCreateTableModalOpen(true);
                }}
                className="w-full px-2.5 py-1.5 rounded-md border border-dashed border-blue-300 bg-blue-50/60 text-[12px] font-medium text-blue-700 hover:bg-blue-100/70 flex items-center gap-2 transition-colors"
              >
                <Plus className="w-3.5 h-3.5" />
                <span>+ Tambah Tabel Baru</span>
              </button>
            </div>
          )}
        </nav>

        {/* Workspace & Sync Footer */}
        <div className="p-2.5 border-t border-neutral-200/75 shrink-0">
          <div className="flex items-center gap-1">
            <button
              type="button"
              onClick={handleOpenCloudModal}
              className="flex-1 min-w-0 px-2 py-1.5 rounded-md hover:bg-black/[0.04] transition-colors flex items-center gap-2.5 text-left"
              title="Pengaturan Sinkronisasi Real-Time & Ruang Kerja"
            >
              <div
                className={`w-6 h-6 rounded-md flex items-center justify-center shrink-0 border ${
                  syncInfo.connected
                    ? syncInfo.mode === 'cloud'
                      ? 'bg-emerald-50 text-emerald-600 border-emerald-200/70'
                      : 'bg-white text-neutral-700 border-neutral-200/90'
                    : 'bg-amber-50 text-amber-600 border-amber-200/70'
                }`}
              >
                {syncInfo.connected ? (
                  syncInfo.mode === 'cloud' ? (
                    <Cloud className="w-3.5 h-3.5" />
                  ) : (
                    <Wifi className="w-3.5 h-3.5" />
                  )
                ) : (
                  <WifiOff className="w-3.5 h-3.5" />
                )}
              </div>
              <div className="min-w-0">
                <div className="text-[12px] font-medium text-neutral-800 truncate leading-tight">
                  {user ? user.displayName || 'WHS Staff' : 'Mode Lokal'}
                </div>
                <div className="text-[11px] text-neutral-500 truncate leading-tight mt-0.5">
                  {syncStatusText}
                </div>
              </div>
            </button>
            {user && (
              <button
                type="button"
                onClick={() => void signOutUser()}
                title="Keluar dari akun Google"
                aria-label="Keluar dari akun Google"
                className="p-1.5 rounded-md text-neutral-400 hover:text-neutral-800 hover:bg-black/[0.05] transition-colors shrink-0"
              >
                <LogOut className="w-3.5 h-3.5" />
              </button>
            )}
          </div>
        </div>
      </div>
    );
  };

  return (
    <div className="min-h-screen lg:h-screen lg:overflow-hidden flex bg-[var(--surface-canvas)] text-[var(--ink-primary)]">
      {/* Desktop Left Sidebar */}
      {sidebarOpen && (
        <aside className="hidden lg:flex lg:flex-col w-[296px] shrink-0 border-r border-[var(--border-hairline)] bg-[var(--surface-sidebar)] z-20">
          {renderSidebarContent(false)}
        </aside>
      )}

      {/* Mobile Slide-Over Sidebar */}
      {mobileMenuOpen && (
        <div
          className="fixed inset-0 z-50 lg:hidden flex bg-neutral-950/30 backdrop-blur-[1.5px]"
          onClick={() => setMobileMenuOpen(false)}
        >
          <div
            className="w-[300px] max-w-[85vw] h-full shadow-2xl border-r border-neutral-200/80"
            onClick={(e) => e.stopPropagation()}
          >
            {renderSidebarContent(true)}
          </div>
        </div>
      )}

      {/* Main Content Area */}
      <div className="flex-1 min-w-0 flex flex-col bg-[var(--surface-canvas)] lg:overflow-hidden">
        {/* Clean 48px Linear Top Navigation Header */}
        <header className="h-14 bg-[var(--surface-panel)] border-b border-[var(--border-hairline)] px-3 sm:px-6 flex items-center justify-between gap-3 shrink-0 sticky top-0 z-30">
          {/* Left: Sidebar Toggle + Breadcrumb / Module Title */}
          <div className="flex items-center gap-2 min-w-0">
            <button
              type="button"
              onClick={() => setMobileMenuOpen(true)}
              aria-label="Buka menu navigasi"
              className="lg:hidden p-1.5 -ml-1 rounded-md text-neutral-600 hover:text-neutral-950 hover:bg-neutral-100 transition-colors shrink-0"
            >
              <Menu className="w-4 h-4" />
            </button>
            <button
              type="button"
              onClick={() => setSidebarOpen((prev) => !prev)}
              aria-label={sidebarOpen ? 'Sembunyikan sidebar' : 'Tampilkan sidebar'}
              title={sidebarOpen ? 'Sembunyikan sidebar' : 'Tampilkan sidebar'}
              className="hidden lg:inline-flex p-1.5 -ml-1.5 rounded-md text-neutral-400 hover:text-neutral-900 hover:bg-neutral-100 transition-colors shrink-0"
            >
              {sidebarOpen ? (
                <PanelLeftClose className="w-4 h-4" />
              ) : (
                <PanelLeftOpen className="w-4 h-4" />
              )}
            </button>

            <div className="flex items-baseline gap-1.5 min-w-0">
              <span className="hidden sm:inline text-[12.5px] font-medium text-neutral-400 shrink-0">
                {activeNavMeta.groupLabel}
              </span>
              <span className="hidden sm:inline text-neutral-300 text-xs shrink-0">/</span>
              <h1 className="text-[15px] font-semibold tracking-tight text-neutral-900 truncate">
                {activeNavMeta.label}
              </h1>
              {activeCount !== undefined && (
                <span className="hidden md:inline text-[12px] text-neutral-400 font-mono tabular-nums shrink-0 ml-1">
                  {activeCount.toLocaleString('id-ID')}
                </span>
              )}
            </div>
          </div>

          {/* Right: Quick Search + Actions */}
          <div className="flex items-center gap-1.5 sm:gap-2 shrink-0">
            {/* Quick Jump Search */}
            <div ref={lookupRef} className="relative hidden md:block">
              <Search className="w-3.5 h-3.5 text-neutral-400 absolute left-2.5 top-1/2 -translate-y-1/2 pointer-events-none" />
              <input
                ref={lookupInputRef}
                type="text"
                value={lookupQuery}
                onFocus={() => setLookupOpen(true)}
                onChange={(e) => {
                  setLookupQuery(e.target.value);
                  setLookupOpen(true);
                }}
                onKeyDown={(e) => {
                  if (e.key === 'Enter' && lookupOptions.length > 0) {
                    e.preventDefault();
                    lookupOptions[0].action();
                  }
                }}
                placeholder="Cari modul..."
                aria-label="Cari modul atau aksi"
                className="saas-input w-48 xl:w-60 h-9 pl-8 pr-12 rounded-md text-[14px] placeholder:text-neutral-400 bg-neutral-50/70 focus:bg-white"
              />
              <kbd className="pointer-events-none absolute right-2 top-1/2 -translate-y-1/2 text-[10px] font-mono text-neutral-400 bg-white border border-neutral-200/90 px-1.5 py-0.5 rounded leading-none">
                Ctrl K
              </kbd>
              {lookupOpen && (
                <div className="absolute right-0 top-full mt-1.5 w-72 bg-white border border-neutral-200/90 rounded-lg shadow-xl py-1 z-50 max-h-80 overflow-y-auto subtle-scroll">
                  {lookupOptions.length === 0 ? (
                    <div className="px-3 py-2.5 text-xs text-neutral-400">
                      Modul tidak ditemukan.
                    </div>
                  ) : (
                    lookupOptions.map((opt) => (
                      <button
                        key={opt.key}
                        type="button"
                        onClick={opt.action}
                        className="w-full px-3 py-2 text-left text-[12.5px] text-neutral-700 hover:bg-neutral-100/80 hover:text-neutral-950 flex items-center justify-between gap-2 transition-colors"
                      >
                        <span className="font-medium truncate">{opt.label}</span>
                        <span className="text-[11px] text-neutral-400 shrink-0">{opt.meta}</span>
                      </button>
                    ))
                  )}
                </div>
              )}
            </div>

            <button
              type="button"
              onClick={() => {
                handleRefresh();
                showBanner('Data diperbarui.');
              }}
              title="Refresh data"
              aria-label="Refresh data"
              className="saas-btn-ghost h-9 w-9 rounded-md inline-flex items-center justify-center shrink-0"
            >
              <RefreshCw className="w-3.5 h-3.5" />
            </button>

            <button
              type="button"
              data-testid="header-bulk-reset-btn"
              onClick={() => setBulkResetModalOpen(true)}
              title="Reset kosong secara masal untuk semua atau sebagian template"
              className="h-9 px-3 rounded-md inline-flex items-center gap-1.5 text-[13px] font-medium whitespace-nowrap shrink-0 border border-neutral-200 bg-white text-neutral-700 hover:border-rose-300 hover:bg-rose-50/70 hover:text-rose-700 transition-colors"
            >
              <Trash2 className="w-3.5 h-3.5 shrink-0" />
              <span className="hidden xl:inline">Reset Masal</span>
            </button>

            {/* Native In-App Manual Edit Mode Toggle / Save & Finish */}
            <button
              type="button"
              data-testid="toggle-edit-mode-btn"
              disabled={isSavingEditMode}
              onClick={() => {
                if (editMode) {
                  void saveChanges({ exitAfterSave: true });
                } else {
                  toggleEditMode();
                }
              }}
              title={
                editMode
                  ? 'Simpan semua perubahan Mode Edit dan keluar dari Mode Edit'
                  : 'Aktifkan Mode Edit Manual untuk ubah nama grup, menu, KPI, kolom, dan tambah tabel'
              }
              className={`h-9 px-3 rounded-md inline-flex items-center gap-1.5 text-[13px] font-medium whitespace-nowrap shrink-0 border transition-colors disabled:opacity-60 ${
                editMode
                  ? 'border-emerald-600 bg-emerald-600 text-white hover:bg-emerald-700 shadow-2xs'
                  : 'border-neutral-200 bg-white text-neutral-700 hover:border-amber-300 hover:bg-amber-50/70 hover:text-amber-900'
              }`}
            >
              {editMode ? (
                <>
                  {isSavingEditMode ? (
                    <Loader2 className="w-3.5 h-3.5 shrink-0 animate-spin" />
                  ) : (
                    <Check className="w-3.5 h-3.5 shrink-0" />
                  )}
                  <span>{isSavingEditMode ? 'Menyimpan...' : 'Simpan & Selesai'}</span>
                </>
              ) : (
                <>
                  <Pencil className="w-3.5 h-3.5 shrink-0" />
                  <span className="hidden sm:inline">Mode Edit</span>
                </>
              )}
            </button>

            <button
              type="button"
              onClick={handleOpenCloudModal}
              title="Share Live & Sinkronisasi Real-Time"
              className="saas-btn-secondary h-9 px-3 rounded-md inline-flex items-center gap-1.5 text-[13px] font-medium whitespace-nowrap shrink-0"
            >
              <Share2
                className={`w-3.5 h-3.5 shrink-0 ${
                  syncInfo.mode === 'cloud' ? 'text-emerald-600' : 'text-neutral-500'
                }`}
              />
              <span className="hidden sm:inline">
                {syncInfo.mode === 'cloud' && workspaceCode ? workspaceCode : 'Share Live'}
              </span>
            </button>

            <button
              type="button"
              onClick={() => setCreateModalOpen(true)}
              className="saas-btn-primary h-9 px-3.5 rounded-md inline-flex items-center gap-1.5 text-[13px] font-medium whitespace-nowrap shrink-0"
            >
              <Plus className="w-3.5 h-3.5 shrink-0" />
              <span>{activeTab === 'itr-gps' ? 'Buat ITR GPS' : 'Buat ITR'}</span>
            </button>
          </div>
        </header>

        {/* Active Mode Edit Contextual Toolbar */}
        {editMode && (
          <div
            data-testid="manual-edit-banner"
            className="shrink-0 bg-amber-50/90 border-b border-amber-200 px-4 sm:px-6 py-2 flex flex-wrap items-center justify-between gap-2 text-xs text-amber-950"
          >
            <div className="flex items-center gap-2 min-w-0">
              <Pencil className="w-3.5 h-3.5 text-amber-600 shrink-0" />
              <span className="font-medium">
                Mode Edit Manual aktif — klik langsung nama Brand, Grup, Menu, KPI, atau Header
                Kolom untuk mengubahnya. Klik{' '}
                <strong className="font-semibold">Simpan Perubahan</strong> (Ctrl+S) untuk
                menyimpan.
              </span>
            </div>
            <div className="flex flex-wrap items-center gap-1.5 shrink-0">
              <button
                type="button"
                data-testid="save-edit-mode-btn"
                disabled={isSavingEditMode}
                onClick={() => void saveChanges()}
                className={`inline-flex items-center gap-1.5 h-7 px-3 rounded-md font-medium transition-colors disabled:opacity-60 ${
                  hasUnsavedEditModeChanges
                    ? 'bg-emerald-600 text-white hover:bg-emerald-700 shadow-2xs'
                    : 'bg-emerald-600/90 text-white hover:bg-emerald-700'
                }`}
              >
                {isSavingEditMode ? (
                  <Loader2 className="w-3.5 h-3.5 animate-spin" />
                ) : (
                  <Save className="w-3.5 h-3.5" />
                )}
                <span>{isSavingEditMode ? 'Menyimpan...' : 'Simpan Perubahan'}</span>
              </button>

              <button
                type="button"
                data-testid="banner-add-table-btn"
                onClick={() => {
                  setCreateTableDefaultGroup('Laporan');
                  setCreateTableModalOpen(true);
                }}
                className="inline-flex items-center gap-1 h-7 px-2.5 rounded-md bg-blue-600 text-white font-medium hover:bg-blue-700"
              >
                <Plus className="w-3.5 h-3.5" />
                <span>Tambah Tabel</span>
              </button>

              {confirmResetOpen ? (
                <div className="inline-flex items-center gap-1 rounded-md border border-amber-300 bg-white px-2 py-0.5">
                  <span className="text-[11px] text-neutral-600">Reset:</span>
                  <button
                    type="button"
                    onClick={() => {
                      resetCustomization(true);
                      setConfirmResetOpen(false);
                      showBanner('Label & layout dikembalikan ke default (tabel kustom tetap aman).');
                    }}
                    className="rounded bg-amber-600 px-2 py-0.5 text-[11px] font-medium text-white hover:bg-amber-700"
                  >
                    Label Saja
                  </button>
                  <button
                    type="button"
                    onClick={() => {
                      resetCustomization(false);
                      setActiveTab('itr');
                      setConfirmResetOpen(false);
                      showBanner('Semua editan manual dikembalikan ke bawaan awal.');
                    }}
                    className="rounded bg-rose-600 px-2 py-0.5 text-[11px] font-medium text-white hover:bg-rose-700"
                  >
                    Semua
                  </button>
                  <button
                    type="button"
                    onClick={() => setConfirmResetOpen(false)}
                    className="rounded px-1.5 py-0.5 text-[11px] text-neutral-500 hover:bg-neutral-100"
                  >
                    Batal
                  </button>
                </div>
              ) : (
                <button
                  type="button"
                  onClick={() => setConfirmResetOpen(true)}
                  className="inline-flex items-center gap-1 h-7 px-2.5 rounded-md border border-amber-300 bg-white text-amber-900 font-medium hover:bg-amber-100/70"
                >
                  <RotateCcw className="w-3.5 h-3.5" />
                  <span>Reset Default</span>
                </button>
              )}
            </div>
          </div>
        )}

        {/* Contextual Invite / Auth Banners */}
        {!user && invitedWorkspaceCode && (
          <div className="shrink-0 bg-indigo-50/70 border-b border-indigo-200/70 px-4 sm:px-6 py-2 flex flex-wrap items-center justify-between gap-2 text-xs text-indigo-950">
            <span className="truncate">
              Anda membuka ruang kerja bersama{' '}
              <strong className="font-mono font-semibold">{invitedWorkspaceCode}</strong>. Masuk
              dengan akun Google untuk sinkronisasi real-time.
            </span>
            <button
              type="button"
              onClick={() => void signInWithGoogle()}
              disabled={signingIn}
              className="saas-btn-primary px-3 py-1 rounded-md text-xs font-medium whitespace-nowrap shrink-0 disabled:opacity-60"
            >
              {signingIn ? 'Menghubungkan...' : 'Masuk & Gabung'}
            </button>
          </div>
        )}

        {authError && (
          <div
            role="alert"
            className="shrink-0 bg-rose-50/90 border-b border-rose-200/80 px-4 sm:px-6 py-2 flex items-center justify-between gap-2 text-xs text-rose-800"
          >
            <span>{authError}</span>
            <button
              type="button"
              onClick={clearAuthError}
              className="text-rose-700 hover:text-rose-950 font-semibold whitespace-nowrap shrink-0"
            >
              Tutup
            </button>
          </div>
        )}

        {cloudSaveProgress?.active && (
          <div
            role="status"
            data-testid="cloud-save-progress-banner"
            className="shrink-0 bg-emerald-50/90 border-b border-emerald-200/80 px-4 sm:px-6 py-1.5 flex items-center justify-between gap-3 text-xs text-emerald-900"
          >
            <div className="flex items-center gap-2 min-w-0">
              <Loader2 className="w-3.5 h-3.5 animate-spin text-emerald-600 shrink-0" />
              <span className="truncate font-medium">
                Menyimpan {cloudSaveProgress.label} ke Cloud ({cloudSaveProgress.done}/
                {cloudSaveProgress.total} bagian)...
              </span>
            </div>
            <div className="w-28 h-1.5 bg-emerald-200/80 rounded-full overflow-hidden shrink-0">
              <div
                className="h-full bg-emerald-600 transition-all duration-200"
                style={{
                  width: `${Math.min(
                    100,
                    Math.round((cloudSaveProgress.done / Math.max(1, cloudSaveProgress.total)) * 100)
                  )}%`,
                }}
              />
            </div>
          </div>
        )}

        {cloudSaveProgress?.error && !cloudSaveProgress.active && (
          <div
            role="alert"
            className="shrink-0 bg-rose-50/90 border-b border-rose-200/80 px-4 sm:px-6 py-2 flex items-center justify-between gap-2 text-xs text-rose-800"
          >
            <span>Gagal menyimpan {cloudSaveProgress.label} ke Cloud: {cloudSaveProgress.error}</span>
            <button
              type="button"
              onClick={clearCloudSaveError}
              className="text-rose-700 hover:text-rose-950 font-semibold whitespace-nowrap shrink-0"
            >
              Tutup
            </button>
          </div>
        )}

        {/* Main Workspace Canvas (Seamless Edge-to-Edge Linear × Notion Surface) */}
        <main className="flex-1 min-h-0 flex flex-col bg-[var(--surface-canvas)] lg:overflow-hidden">
          {/* Contextual Full-Width KPI Strip */}
          {showItrKpiStrip && (
            <section
              aria-label="Ringkasan Status Dokumen"
              className="shrink-0 bg-[var(--surface-panel)] border-b border-neutral-200/80 grid grid-cols-2 sm:grid-cols-5"
            >
              {(
                [
                  {
                    key: 'ALL' as KpiFilter,
                    value: kpiStats.total,
                    valueColor: 'text-neutral-900',
                  },
                  {
                    key: 'Open' as KpiFilter,
                    value: kpiStats.open,
                    valueColor: 'text-blue-600',
                  },
                  {
                    key: 'TIn' as KpiFilter,
                    value: kpiStats.inTransit,
                    valueColor: 'text-amber-600',
                  },
                  {
                    key: 'Closed' as KpiFilter,
                    value: kpiStats.closed,
                    valueColor: 'text-emerald-600',
                  },
                  {
                    key: 'Cancel Y' as KpiFilter,
                    value: kpiStats.cancelled,
                    valueColor: 'text-rose-600',
                  },
                ] as const
              ).map((metric, idx) => {
                const displayLabel =
                  customization.kpiLabels[metric.key] || DEFAULT_KPI_LABELS[metric.key];
                const isSelected = kpiFilter === metric.key;
                const isEditingThisKpi = editMode && editingKpiKey === metric.key;
                const mobileGridCls =
                  idx === 0
                    ? 'col-span-2 sm:col-span-1 border-b sm:border-b-0 sm:border-r border-neutral-200/75'
                    : idx === 1
                      ? 'border-b border-r sm:border-b-0 border-neutral-200/75'
                      : idx === 2
                        ? 'border-b sm:border-b-0 sm:border-r border-neutral-200/75'
                        : idx === 3
                          ? 'border-r border-neutral-200/75'
                          : '';

                if (editMode) {
                  return (
                    <div
                      key={metric.key}
                      className={`relative text-left px-4 sm:px-5 py-2.5 flex items-center justify-between gap-2 bg-amber-50/30 ${mobileGridCls}`}
                    >
                      {isEditingThisKpi ? (
                        <input
                          type="text"
                          data-edit-kpi-input={metric.key}
                          value={kpiDraft}
                          autoFocus
                          onChange={(e) => {
                            setKpiDraft(e.target.value);
                            markEditModeDirty();
                          }}
                          onBlur={() => {
                            renameKpiLabel(metric.key, kpiDraft);
                            setEditingKpiKey(null);
                          }}
                          onKeyDown={(e) => {
                            if (e.key === 'Enter') {
                              e.preventDefault();
                              renameKpiLabel(metric.key, kpiDraft);
                              setEditingKpiKey(null);
                            } else if (e.key === 'Escape') {
                              e.preventDefault();
                              setEditingKpiKey(null);
                            }
                          }}
                          className="h-6 flex-1 min-w-0 rounded border border-amber-400 bg-white px-1.5 text-[12px] font-medium text-neutral-900 focus:outline-none"
                        />
                      ) : (
                        <button
                          type="button"
                          data-edit-kpi-btn={metric.key}
                          onClick={() => {
                            setKpiDraft(displayLabel);
                            setEditingKpiKey(metric.key);
                          }}
                          title="Klik untuk ubah label kartu KPI ini"
                          className="inline-flex items-center gap-1 min-w-0 rounded px-1.5 py-0.5 -ml-1.5 border border-dashed border-amber-400/90 bg-white text-[12px] font-medium text-neutral-800 hover:bg-amber-100/70 truncate"
                        >
                          <Pencil className="w-2.5 h-2.5 text-amber-600 shrink-0" />
                          <span className="truncate">{displayLabel}</span>
                        </button>
                      )}
                      <span
                        className={`text-[16px] font-semibold font-mono tabular-nums shrink-0 leading-none ${metric.valueColor}`}
                      >
                        {metric.value.toLocaleString('id-ID')}
                      </span>
                    </div>
                  );
                }

                return (
                  <button
                    key={metric.key}
                    type="button"
                    onClick={() => handleKpiClick(metric.key)}
                    className={`relative text-left px-4 sm:px-5 py-3 flex items-baseline justify-between gap-2 transition-colors focus:outline-none focus-visible:bg-neutral-100/70 ${mobileGridCls} ${
                      isSelected ? 'bg-white' : 'hover:bg-neutral-100/60'
                    }`}
                  >
                    <span
                      className={`text-[13px] truncate ${
                        isSelected
                          ? 'font-semibold text-neutral-950'
                          : 'font-medium text-neutral-500'
                      }`}
                    >
                      {displayLabel}
                    </span>
                    <span
                      className={`text-[16px] font-semibold font-mono tabular-nums shrink-0 leading-none ${metric.valueColor}`}
                    >
                      {metric.value.toLocaleString('id-ID')}
                    </span>
                    {isSelected && (
                      <span
                        className="absolute bottom-0 left-0 right-0 h-[2px] bg-neutral-900"
                        aria-hidden="true"
                      />
                    )}
                  </button>
                );
              })}
            </section>
          )}

          {/* Active Module Surface */}
          {loading || (!activeCustomTable && !isTabDataReady(activeTab, readyTables)) ? (
            <div className="flex-1 bg-white p-6 flex flex-col gap-3">
              <span className="text-[13px] font-medium text-neutral-500">
                Memuat data {customization.brandTitle} · {customization.brandSubtitle}...
              </span>
              <div className="space-y-2 pt-2">
                {Array.from({ length: 8 }).map((_, i) => (
                  <div
                    key={i}
                    className="h-9 rounded-md bg-neutral-100 animate-pulse"
                    style={{ opacity: 1 - i * 0.08 }}
                  />
                ))}
              </div>
            </div>
          ) : activeCustomTable ? (
            <CustomTableGrid
              key={activeCustomTable.id}
              table={activeCustomTable}
              onNotify={showBanner}
            />
          ) : activeTab === 'itr' ? (
            <TransferGrid
              key="itr"
              records={state.itrRecords}
              kpiFilter={kpiFilter}
              initialSearch={itrJumpSearch}
              onClearKpiFilter={handleClearKpiFilter}
              onRefresh={handleRefresh}
              onUpdateCell={updateItr}
              onBulkUpdateCells={bulkUpdateItrCells}
              onBulkDeleteRows={bulkDeleteItr}
              onImportRows={importItrRows}
              onSyncToFromReport={syncToFromReport}
              onResetTable={resetItrTable}
              onSelectItrDetail={handleSelectItrDetail}
              onNotify={showBanner}
            />
          ) : activeTab === 'itr-gps' ? (
            <TransferGrid
              key="itr-gps"
              title="ITR GPS"
              columns={ITR_GPS_COLUMNS}
              reportSourceLabel="ITR - TOut - TIn Report GPS"
              syncButtonLabel="Sinkronkan TO dari Report GPS"
              exportFilePrefix="itr-gps-master"
              demoRowCountLabel="20 data contoh"
              importTitle="Import / Paste — ITR GPS (19 Kolom)"
              importDescription="Tempel baris Excel/CSV 19 kolom SAP ITR GPS (Document Number, Posting Date, Date of Update, Due Date, Generation Time, Filter, To Warehouse Code, Store Name, Customer/Vendor Code, Total Quantity, Total Qty, Remarks, Document Status, Creatn Time - Incl. Secs, Update Full Time, Cancelation Date, Creation Date, Date of Reporting, Document Date)."
              importPlaceholder={
                'Document Number\tPosting Date\tDate of Update\tDue Date\tGeneration Time\tFilter\tTo Warehouse Code\tStore Name\tCustomer/Vendor Code\tTotal Quantity\tTotal Qty\tRemarks\tDocument Status\tCreatn Time - Incl. Secs\tUpdate Full Time\tCancelation Date\tCreation Date\tDate of Reporting\tDocument Date\n253300329\t24.01.25\t24.01.25\t24.01.25\t13:43\tGPS WHOLESALE\tGPS REGULAR\t\t\t1\t0\t253300329-GWH TO ONLINE-COL-1-TPK\tOpen\t134357\t13:43:57\t\t24.01.25\t\t'
              }
              records={state.itrGpsRecords}
              kpiFilter={kpiFilter}
              onClearKpiFilter={handleClearKpiFilter}
              onRefresh={handleRefresh}
              onUpdateCell={updateItrGps}
              onBulkUpdateCells={bulkUpdateItrGpsCells}
              onBulkDeleteRows={bulkDeleteItrGps}
              onImportRows={importItrGpsRows}
              onSyncToFromReport={syncGpsToFromReportGps}
              onResetTable={resetItrGpsTable}
              onSelectItrDetail={handleSelectItrGpsDetail}
              onNotify={showBanner}
            />
          ) : activeTab === 'report' ? (
            <ItrTOutTInReportGrid
              key="report"
              records={state.itrReportRecords}
              kpiFilter={kpiFilter}
              onClearKpiFilter={handleClearKpiFilter}
              onRefresh={handleRefresh}
              onUpdateCell={updateItrReport}
              onBulkUpdateCells={bulkUpdateItrReportCells}
              onBulkDeleteRows={bulkDeleteItrReport}
              onImportRows={importItrReportRows}
              onResetTable={resetItrReportTable}
              onNotify={showBanner}
            />
          ) : activeTab === 'report-gps' ? (
            <ItrTOutTInReportGrid
              key="report-gps"
              title="ITR - TOut - TIn Report GPS"
              subtitle="Template 20 kolom SAP GPS (Brand, ITR, TOut, TIn, iReap Doc & Remarks)"
              exportFilePrefix="itr-tout-tin-report-gps"
              demoRowCountLabel="20 data contoh"
              importDescription="Tempel data 20 kolom langsung dari SAP/Excel GPS (Brand s/d TO Remarks) atau unggah file CSV/TSV. Penyimpanan ini khusus untuk template ITR - TOut - TIn Report GPS."
              importPlaceholder={
                'Brand\tITR Number\tITR Status\tITR Date\tFrom WH\tTo WH\tReason\tITR Qty\tTO Number\nFITFLOP\t193300000\tClosed\t11.04.19\tRTGDPPIM\tGRG10001\tStock Consolidation\t126.00\t193500005'
              }
              records={state.itrReportGpsRecords}
              kpiFilter={kpiFilter}
              onClearKpiFilter={handleClearKpiFilter}
              onRefresh={handleRefresh}
              onUpdateCell={updateItrReportGps}
              onBulkUpdateCells={bulkUpdateItrReportGpsCells}
              onBulkDeleteRows={bulkDeleteItrReportGps}
              onImportRows={importItrReportGpsRows}
              onResetTable={resetItrReportGpsTable}
              onNotify={showBanner}
            />
          ) : activeTab === 'so' ? (
            <PoReportGrid
              key="so"
              title="SO YUNA"
              gridTitle="SO YUNA"
              subtitle={
                <>
                  Template <span className="font-mono font-medium text-neutral-700">13 kolom</span> SAP · Sinkron otomatis dengan{' '}
                  <span className="font-mono font-medium text-neutral-700">Intercompany Report</span>{' '}
                  &amp;{' '}
                  <span className="font-mono font-medium text-neutral-700">SO WHOLESALE YUNA</span>{' '}
                  (SO Number)
                </>
              }
              importTitle="Import / Paste — SO YUNA (13 Kolom)"
              importDescription="Mendukung format 13 kolom SAP SO YUNA (Document Number, Posting Date, Date of Update, Due Date, Generation Time, Filter, To Warehouse Code, Store Name, Customer/Vendor Code, Total Quantity, Remarks, Document Status, BRAND) dan tetap sinkron dengan Intercompany Report & SO WHOLESALE YUNA."
              tertiarySyncLabel="Sinkronkan dari SO WHOLESALE YUNA"
              tertiarySyncSourceLabel="SO WHOLESALE YUNA"
              records={state.soReportRecords}
              onRefresh={handleRefresh}
              onUpdateCell={updateSoReport}
              onBulkUpdateCells={bulkUpdateSoReportCells}
              onBulkDeleteRows={bulkDeleteSoReport}
              onImportRows={importSoReportRows}
              onSyncItrAndStores={syncSoItrAndStores}
              onSyncFromIntercompany={syncSoFromIntercompany}
              onSyncTertiary={syncSoFromSoWholesaleYuna}
              onResetTable={resetSoReportTable}
              onNotify={showBanner}
            />
          ) : activeTab === 'so-gps' ? (
            <PoReportGrid
              key="so-gps"
              title="SO GPS"
              gridTitle="SO GPS"
              exportFilePrefix="so-gps-report"
              secondarySyncLabel="Sinkronkan dari SO WHOLESALE GPS"
              secondarySyncSourceLabel="SO WHOLESALE GPS"
              subtitle={
                <>
                  Template <span className="font-mono font-medium text-neutral-700">13 kolom</span> SAP · Sinkron otomatis dengan{' '}
                  <span className="font-mono font-medium text-neutral-700">SO WHOLESALE GPS</span>
                </>
              }
              importTitle="Import / Paste — SO GPS (13 Kolom)"
              importDescription="Mendukung format 13 kolom SAP SO GPS (Document Number, Posting Date, Date of Update, Due Date, Generation Time, Filter, To Warehouse Code, Store Name, Customer/Vendor Code, Total Quantity, Remarks, Document Status, BRAND) dan sinkron otomatis ke SO WHOLESALE GPS."
              importPlaceholder={
                'Document Number\tPosting Date\tDate of Update\tDue Date\tGeneration Time\tFilter\tTo Warehouse Code\tStore Name\tCustomer/Vendor Code\tTotal Quantity\tRemarks\tDocument Status\tBRAND\n261058337\t10.11.26\t10.11.26\t10.11.26\t17:25\t\t\t\tBUKIT MAS ABADI\t2\tIT HYD 2 PCS TO BUKIT MAS ABADI\tOpen\tHYDROFLASK'
              }
              records={state.soGpsReportRecords}
              onRefresh={handleRefresh}
              onUpdateCell={updateSoGpsReport}
              onBulkUpdateCells={bulkUpdateSoGpsReportCells}
              onBulkDeleteRows={bulkDeleteSoGpsReport}
              onImportRows={importSoGpsReportRows}
              onSyncItrAndStores={syncSoGpsItrAndStores}
              onSyncFromIntercompany={syncSoGpsFromSoWholesaleGps}
              onResetTable={resetSoGpsReportTable}
              onNotify={showBanner}
            />
          ) : activeTab === 'so-wholesale-yuna' ? (
            <SoWholesaleGrid
              key="so-wholesale-yuna"
              title="SO WHOLESALE YUNA"
              subtitle="Template 16 kolom SAP Wholesale YUNA (Brand, Customer, SO Qty, DO Qty & Remarks)"
              exportFilePrefix="so-wholesale-yuna"
              demoRowCountLabel="31 data contoh"
              importDescription="Tempel data 16 kolom langsung dari SAP/Excel SO WHOLESALE YUNA (Brand s/d Remarks Delivery) atau unggah file CSV/TSV."
              records={state.soWholesaleYunaRecords}
              onRefresh={handleRefresh}
              onUpdateCell={updateSoWholesaleYuna}
              onBulkUpdateCells={bulkUpdateSoWholesaleYunaCells}
              onBulkDeleteRows={bulkDeleteSoWholesaleYuna}
              onImportRows={importSoWholesaleYunaRows}
              onResetTable={resetSoWholesaleYunaTable}
              onNotify={showBanner}
            />
          ) : activeTab === 'so-wholesale-gps' ? (
            <SoWholesaleGrid
              key="so-wholesale-gps"
              title="SO WHOLESALE GPS"
              columns={SO_WHOLESALE_GPS_COLUMNS}
              subtitle="Template 16 kolom SAP Wholesale GPS (Brand, Customer, Qty SO, Qty Delivery & Remarks)"
              exportFilePrefix="so-wholesale-gps"
              demoRowCountLabel="31 data contoh"
              importDescription="Tempel data 16 kolom langsung dari SAP/Excel SO WHOLESALE GPS (Brand s/d Remarks Delivery dengan header Qty SO & Qty Delivery) atau unggah file CSV/TSV."
              importPlaceholder={
                'Brand\tCustomer Code\tCustomer Name\tSO Number\tSO Status\tSO Status Cancel\tRef Number\tSO Date\tQty SO\tRemarks SO\tDO Number\tDO Status\tDO Status Cancel\tDO Date\tQty Delivery\tRemarks Delivery\nFITFLOP\tC00001\tPT GRANDIA PRIMATAMA SENTOSA\t191000001\tClosed\tN\t192100001\t10.04.19\t20.00\tSO GPS WHOLESALE\t191100001\tClosed\tN\t12.04.19\t20.00\tDO GPS WHOLESALE'
              }
              records={state.soWholesaleGpsRecords}
              onRefresh={handleRefresh}
              onUpdateCell={updateSoWholesaleGps}
              onBulkUpdateCells={bulkUpdateSoWholesaleGpsCells}
              onBulkDeleteRows={bulkDeleteSoWholesaleGps}
              onImportRows={importSoWholesaleGpsRows}
              onResetTable={resetSoWholesaleGpsTable}
              onNotify={showBanner}
            />
          ) : activeTab === 'intercompany' ? (
            <IntercompanyReportGrid
              records={state.intercompanyReportRecords}
              onRefresh={handleRefresh}
              onUpdateCell={updateIntercompany}
              onBulkUpdateCells={bulkUpdateIntercompanyCells}
              onBulkDeleteRows={bulkDeleteIntercompany}
              onImportRows={importIntercompanyRows}
              onResetTable={resetIntercompanyTable}
              onNotify={showBanner}
            />
          ) : activeTab === 'report-all' ? (
            <ReportAllGrid
              key="report-all"
              state={state}
              writeBack={reportAllWriteBack}
              onRefresh={handleRefresh}
              onNotify={showBanner}
            />
          ) : activeTab === 'report-all-open' ? (
            <ReportAllGrid
              key="report-all-open"
              state={state}
              writeBack={reportAllWriteBack}
              onRefresh={handleRefresh}
              onNotify={showBanner}
              title="Report All Open"
              lockedStatus="Open"
              exportFilePrefix="report-all-open"
            />
          ) : activeTab === 'so-itr-list' ? (
            <ItrListView
              records={state.itrListRecords}
              itrRecords={state.itrRecords}
              onRefresh={handleRefresh}
              onUpdateCell={updateItrList}
              onBulkUpdateCells={bulkUpdateItrListCells}
              onBulkDeleteRows={bulkDeleteItrList}
              onImportRows={importItrListRows}
              onSyncTargets={syncItrListToTargets}
              onResetTable={resetItrListTable}
              onJumpToItr={handleJumpToItr}
              onNotify={showBanner}
            />
          ) : activeTab === 'store-name' ? (
            <StoreListView
              stores={state.stores}
              onRefresh={handleRefresh}
              onCreateStore={createStore}
              onUpdateStore={updateStore}
              onBulkUpdateCells={bulkUpdateStoreCells}
              onBulkDeleteRows={bulkDeleteStores}
              onImportStores={importStores}
              onSyncStoresToTargets={syncStoresToTargets}
              onResetTable={resetStoresTable}
              onLinkToWarehouseInItr={handleJumpToItr}
              onNotify={showBanner}
            />
          ) : activeTab === 'ringkasan' ? (
            <WarehouseSummaryView
              records={state.itrRecords}
              onDrillDownStore={handleJumpToItr}
            />
          ) : activeTab === 'multi-sheet-import' ? (
            <MultiSheetImportView
              handlers={multiSheetImportHandlers}
              currentCounts={multiSheetRowCounts}
              customTables={customization.customTables}
              navOverrides={customization.navOverrides}
              onNavigateToTab={handleSelectTab}
              onOpenBulkReset={() => setBulkResetModalOpen(true)}
              onNotify={showBanner}
            />
          ) : activeTab === 'ai-assistant' ? (
            <AiAssistantView
              appState={state}
              customTables={customization.customTables}
              onNotify={showBanner}
            />
          ) : (
            <ReportTabsView
              tab={(activeTab === 'sj-masuk' ? 'sj-masuk' : 'sj-keluar') as Extract<
                BuiltinTab,
                'sj-keluar' | 'sj-masuk'
              >}
              itrRecords={state.itrRecords}
              onUpdateItr={updateItr}
              onSelectItrDetail={handleSelectItrDetail}
            />
          )}
        </main>
      </div>

      {/* Non-intrusive Floating Toast Notification */}
      {bannerMessage && (
        <div
          role="status"
          className="fixed bottom-5 right-5 z-50 max-w-md bg-neutral-900 text-white px-4 py-2.5 rounded-lg shadow-lg border border-neutral-800 flex items-center gap-2.5 text-[12.5px]"
        >
          <CheckCircle2 className="w-4 h-4 text-emerald-400 shrink-0" />
          <span className="leading-snug">{bannerMessage}</span>
          <button
            type="button"
            onClick={() => setBannerMessage(null)}
            aria-label="Tutup notifikasi"
            className="text-neutral-400 hover:text-white transition-colors shrink-0 ml-1"
          >
            <X className="w-3.5 h-3.5" />
          </button>
        </div>
      )}

      {/* Modals & Drawers */}
      {createModalOpen && (
        <CreateItrModal
          open={createModalOpen}
          targetLabel={activeTab === 'itr-gps' ? 'ITR GPS' : 'ITR'}
          defaultFromWarehouse={activeTab === 'itr-gps' ? 'GRG10001' : 'YRG10001'}
          defaultFilter={activeTab === 'itr-gps' ? 'GPS REGULAR' : 'YUNA REGULAR'}
          stores={state.stores}
          onClose={() => setCreateModalOpen(false)}
          onCreate={async (payload) => {
            if (activeTab === 'itr-gps') {
              await createItrGps(payload);
              showBanner(`Dokumen ${payload.itrNumber} berhasil ditambahkan ke ITR GPS.`);
            } else {
              await createItr(payload);
              showBanner(`Dokumen ${payload.itrNumber} berhasil ditambahkan.`);
            }
          }}
        />
      )}

      <CreateCustomTableModal
        open={createTableModalOpen}
        groups={customization.groups}
        defaultGroupId={createTableDefaultGroup}
        onClose={() => setCreateTableModalOpen(false)}
        onCreate={(input) => {
          const created = addCustomTable(input);
          setActiveTab(created.id as ActiveTab);
          showBanner(`Tabel manual "${created.label}" berhasil dibuat.`);
          return created;
        }}
      />

      {detailRecord && (
        <ItrDetailDrawer
          record={detailRecord}
          stores={state.stores}
          onClose={() => setDetailRecordId(null)}
          onSave={async (id, patch) => {
            if (detailRecordSource === 'itr-gps') {
              await updateItrGps(id, patch);
              showBanner('Detail dokumen ITR GPS berhasil diperbarui.');
            } else {
              await updateItr(id, patch);
              showBanner('Detail dokumen ITR berhasil diperbarui.');
            }
          }}
        />
      )}

      <CloudSyncModal
        open={cloudModalOpen}
        onClose={() => setCloudModalOpen(false)}
        user={user}
        signingIn={signingIn}
        authError={authError}
        onSignIn={signInWithGoogle}
        onSignOut={signOutUser}
        onClearAuthError={clearAuthError}
        workspaceCode={workspaceCode}
        invitedWorkspaceCode={invitedWorkspaceCode}
        workspaceRole={workspaceRole}
        connected={syncInfo.connected}
        activeClients={syncInfo.activeClients}
        switchingWorkspace={switchingWorkspace}
        uploadingToCloud={uploadingToCloud}
        localSummary={localSummary}
        onSwitchWorkspace={async (code) => {
          await switchWorkspace(code);
          showBanner(`Berpindah ke ruang kerja bersama ${code}.`);
        }}
        onUploadLocalToCloud={async () => {
          const count = await uploadLocalToCloud();
          showBanner(`${count} baris data lokal berhasil diupload ke ruang kerja ${workspaceCode}.`);
          return count;
        }}
      />

      <BulkResetTemplatesModal
        open={bulkResetModalOpen}
        onClose={() => setBulkResetModalOpen(false)}
        handlers={bulkResetHandlers}
        currentCounts={multiSheetRowCounts}
        customTables={customization.customTables}
        navOverrides={customization.navOverrides}
        onNotify={showBanner}
      />
    </div>
  );
}

export default function App() {
  const rt = useRealtimeTransfers();
  const [bannerMessage, setBannerMessage] = useState<string | null>(null);
  const bannerTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null);

  const showBanner = useCallback((msg: string) => {
    setBannerMessage(msg);
    if (bannerTimerRef.current) clearTimeout(bannerTimerRef.current);
    bannerTimerRef.current = setTimeout(() => {
      setBannerMessage((prev) => (prev === msg ? null : prev));
    }, 5000);
  }, []);

  return (
    <ManualEditProvider
      customization={rt.customization}
      onSaveCustomization={rt.saveCustomization}
      onNotify={showBanner}
    >
      <AppWorkspace
        rt={rt}
        bannerMessage={bannerMessage}
        setBannerMessage={setBannerMessage}
        showBanner={showBanner}
      />
    </ManualEditProvider>
  );
}
