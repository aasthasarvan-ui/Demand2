import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { onAuthStateChanged, User } from 'firebase/auth';
import {
  AlertTriangle,
  Archive,
  BarChart3,
  CheckCircle2,
  ClipboardList,
  Cloud,
  Code2,
  Database,
  DatabaseBackup,
  Factory,
  FileSpreadsheet,
  IndianRupee,
  Layers,
  LayoutGrid,
  List,
  Menu,
  Package,
  PackageCheck,
  Palette,
  Printer,
  QrCode,
  RefreshCw,
  RotateCcw,
  Route as RouteIcon,
  Scale,
  ScanLine,
  Search,
  Table2,
  Trash2,
  Truck,
  Upload,
  X,
} from 'lucide-react';
import {
  ArchiveBackupSnapshot,
  ArchiveRecord,
  CleanedOrderRow,
  CloudWorkspaceInfo,
  DemandLogisticsMeta,
  DemandMatrixData,
  DeskMode,
  DispatchActivityEntry,
  DispatchChannel,
  FgDeductionMode,
  FgStockItem,
  ManualDemandEntryPayload,
  MultiTruckPackPlan,
  PendingDiffSummary,
  PendingOrderBaselineItem,
  QuickPlanMode,
  RoutePlanLine,
  RowWiseDemandLine,
  SheetTabId,
  ToastNotice,
  VariantShortageInfo,
  WorkspaceOpsConfig,
} from './types/demand';
import { SAMPLE_PENDING_ORDERS } from './data/samplePendingOrders';
import { auth, signInWithGoogle, signOutUser } from './firebase';
import {
  bootstrapUserWorkspace,
  hardResetCloudWorkspace,
  joinWorkspaceByCode,
  pushWorkspaceStateToCloud,
  subscribeToCloudWorkspace,
} from './utils/cloudSync';
import { COPIED_EVENT_NAME, CopiedNoticeDetail, copyTextToClipboard, uniqueNonEmpty } from './utils/clipboard';
import { extractDigits, nextUnusedColorCode, SHEET_TAB_COLORS } from './utils/colorEngine';
import {
  adjustCleanedAgainstSelectedArchive,
  annotateMultiSalesOrders,
  appendManualExcelToMatrix,
  appendManualLinesToMatrix,
  appendPartiesToMatrix,
  buildAllIndividualMatrices,
  buildAllMergedMatrix,
  buildDailyVehicleSummary,
  buildDemandMatrixFromArchiveIds,
  buildOrderPlanKey,
  buildProductTally,
  buildRemainingOpenBalance,
  buildSapPunchList,
  buildUniqueDemandId,
  computeMatrixVariantShortages,
  computeOverOpenQtyMap,
  ComputeRoutePlanResult,
  convertManualExcelToPendingRows,
  createDemandFromManualExcel,
  createDemandFromRouteLines,
  createManualDemand,
  deductArchivedFromCleaned,
  generateDemandInTypedSequence,
  getDistinctDemandSummaries,
  isArchiveDeducted,
  localDateIso,
  matchesPartyToken,
  normalizeArchiveRecords,
  normalizeSkuKey,
  pickHigherDemandStatus,
  reconcileCleanedDataForDeductedChange,
  routeMatches,
  tokenizeInSequence,
} from './utils/demandEngine';
import {
  applyFairRationingToMatrix,
  buildEffectiveFgStock,
  buildFullWorkspaceJsonPayload,
  buildPendingBaseline,
  buildShiftHandoverText,
  computePendingDiff,
  createEmptyWorkspaceOpsConfig,
  DEFAULT_WORKSPACE_OPS_CONFIG,
  enrichVariantShortagesWithPipeline,
  parseFullWorkspaceJsonPayload,
} from './utils/opsEngine';
import {
  downloadFgStockTemplate,
  downloadPendingOrderTemplate,
  exportArchiveBackupExcel,
  exportDispatchRegisterExcel,
  exportFullWorkbookExcel,
  exportPartialMaterialsExcel,
  exportProductTallyExcel,
  exportRouteWisePlanExcel,
  exportRowWiseExcel,
  exportSapPunchExcel,
  exportSingleMatrixExcel,
  parseArchiveBackupFile,
  parseFgStockFile,
  parsePendingOrderFile,
} from './utils/excelIO';
import { QuickInputView } from './components/QuickInputView';
import { RoutePlannerView } from './components/RoutePlannerView';
import { FgPipelineAndOpsHub, OpsHubSubTab } from './components/FgPipelineAndOpsHub';
import { DemandMatrixTable, DemandViewPage } from './components/DemandMatrixView';
import { RowWiseDemandView } from './components/RowWiseDemandView';
import {
  CleanedDataView,
  DailySummaryView,
  DemandArchiveView,
  ProductTallyView,
  RemainingBalanceView,
  SapPunchView,
} from './components/ArchiveAndOpsViews';
import { DispatchRegisterView, PartialMaterialsView } from './components/OpsRegisterViews';
import {
  BackupManagerModal,
  CloudSyncModal,
  ConfirmDialogModal,
  DeleteDemandModal,
  ExcelMacroExportModal,
  MarkObdModal,
  PreviewSavedDemandModal,
} from './components/ActionModals';
import {
  A5DriverChallanModal,
  BatchA5ChallanModal,
  BorrowStockModal,
  EodClosingWizardModal,
  PendingDiffModal,
  ReverseLoadingSlipModal,
  SapBulkObdPasteModal,
  SmartPendingReconcileModal,
  SmartReconcileDemandOption,
  TruckDowngradeModal,
} from './components/OpsFeatureModals';
import { DemandQrDownloadModal, QrScannedLandingModal } from './components/DemandQrModal';
import { QrScannerModal } from './components/QrScannerModal';
import { DecodedQrDemand, decodeQrDemandToken } from './utils/demandQr';
import { ManualDemandModal } from './components/ManualDemandModal';
import {
  ManualExcelPlanSubmitPayload,
  ManualExcelUploadModal,
} from './components/ManualExcelUploadModal';
import { GlobalSearchModal } from './components/GlobalSearchModal';
import { QuickCopyButton } from './components/CopyableValue';
import { LoadingFloorView, FreightSettlementView } from './components/LoadingFloorAndFreightViews';
import { WhatsAppOrderParserModal, SapBillingReconcilerModal } from './components/SmartOpsModals';
import { ThemeSettingsModal } from './components/ThemeSettingsModal';
import { OfflineIndicator, PWAInstallButton } from './components/PWAInstallControls';
import {
  applyThemeToDocument,
  AppThemeId,
  getInitialActiveThemeId,
  getInitialTableDensity,
  getSavedDefaultThemeId,
  getThemeDefinition,
  saveActiveThemeId,
  saveDefaultThemeId,
  saveTableDensity,
  TableDensityMode,
} from './utils/appThemes';

const STORAGE_KEYS = {
  cleaned: 'gaadidispatch_v16_cleaned',
  archive: 'gaadidispatch_v16_archive',
  colorCounter: 'gaadidispatch_v16_color_seq',
  backups: 'gaadidispatch_v16_backups',
  autoSave: 'gaadidispatch_v16_autosave',
  demandMeta: 'gaadidispatch_v16_demand_meta',
  bagWeightKg: 'gaadidispatch_v16_bag_weight_kg',
  fgStock: 'gaadidispatch_v17_fg_stock',
  fgDeductionMode: 'gaadidispatch_v17_fg_mode',
  opsConfig: 'gaadidispatch_v17_ops_config',
  pendingBaseline: 'gaadidispatch_v17_pending_baseline',
  pendingDiff: 'gaadidispatch_v17_pending_diff',
  showQrOnDemands: 'gaadidispatch_v17_show_qr_on_demands',
  includeQrInExcel: 'gaadidispatch_v17_include_qr_in_excel',
  deskMode: 'gaadidispatch_v17_desk_mode',
};

function readStorage<T>(key: string, fallback: T): T {
  try {
    const raw = localStorage.getItem(key);
    if (!raw) return fallback;
    return JSON.parse(raw) as T;
  } catch {
    return fallback;
  }
}

interface ConfirmPromptState {
  title: string;
  message: string;
  confirmLabel: string;
  cancelLabel?: string;
  tone?: 'primary' | 'danger';
  onConfirm: () => void;
  onCancel?: () => void;
}

const SHEET_NAV_ITEMS: Array<{
  id: SheetTabId;
  label: string;
  sheetCode: string;
  icon: React.ComponentType<{ className?: string }>;
}> = [
  { id: 'quick_input', label: 'Quick Input', sheetCode: 'Quick_Input', icon: LayoutGrid },
  { id: 'route_planner', label: 'Route Plan & FG', sheetCode: 'Route_Wise_Plan', icon: RouteIcon },
  { id: 'fg_pipeline', label: 'FG Pipeline & Ops', sheetCode: 'FG_Pipeline_Ops', icon: Factory },
  { id: 'demand_view', label: 'Demand View', sheetCode: 'Demand_View', icon: Table2 },
  { id: 'row_wise', label: 'Row-Wise Demand', sheetCode: 'Demand_Row_Wise', icon: List },
  { id: 'all_merged', label: 'All Merged', sheetCode: 'All_Demands_Merged', icon: Layers },
  { id: 'all_individual', label: 'All Individual', sheetCode: 'All_Demands_Individual', icon: Layers },
  { id: 'sap_punch', label: 'SAP Punch List', sheetCode: 'OBD_Punch_Sheet', icon: ClipboardList },
  { id: 'product_tally', label: 'Product Tally', sheetCode: 'Product_Tally', icon: Package },
  { id: 'partial_materials', label: 'Partial Materials', sheetCode: 'Partial_Reduced_Materials', icon: AlertTriangle },
  { id: 'dispatch_register', label: 'Dispatch Register', sheetCode: 'Dispatch_Register', icon: BarChart3 },
  { id: 'loading_floor', label: 'Loading Floor', sheetCode: 'Loading_Floor_Guard', icon: PackageCheck },
  { id: 'freight_ledger', label: 'Freight & Billing', sheetCode: 'Freight_Settlement', icon: IndianRupee },
  { id: 'demand_archive', label: 'Demand Archive', sheetCode: 'Demand_Archive', icon: Archive },
  { id: 'daily_summary', label: 'Daily Summary', sheetCode: 'Daily_Vehicle_Summary', icon: Truck },
  { id: 'remaining_balance', label: 'Remaining Balance', sheetCode: 'Remaining_Open_Balance', icon: Scale },
  { id: 'cleaned_data', label: 'Pending Orders', sheetCode: 'Cleaned_Data', icon: Database },
];

const DESK_MODE_TABS: Record<DeskMode, SheetTabId[] | null> = {
  BILLING: null,
  GODOWN: [
    'loading_floor',
    'fg_pipeline',
    'demand_view',
    'all_individual',
    'product_tally',
    'partial_materials',
    'quick_input',
    'demand_archive',
  ],
  GATE: [
    'loading_floor',
    'demand_view',
    'all_individual',
    'freight_ledger',
    'daily_summary',
    'demand_archive',
  ],
};

export function App() {
  const [activeTab, setActiveTab] = useState<SheetTabId>('quick_input');
  const [sidebarOpen, setSidebarOpen] = useState(false);
  const [deskMode, setDeskMode] = useState<DeskMode>(() => {
    try {
      const saved = localStorage.getItem(STORAGE_KEYS.deskMode);
      return saved === 'GODOWN' || saved === 'GATE' ? saved : 'BILLING';
    } catch {
      return 'BILLING';
    }
  });
  const [showAllDeskTabs, setShowAllDeskTabs] = useState(false);

  useEffect(() => {
    try {
      localStorage.setItem(STORAGE_KEYS.deskMode, deskMode);
    } catch {
      // Ignore storage error
    }
  }, [deskMode]);

  // Software Theme & Density Preferences
  const [appThemeId, setAppThemeId] = useState<AppThemeId>(() => getInitialActiveThemeId());
  const [defaultThemeId, setDefaultThemeId] = useState<AppThemeId>(() => getSavedDefaultThemeId());
  const [tableDensity, setTableDensity] = useState<TableDensityMode>(() =>
    getInitialTableDensity()
  );
  const [showThemeModal, setShowThemeModal] = useState(false);

  useEffect(() => {
    applyThemeToDocument(appThemeId, tableDensity);
  }, [appThemeId, tableDensity]);

  // Core workbook state persisted in localStorage
  const [cleanedData, setCleanedData] = useState<CleanedOrderRow[]>(() =>
    readStorage<CleanedOrderRow[]>(STORAGE_KEYS.cleaned, SAMPLE_PENDING_ORDERS)
  );
  const [archive, setArchive] = useState<ArchiveRecord[]>(() =>
    readStorage<ArchiveRecord[]>(STORAGE_KEYS.archive, [])
  );
  const [colorCounter, setColorCounter] = useState<number>(() =>
    readStorage<number>(STORAGE_KEYS.colorCounter, 0)
  );
  const [backups, setBackups] = useState<ArchiveBackupSnapshot[]>(() =>
    readStorage<ArchiveBackupSnapshot[]>(STORAGE_KEYS.backups, [])
  );
  const [demandMeta, setDemandMeta] = useState<Record<string, DemandLogisticsMeta>>(() =>
    readStorage<Record<string, DemandLogisticsMeta>>(STORAGE_KEYS.demandMeta, {})
  );
  const [defaultBagWeightKg, setDefaultBagWeightKg] = useState<number>(() =>
    readStorage<number>(STORAGE_KEYS.bagWeightKg, 50)
  );
  const [fgStock, setFgStock] = useState<FgStockItem[]>(() =>
    readStorage<FgStockItem[]>(STORAGE_KEYS.fgStock, [])
  );
  const [fgDeductionMode, setFgDeductionMode] = useState<FgDeductionMode>(() =>
    readStorage<FgDeductionMode>(STORAGE_KEYS.fgDeductionMode, 'UNPUNCHED')
  );
  const [opsConfig, setOpsConfig] = useState<WorkspaceOpsConfig>(() => ({
    ...createEmptyWorkspaceOpsConfig(),
    ...readStorage<Partial<WorkspaceOpsConfig>>(
      STORAGE_KEYS.opsConfig,
      DEFAULT_WORKSPACE_OPS_CONFIG
    ),
  }));
  const [pendingDiff, setPendingDiff] = useState<PendingDiffSummary | null>(() =>
    readStorage<PendingDiffSummary | null>(STORAGE_KEYS.pendingDiff, null)
  );
  const [showQrOnDemands, setShowQrOnDemands] = useState<boolean>(() =>
    readStorage<boolean>(STORAGE_KEYS.showQrOnDemands, true)
  );
  const [includeQrInExcel, setIncludeQrInExcel] = useState<boolean>(() =>
    readStorage<boolean>(STORAGE_KEYS.includeQrInExcel, true)
  );
  const [selectedPlannerRoute, setSelectedPlannerRoute] = useState<string>('ALL');

  const toggleShowQrOnDemands = useCallback(() => {
    setShowQrOnDemands((prev) => {
      const next = !prev;
      try {
        localStorage.setItem(STORAGE_KEYS.showQrOnDemands, JSON.stringify(next));
      } catch {
        // Ignore
      }
      return next;
    });
  }, []);

  const toggleIncludeQrInExcel = useCallback(() => {
    setIncludeQrInExcel((prev) => {
      const next = !prev;
      try {
        localStorage.setItem(STORAGE_KEYS.includeQrInExcel, JSON.stringify(next));
      } catch {
        // Ignore
      }
      return next;
    });
  }, []);

  // Combined live FG Stock = Morning Opening Stock + Daytime Mill Production Receipts
  const effectiveFgStock = useMemo(
    () => buildEffectiveFgStock(fgStock, opsConfig.productionReceipts),
    [fgStock, opsConfig.productionReceipts]
  );

  // Firebase Auth & Multi-PC Live Cloud Sync state
  const [firebaseUser, setFirebaseUser] = useState<User | null>(null);
  const [cloudWorkspace, setCloudWorkspace] = useState<CloudWorkspaceInfo | null>(null);
  const [syncBusy, setSyncBusy] = useState(false);
  const [showCloudModal, setShowCloudModal] = useState(false);
  const shardCountsRef = useRef<{ pending: number; archive: number }>({ pending: 0, archive: 0 });
  const isApplyingRemoteRef = useRef(false);
  const cloudReadyRef = useRef(false);
  const lastCloudDigestRef = useRef('');

  // Quick Input form state
  const [vehicleNo, setVehicleNo] = useState('');
  const [rawParties, setRawParties] = useState('');
  const [routeFilter, setRouteFilter] = useState('');
  const [planMode, setPlanMode] = useState<QuickPlanMode>('ALL');
  const [quickPosCode, setQuickPosCode] = useState('');
  const [lastUnmatchedTokens, setLastUnmatchedTokens] = useState<string[]>([]);

  // Active Demand_View matrix & dirty state
  const [currentMatrix, setCurrentMatrix] = useState<DemandMatrixData | null>(() => {
    const savedArch = readStorage<ArchiveRecord[]>(STORAGE_KEYS.archive, []);
    const summaries = getDistinctDemandSummaries(savedArch);
    if (summaries.length === 0) return null;
    const latest = summaries[summaries.length - 1];
    return buildDemandMatrixFromArchiveIds(savedArch, [latest.demandId]);
  });
  const [hasUnsavedEdits, setHasUnsavedEdits] = useState(false);
  const hasUnsavedEditsRef = useRef<boolean>(hasUnsavedEdits);
  hasUnsavedEditsRef.current = hasUnsavedEdits;
  const [undoStack, setUndoStack] = useState<DemandMatrixData[]>([]);
  const [autoSaveEnabled, setAutoSaveEnabled] = useState<boolean>(() =>
    readStorage<boolean>(STORAGE_KEYS.autoSave, true)
  );
  const archiveRef = useRef<ArchiveRecord[]>(archive);
  archiveRef.current = archive;
  const cleanedRef = useRef<CleanedOrderRow[]>(cleanedData);
  cleanedRef.current = cleanedData;
  const backupsRef = useRef<ArchiveBackupSnapshot[]>(backups);
  backupsRef.current = backups;
  const demandMetaRef = useRef<Record<string, DemandLogisticsMeta>>(demandMeta);
  demandMetaRef.current = demandMeta;
  const fgStockRef = useRef<FgStockItem[]>(fgStock);
  fgStockRef.current = fgStock;
  const opsConfigRef = useRef<WorkspaceOpsConfig>(opsConfig);
  opsConfigRef.current = opsConfig;
  const colorCounterRef = useRef<number>(colorCounter);
  colorCounterRef.current = colorCounter;
  const bagWeightRef = useRef<number>(defaultBagWeightKg);
  bagWeightRef.current = defaultBagWeightKg;

  // Modals & Toasts
  const [showPreviewModal, setShowPreviewModal] = useState(false);
  const [showGlobalSearch, setShowGlobalSearch] = useState(false);
  const [markObdDefaultId, setMarkObdDefaultId] = useState<string | null>(null);
  const [deleteDefaultId, setDeleteDefaultId] = useState<string | null>(null);
  const [showBackupModal, setShowBackupModal] = useState(false);
  const [showExcelMacroModal, setShowExcelMacroModal] = useState(false);
  const [showManualExcelModal, setShowManualExcelModal] = useState(false);
  const [opsHubInitialSubTab, setOpsHubInitialSubTab] = useState<OpsHubSubTab>('fg_pipeline');
  const [showReverseLoadingModal, setShowReverseLoadingModal] = useState(false);
  const [showA5ChallanModal, setShowA5ChallanModal] = useState(false);
  const [showBatchChallanModal, setShowBatchChallanModal] = useState(false);
  const [showDowngradeModal, setShowDowngradeModal] = useState(false);
  const [showBorrowModal, setShowBorrowModal] = useState(false);
  const [showBulkObdModal, setShowBulkObdModal] = useState(false);
  const [showWhatsAppParserModal, setShowWhatsAppParserModal] = useState(false);
  const [showSapBillingModal, setShowSapBillingModal] = useState(false);
  const [showEodWizard, setShowEodWizard] = useState(false);
  const [showPendingDiffModal, setShowPendingDiffModal] = useState(false);
  const [showDemandQrModal, setShowDemandQrModal] = useState(false);
  const [showQrScannerModal, setShowQrScannerModal] = useState(false);
  const [qrModalMatrix, setQrModalMatrix] = useState<DemandMatrixData | null>(null);
  const [qrScannedDemand, setQrScannedDemand] = useState<DecodedQrDemand | null>(null);
  const [qrAutoDownloaded, setQrAutoDownloaded] = useState(false);
  const [manualModalState, setManualModalState] = useState<{
    open: boolean;
    mode: 'create' | 'append';
    prefillDr?: string;
  } | null>(null);
  const [pendingReuploadState, setPendingReuploadState] = useState<{
    rows: CleanedOrderRow[];
    fileName: string;
    colSummary: string;
    archiveDemands: SmartReconcileDemandOption[];
    finalizeUploadDiff: () => void;
  } | null>(null);
  const [confirmPrompt, setConfirmPrompt] = useState<ConfirmPromptState | null>(null);
  const [toasts, setToasts] = useState<ToastNotice[]>([]);

  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const backupFileInputRef = useRef<HTMLInputElement | null>(null);
  const jsonWorkspaceInputRef = useRef<HTMLInputElement | null>(null);
  const lastQtyUndoRef = useRef<{ key: string; at: number } | null>(null);

  // Debounced localStorage persistence for large arrays (keeps typing & UI crisp) + flush on close
  useEffect(() => {
    const timer = setTimeout(() => {
      try {
        localStorage.setItem(STORAGE_KEYS.cleaned, JSON.stringify(cleanedData));
      } catch {
        // Storage quota ignored
      }
    }, 380);
    return () => clearTimeout(timer);
  }, [cleanedData]);

  useEffect(() => {
    const timer = setTimeout(() => {
      try {
        localStorage.setItem(STORAGE_KEYS.archive, JSON.stringify(archive));
      } catch {
        // Storage quota ignored
      }
    }, 380);
    return () => clearTimeout(timer);
  }, [archive]);

  useEffect(() => {
    try {
      localStorage.setItem(STORAGE_KEYS.colorCounter, JSON.stringify(colorCounter));
    } catch {
      // Storage quota ignored
    }
  }, [colorCounter]);

  useEffect(() => {
    const timer = setTimeout(() => {
      try {
        localStorage.setItem(STORAGE_KEYS.backups, JSON.stringify(backups));
      } catch {
        // Storage quota ignored
      }
    }, 450);
    return () => clearTimeout(timer);
  }, [backups]);

  useEffect(() => {
    try {
      localStorage.setItem(STORAGE_KEYS.autoSave, JSON.stringify(autoSaveEnabled));
    } catch {
      // Storage quota ignored
    }
  }, [autoSaveEnabled]);

  useEffect(() => {
    const timer = setTimeout(() => {
      try {
        localStorage.setItem(STORAGE_KEYS.demandMeta, JSON.stringify(demandMeta));
      } catch {
        // Storage quota ignored
      }
    }, 300);
    return () => clearTimeout(timer);
  }, [demandMeta]);

  useEffect(() => {
    try {
      localStorage.setItem(STORAGE_KEYS.bagWeightKg, JSON.stringify(defaultBagWeightKg));
    } catch {
      // Storage quota ignored
    }
  }, [defaultBagWeightKg]);

  useEffect(() => {
    const timer = setTimeout(() => {
      try {
        localStorage.setItem(STORAGE_KEYS.fgStock, JSON.stringify(fgStock));
      } catch {
        // Storage quota ignored
      }
    }, 350);
    return () => clearTimeout(timer);
  }, [fgStock]);

  useEffect(() => {
    try {
      localStorage.setItem(STORAGE_KEYS.fgDeductionMode, JSON.stringify(fgDeductionMode));
    } catch {
      // Storage quota ignored
    }
  }, [fgDeductionMode]);

  useEffect(() => {
    const timer = setTimeout(() => {
      try {
        localStorage.setItem(STORAGE_KEYS.opsConfig, JSON.stringify(opsConfig));
      } catch {
        // Storage quota ignored
      }
    }, 350);
    return () => clearTimeout(timer);
  }, [opsConfig]);

  useEffect(() => {
    const flushStorage = () => {
      try {
        localStorage.setItem(STORAGE_KEYS.cleaned, JSON.stringify(cleanedRef.current));
        localStorage.setItem(STORAGE_KEYS.archive, JSON.stringify(archiveRef.current));
        localStorage.setItem(STORAGE_KEYS.backups, JSON.stringify(backupsRef.current));
        localStorage.setItem(STORAGE_KEYS.demandMeta, JSON.stringify(demandMetaRef.current));
        localStorage.setItem(STORAGE_KEYS.fgStock, JSON.stringify(fgStockRef.current));
        localStorage.setItem(STORAGE_KEYS.opsConfig, JSON.stringify(opsConfigRef.current));
      } catch {
        // Storage quota ignored
      }
    };
    window.addEventListener('beforeunload', flushStorage);
    window.addEventListener('pagehide', flushStorage);
    return () => {
      window.removeEventListener('beforeunload', flushStorage);
      window.removeEventListener('pagehide', flushStorage);
    };
  }, []);

  const activeTabRef = useRef<SheetTabId>(activeTab);
  activeTabRef.current = activeTab;
  const saveActionRef = useRef<() => void>(() => {});

  // Global keyboard shortcuts: Ctrl+K Quick Search, Ctrl+S Save Edited Demand
  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'k') {
        e.preventDefault();
        setShowGlobalSearch((prev) => !prev);
      } else if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 's') {
        if (activeTabRef.current === 'demand_view') {
          e.preventDefault();
          saveActionRef.current();
        }
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, []);

  const pushToast = useCallback(
    (type: ToastNotice['type'], title: string, message: string) => {
      const id = `toast_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`;
      setToasts((prev) => [...prev.slice(-3), { id, type, title, message }]);
      setTimeout(() => {
        setToasts((prev) => prev.filter((t) => t.id !== id));
      }, 5500);
    },
    []
  );

  const isDemandIdLocked = useCallback((demandId: string | undefined | null): boolean => {
    if (!demandId) return false;
    const idUp = demandId.trim().toUpperCase();
    const meta = demandMetaRef.current[demandId];
    if (meta?.isLocked === false) return false;
    if (meta?.isLocked === true) return true;
    if (meta?.dockStage === 'OUT') return true;
    return archiveRef.current.some(
      (r) =>
        r.demandId.trim().toUpperCase() === idUp &&
        (Boolean(r.sapObdNo?.trim()) ||
          (r.status || '').trim().toUpperCase().startsWith('SAP PUNCHED'))
    );
  }, []);

  const checkLockedDemandGuard = useCallback(
    (demandId: string | undefined | null): boolean => {
      if (!isDemandIdLocked(demandId)) return false;
      pushToast(
        'warning',
        'Demand Edit-Locked',
        'SAP Punched / Dispatched gaadi locked hai. Edit karne ke liye Demand View mein "Unlock to Edit" click karein.'
      );
      return true;
    },
    [isDemandIdLocked, pushToast]
  );

  const handleUpdateShortageReason = useCallback(
    (recordId: string, nextReason: string) => {
      if (!recordId || !nextReason.trim()) return;
      setArchive((prev) =>
        prev.map((rec) => (rec.id === recordId ? { ...rec, shortageReason: nextReason } : rec))
      );
      pushToast('success', 'Shortage Tag Updated', `Marked reduction reason as "${nextReason}".`);
    },
    [pushToast]
  );

  const handleExportFullWorkspaceJson = useCallback(() => {
    try {
      const jsonText = buildFullWorkspaceJsonPayload({
        cleanedData: cleanedRef.current,
        archive: archiveRef.current,
        colorCounter: colorCounterRef.current,
        defaultBagWeightKg: bagWeightRef.current,
        fgDeductionMode,
        fgStock: fgStockRef.current,
        demandMeta: demandMetaRef.current,
        opsConfig: opsConfigRef.current,
      });
      const stamp = localDateIso().replace(/-/g, '');
      const blob = new Blob([jsonText], { type: 'application/json;charset=utf-8' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = `GaadiDispatch_Full_Workspace_${stamp}.json`;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
      pushToast(
        'success',
        'Full Workspace .json Saved',
        'Complete backup (Pending + Archive + FG + Drivers + Rules) downloaded.'
      );
    } catch (err) {
      pushToast(
        'error',
        'JSON Export Failed',
        err instanceof Error ? err.message : 'Unable to export workspace JSON.'
      );
    }
  }, [fgDeductionMode, pushToast]);

  const handleImportFullWorkspaceJsonFile = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    try {
      const text = await file.text();
      const parsed = parseFullWorkspaceJsonPayload(text);
      if (!parsed) {
        pushToast(
          'error',
          'Invalid Workspace Backup',
          'Selected file GaadiDispatch Full Workspace (.json) format mein nahi hai.'
        );
        return;
      }
      setCleanedData(parsed.cleanedData);
      setArchive(parsed.archive);
      setColorCounter(parsed.colorCounter);
      setDefaultBagWeightKg(parsed.defaultBagWeightKg);
      setFgDeductionMode(parsed.fgDeductionMode);
      setFgStock(parsed.fgStock);
      setDemandMeta(parsed.demandMeta);
      setOpsConfig({ ...createEmptyWorkspaceOpsConfig(), ...parsed.opsConfig });
      const summaries = getDistinctDemandSummaries(parsed.archive);
      setCurrentMatrix(
        summaries.length > 0
          ? buildDemandMatrixFromArchiveIds(parsed.archive, [summaries[summaries.length - 1].demandId])
          : null
      );
      setUndoStack([]);
      setHasUnsavedEdits(false);
      setShowBackupModal(false);
      pushToast(
        'success',
        'Full Workspace Restored',
        `Loaded ${parsed.cleanedData.length} pending rows, ${parsed.archive.length} archive rows & ${parsed.fgStock.length} FG SKUs.`
      );
    } catch (err) {
      pushToast(
        'error',
        'Restore Failed',
        err instanceof Error ? err.message : 'Unable to read workspace .json file.'
      );
    }
  };

  // Global 1-click copy toast feedback (Sales Order, DR Code, Material Code, Table TSV, etc.)
  useEffect(() => {
    const handleCopied = (event: Event) => {
      const detail = (event as CustomEvent<CopiedNoticeDetail>).detail;
      if (!detail) return;
      const id = `copy_${Date.now()}_${Math.random().toString(36).slice(2, 5)}`;
      setToasts((prev) => [
        ...prev.filter((t) => !t.id.startsWith('copy_')).slice(-2),
        { id, type: 'success', title: `Copied ${detail.label}`, message: detail.preview },
      ]);
      setTimeout(() => {
        setToasts((prev) => prev.filter((t) => t.id !== id));
      }, 2200);
    };
    window.addEventListener(COPIED_EVENT_NAME, handleCopied);
    return () => window.removeEventListener(COPIED_EVENT_NAME, handleCopied);
  }, []);

  // Handle Demand QR scan (?qrd=...) -> decode & auto-download Demand Excel immediately
  useEffect(() => {
    if (typeof window === 'undefined') return;
    const searchParams = new URLSearchParams(window.location.search);
    let qrdToken = searchParams.get('qrd') || '';
    if (!qrdToken && window.location.hash.includes('qrd=')) {
      const hashPart = window.location.hash.replace(/^#/, '');
      qrdToken = new URLSearchParams(hashPart).get('qrd') || '';
    }
    if (!qrdToken) return;

    let cancelled = false;
    void decodeQrDemandToken(qrdToken).then(async (decoded) => {
      if (cancelled) return;
      if (!decoded) {
        setToasts((prev) => [
          ...prev.slice(-3),
          {
            id: `qr_err_${Date.now()}`,
            type: 'error',
            title: 'Invalid Demand QR Link',
            message: 'Scanned QR link could not be decoded. Please regenerate the Demand QR.',
          },
        ]);
        return;
      }
      setQrScannedDemand(decoded);
      try {
        await exportSingleMatrixExcel(
          decoded.matrix,
          [],
          'demand_view',
          [],
          decoded.logisticsMeta,
          bagWeightRef.current || 50
        );
        if (!cancelled) setQrAutoDownloaded(true);
      } catch {
        // Mobile browsers blocking automatic download still show the one-tap Download button inside modal
      }
    });

    return () => {
      cancelled = true;
    };
  }, []);

  const computeSyncDigest = useCallback(
    (
      cRows: CleanedOrderRow[],
      aRows: ArchiveRecord[],
      cCounter: number,
      bagKg: number,
      metaMap: Record<string, DemandLogisticsMeta>,
      fgRows: FgStockItem[],
      opsCfg: WorkspaceOpsConfig
    ) =>
      JSON.stringify({
        c: cRows.length,
        a: aRows.length,
        cc: cCounter,
        bw: bagKg,
        m: metaMap,
        fg: fgRows.map((f) => `${f.materialCode}:${f.stockQty}`),
        ops: opsCfg,
        aLast: aRows[aRows.length - 1]?.id || '',
        aQty: aRows.reduce((s, r) => s + (Number(r.qty) || 0), 0),
        cQty: cRows.reduce((s, r) => s + (Number(r.openQuantity) || 0), 0),
      }),
    []
  );

  // Firebase Auth listener & automatic workspace bootstrap
  useEffect(() => {
    const unsub = onAuthStateChanged(auth, (user) => {
      setFirebaseUser(user);
      if (!user) {
        setCloudWorkspace(null);
        cloudReadyRef.current = false;
        lastCloudDigestRef.current = '';
        return;
      }
      setSyncBusy(true);
      void bootstrapUserWorkspace(user, {
        cleanedData: cleanedRef.current,
        archive: archiveRef.current,
        demandMeta: demandMetaRef.current,
        fgStock: fgStockRef.current,
        opsConfig: opsConfigRef.current,
        colorCounter: colorCounterRef.current,
        defaultBagWeightKg: bagWeightRef.current,
      })
        .then(({ workspace, isBrandNew }) => {
          setCloudWorkspace(workspace);
          // Only mark ready immediately for brand-new workspaces; existing ones wait for shard hydration
          if (isBrandNew) {
            cloudReadyRef.current = true;
            lastCloudDigestRef.current = computeSyncDigest(
              cleanedRef.current,
              archiveRef.current,
              colorCounterRef.current,
              bagWeightRef.current,
              demandMetaRef.current,
              fgStockRef.current,
              opsConfigRef.current
            );
            pushToast(
              'success',
              'Cloud Workspace Created',
              `Live sync active (${workspace.joinCode}). Share this code with another PC to sync together.`
            );
          } else {
            cloudReadyRef.current = false;
          }
        })
        .catch((err) => {
          pushToast(
            'error',
            'Cloud Sync Setup Failed',
            err instanceof Error ? err.message : 'Unable to connect to cloud workspace.'
          );
        })
        .finally(() => {
          setSyncBusy(false);
        });
    });
    return () => unsub();
  }, [pushToast, computeSyncDigest]);

  // Live Firestore real-time subscription whenever connected to a workspace
  useEffect(() => {
    if (!firebaseUser || !cloudWorkspace?.workspaceId) return;
    const unsub = subscribeToCloudWorkspace(cloudWorkspace.workspaceId, {
      onWorkspaceInfo: (info, meta) => {
        setCloudWorkspace(info);
        shardCountsRef.current = {
          pending: meta.pendingShardCount,
          archive: meta.archiveShardCount,
        };
        isApplyingRemoteRef.current = true;
        setColorCounter((prev) => {
          if (
            meta.colorCounter === 0 &&
            meta.pendingShardCount === 0 &&
            meta.archiveShardCount === 0
          ) {
            return 0;
          }
          return Math.max(prev, meta.colorCounter);
        });
        setDefaultBagWeightKg(meta.defaultBagWeightKg);
        setTimeout(() => {
          isApplyingRemoteRef.current = false;
        }, 120);
      },
      onDataLoaded: (data) => {
        isApplyingRemoteRef.current = true;
        const nextCleaned = data.cleanedData !== undefined ? data.cleanedData : cleanedRef.current;
        const nextArchive = data.archive !== undefined ? data.archive : archiveRef.current;
        const nextMeta = data.demandMeta !== undefined ? data.demandMeta : demandMetaRef.current;
        const nextFg = data.fgStock !== undefined ? data.fgStock : fgStockRef.current;
        const nextOps =
          data.opsConfig !== undefined
            ? { ...createEmptyWorkspaceOpsConfig(), ...data.opsConfig }
            : opsConfigRef.current;

        if (data.cleanedData !== undefined) {
          setCleanedData(data.cleanedData);
        }
        if (data.archive !== undefined) {
          setArchive(data.archive);
          if (!hasUnsavedEditsRef.current) {
            if (data.archive.length === 0) {
              setCurrentMatrix(null);
            } else {
              const summaries = getDistinctDemandSummaries(data.archive);
              if (summaries.length > 0) {
                const summaryIds = new Set(summaries.map((s) => s.demandId));
                const latestId = summaries[summaries.length - 1].demandId;
                setCurrentMatrix((prev) => {
                  if (prev && prev.isMultiDemand) return prev;
                  if (prev && summaryIds.has(prev.demandId)) {
                    return buildDemandMatrixFromArchiveIds(data.archive!, [prev.demandId]);
                  }
                  return buildDemandMatrixFromArchiveIds(data.archive!, [latestId]);
                });
              } else {
                setCurrentMatrix(null);
              }
            }
          }
        }
        if (data.demandMeta !== undefined) {
          setDemandMeta(data.demandMeta);
        }
        if (data.fgStock !== undefined) {
          setFgStock(data.fgStock);
        }
        if (data.opsConfig !== undefined) {
          setOpsConfig(nextOps);
        }

        if (data.initialHydrationComplete) {
          cloudReadyRef.current = true;
          lastCloudDigestRef.current = computeSyncDigest(
            nextCleaned,
            nextArchive,
            colorCounterRef.current,
            bagWeightRef.current,
            nextMeta,
            nextFg,
            nextOps
          );
        }

        setTimeout(() => {
          isApplyingRemoteRef.current = false;
        }, 150);
      },
      onError: (err) => {
        pushToast(
          'error',
          'Live Sync Interrupted',
          err instanceof Error ? err.message : 'Could not read cloud workspace.'
        );
      },
    });
    return () => unsub();
  }, [firebaseUser, cloudWorkspace?.workspaceId, pushToast, computeSyncDigest]);

  // Debounced auto-push local edits to Cloud Firestore when signed in
  useEffect(() => {
    if (!firebaseUser || !cloudWorkspace?.workspaceId || !cloudReadyRef.current) return;
    if (isApplyingRemoteRef.current) return;

    const digest = computeSyncDigest(
      cleanedData,
      archive,
      colorCounter,
      defaultBagWeightKg,
      demandMeta,
      fgStock,
      opsConfig
    );
    if (digest === lastCloudDigestRef.current) return;

    const timer = setTimeout(() => {
      if (
        isApplyingRemoteRef.current ||
        !cloudReadyRef.current ||
        !firebaseUser ||
        !cloudWorkspace?.workspaceId
      ) {
        return;
      }
      lastCloudDigestRef.current = digest;
      void pushWorkspaceStateToCloud(
        firebaseUser,
        cloudWorkspace.workspaceId,
        {
          cleanedData,
          archive,
          demandMeta,
          fgStock,
          opsConfig,
          colorCounter,
          defaultBagWeightKg,
        },
        shardCountsRef.current.pending,
        shardCountsRef.current.archive
      )
        .then((counts) => {
          shardCountsRef.current = {
            pending: counts.pendingShardCount,
            archive: counts.archiveShardCount,
          };
        })
        .catch(() => {
          // Handled inside pushWorkspaceStateToCloud / ErrorBoundary
        });
    }, 900);

    return () => clearTimeout(timer);
  }, [
    firebaseUser,
    cloudWorkspace?.workspaceId,
    cleanedData,
    archive,
    demandMeta,
    fgStock,
    opsConfig,
    colorCounter,
    defaultBagWeightKg,
    computeSyncDigest,
  ]);

  const handleSignInGoogle = async () => {
    setSyncBusy(true);
    try {
      await signInWithGoogle();
      pushToast('success', 'Signed In with Google', 'Connecting to your live cloud workspace...');
    } catch (err) {
      pushToast(
        'error',
        'Google Sign-In Cancelled',
        err instanceof Error ? err.message : 'Unable to sign in right now.'
      );
    } finally {
      setSyncBusy(false);
    }
  };

  const handleSignOutCloud = async () => {
    setSyncBusy(true);
    try {
      await signOutUser();
      setCloudWorkspace(null);
      cloudReadyRef.current = false;
      pushToast('info', 'Signed Out', 'Switched to local browser storage mode.');
    } catch (err) {
      pushToast(
        'error',
        'Sign-Out Failed',
        err instanceof Error ? err.message : 'Unable to sign out.'
      );
    } finally {
      setSyncBusy(false);
    }
  };

  const handleManualPushCloud = async () => {
    if (!firebaseUser || !cloudWorkspace?.workspaceId) return;
    setSyncBusy(true);
    try {
      const counts = await pushWorkspaceStateToCloud(
        firebaseUser,
        cloudWorkspace.workspaceId,
        {
          cleanedData,
          archive,
          demandMeta,
          fgStock,
          opsConfig,
          colorCounter,
          defaultBagWeightKg,
        },
        shardCountsRef.current.pending,
        shardCountsRef.current.archive
      );
      shardCountsRef.current = {
        pending: counts.pendingShardCount,
        archive: counts.archiveShardCount,
      };
      pushToast('success', 'Synced to Cloud', 'All connected PCs now have your latest dispatch data.');
    } catch (err) {
      pushToast(
        'error',
        'Sync Failed',
        err instanceof Error ? err.message : 'Unable to sync to cloud.'
      );
    } finally {
      setSyncBusy(false);
    }
  };

  const handleJoinWorkspaceCode = async (code: string) => {
    if (!firebaseUser) return;
    setSyncBusy(true);
    try {
      const joined = await joinWorkspaceByCode(firebaseUser, code);
      cloudReadyRef.current = false;
      setCloudWorkspace(joined);
      pushToast(
        'success',
        'Joined Team Workspace',
        `Connected to "${joined.name}" (${joined.joinCode}). Live dispatch data is syncing now.`
      );
    } catch (err) {
      pushToast(
        'error',
        'Could Not Join Workspace',
        err instanceof Error ? err.message : 'Check the Join Code and try again.'
      );
    } finally {
      setSyncBusy(false);
    }
  };

  const appendActivityLog = useCallback(
    (type: DispatchActivityEntry['type'], title: string, detail: string) => {
      const entry: DispatchActivityEntry = {
        id: `act_${Date.now()}_${Math.random().toString(36).slice(2, 5)}`,
        timestampIso: new Date().toISOString(),
        type,
        title,
        detail,
      };
      setOpsConfig((prev) => ({
        ...prev,
        activityLog: [entry, ...prev.activityLog].slice(0, 120),
      }));
    },
    []
  );

  const seedDemandMetaFromVehicle = useCallback((demandId: string, vehNo: string) => {
    const cleanVeh = vehNo.trim().toUpperCase();
    if (!demandId || !cleanVeh) return;
    const hit = opsConfigRef.current.vehicleDirectory.find(
      (v) => v.vehicleNo.trim().toUpperCase() === cleanVeh
    );
    if (!hit) return;
    setDemandMeta((prev) => {
      if (prev[demandId]) return prev;
      return {
        ...prev,
        [demandId]: {
          driverName: hit.driverName || '',
          driverMobile: hit.driverMobile || '',
          transporterName: hit.transporterName || '',
          lrChallanNo: '',
          truckCapacityMt: hit.defaultCapacityMt || 0,
          maxBags: hit.maxBags || 0,
          freightAmount: hit.freightMode === 'FIXED' && hit.freightRate > 0 ? hit.freightRate : 0,
        },
      };
    });
  }, []);

  const handleUpdateLogisticsMeta = useCallback(
    (demandId: string, patch: Partial<DemandLogisticsMeta>) => {
      if (!demandId) return;
      const prevMeta = demandMetaRef.current[demandId] || {
        driverName: '',
        driverMobile: '',
        transporterName: '',
        lrChallanNo: '',
        truckCapacityMt: 0,
      };
      const mergedMeta: DemandLogisticsMeta = {
        ...prevMeta,
        ...patch,
      };

      setDemandMeta((prev) => {
        const existing = prev[demandId] || {
          driverName: '',
          driverMobile: '',
          transporterName: '',
          lrChallanNo: '',
          truckCapacityMt: 0,
        };
        return {
          ...prev,
          [demandId]: {
            ...existing,
            ...patch,
          },
        };
      });

      const shouldRememberVehicle =
        patch.driverName !== undefined ||
        patch.driverMobile !== undefined ||
        patch.transporterName !== undefined ||
        patch.truckCapacityMt !== undefined ||
        patch.maxBags !== undefined;

      if (shouldRememberVehicle) {
        const resolvedVeh = (
          archiveRef.current.find(
            (r) => r.demandId.trim().toUpperCase() === demandId.trim().toUpperCase()
          )?.vehicleNo || ''
        )
          .trim()
          .toUpperCase();

        if (
          resolvedVeh &&
          (mergedMeta.driverName.trim() ||
            mergedMeta.driverMobile.trim() ||
            mergedMeta.transporterName.trim() ||
            (Number(mergedMeta.truckCapacityMt) || 0) > 0)
        ) {
          setOpsConfig((prev) => {
            const idx = prev.vehicleDirectory.findIndex(
              (v) => v.vehicleNo.trim().toUpperCase() === resolvedVeh
            );
            const existingEntry = idx >= 0 ? prev.vehicleDirectory[idx] : null;
            const nextEntry = {
              id:
                existingEntry?.id ||
                `veh_${resolvedVeh.replace(/[^A-Z0-9]/g, '')}_${Date.now().toString(36).slice(-4)}`,
              vehicleNo: resolvedVeh,
              transporterName:
                patch.transporterName !== undefined
                  ? patch.transporterName
                  : existingEntry?.transporterName || '',
              driverName:
                patch.driverName !== undefined
                  ? patch.driverName
                  : existingEntry?.driverName || '',
              driverMobile:
                patch.driverMobile !== undefined
                  ? patch.driverMobile
                  : existingEntry?.driverMobile || '',
              defaultCapacityMt:
                patch.truckCapacityMt !== undefined
                  ? Number(patch.truckCapacityMt) || 0
                  : existingEntry?.defaultCapacityMt || 0,
              maxBags:
                patch.maxBags !== undefined
                  ? Number(patch.maxBags) || 0
                  : existingEntry?.maxBags || 0,
              freightRate: existingEntry?.freightRate || 0,
              freightMode: existingEntry?.freightMode || ('FIXED' as const),
            };
            const nextDir = [...prev.vehicleDirectory];
            if (idx >= 0) nextDir[idx] = nextEntry;
            else nextDir.unshift(nextEntry);
            return {
              ...prev,
              vehicleDirectory: nextDir,
            };
          });
        }
      }

      if (patch.dockStage) {
        appendActivityLog(
          'STAGE_UPDATED',
          `Dock Stage → ${patch.dockStage}`,
          `Demand ${demandId} moved to stage ${patch.dockStage}`
        );
      }
    },
    [appendActivityLog]
  );

  // Lightweight single-pass counts for Sidebar badges (prevents eager matrix/tally builds)
  const navCounts = useMemo(() => {
    const routeSet = new Set<string>();
    let positiveOpen = 0;
    for (const r of cleanedData) {
      const rt = r.route.trim();
      if (rt) routeSet.add(rt);
      if ((Number(r.openQuantity) || 0) > 0) positiveOpen += 1;
    }

    const demandIds = new Set<string>();
    const vehicleNos = new Set<string>();
    const materialKeys = new Set<string>();
    let partialCount = 0;
    for (const rec of archive) {
      const did = rec.demandId.trim().toUpperCase();
      if (did) demandIds.add(did);
      const vno = rec.vehicleNo.trim().toUpperCase();
      if (vno) vehicleNos.add(vno);
      const mk = `${rec.materialCode.trim().toUpperCase()}||${rec.productDescription.trim().toUpperCase()}`;
      if (mk !== '||') materialKeys.add(mk);
      if ((Number(rec.originalPendingQty) || 0) > (Number(rec.qty) || 0)) {
        partialCount += 1;
      }
    }

    let sapLineCount = 0;
    if (currentMatrix) {
      for (const row of currentMatrix.rows) {
        for (const prod of currentMatrix.products) {
          if ((Number(row.quantities[prod.key]) || 0) > 0) sapLineCount += 1;
        }
      }
    }

    const activePipelineCount =
      opsConfig.millPipeline.filter(
        (b) => b.status === 'SCHEDULED' || b.status === 'MILLING'
      ).length + opsConfig.productionReceipts.length;

    let activeYardCount = 0;
    demandIds.forEach((did) => {
      const stage = demandMeta[did]?.dockStage || 'PLANNED';
      if (stage !== 'OUT') activeYardCount += 1;
    });

    return {
      routeCount: routeSet.size,
      positiveOpenCount: positiveOpen,
      distinctDemands: demandIds.size,
      vehicleCount: vehicleNos.size,
      materialCount: materialKeys.size,
      partialCount,
      sapLineCount,
      activePipelineCount,
      activeYardCount,
    };
  }, [cleanedData, archive, currentMatrix, opsConfig.millPipeline, opsConfig.productionReceipts, demandMeta]);

  const distinctDemandCount = navCounts.distinctDemands;

  // Derived heavy sheets computed lazily ONLY when their tab is active
  const mergedMatrix = useMemo(
    () => (activeTab === 'all_merged' ? buildAllMergedMatrix(archive) : null),
    [activeTab, archive]
  );
  const individualMatrices = useMemo(
    () =>
      activeTab === 'all_individual' || showBatchChallanModal
        ? buildAllIndividualMatrices(archive)
        : [],
    [activeTab, showBatchChallanModal, archive]
  );
  const sapPunchLines = useMemo(
    () => (activeTab === 'sap_punch' ? buildSapPunchList(currentMatrix) : []),
    [activeTab, currentMatrix]
  );
  const productTallyRows = useMemo(
    () => (activeTab === 'product_tally' ? buildProductTally(archive, defaultBagWeightKg) : []),
    [activeTab, archive, defaultBagWeightKg]
  );
  const dailySummaryRows = useMemo(
    () => (activeTab === 'daily_summary' ? buildDailyVehicleSummary(archive, defaultBagWeightKg) : []),
    [activeTab, archive, defaultBagWeightKg]
  );
  const remainingBalanceRows = useMemo(
    () => (activeTab === 'remaining_balance' ? buildRemainingOpenBalance(cleanedData, archive) : []),
    [activeTab, cleanedData, archive]
  );
  const isDemoData = useMemo(
    () => cleanedData.length > 0 && cleanedData.every((r) => r.id.startsWith('smp_')),
    [cleanedData]
  );

  // REMOVE DEMO DATA / CLEAR WORKSPACE (persists empty [] so demo data does not return on reload)
  const handleRemoveDemoOrResetData = () => {
    const hasArchive = archive.length > 0;
    setConfirmPrompt({
      title: isDemoData ? 'Remove Demo Data' : 'Clear Workspace Data',
      message: hasArchive
        ? `Pending Orders (${cleanedData.length} rows) aur Demand Archive (${distinctDemandCount} demands) dono clear ho jayenge taaki aap fresh real file import kar sakein.\n\n(Note: Pehle Backup Archive mein snapshot save kar sakte hain.) Continue?`
        : `Saara ${isDemoData ? 'demo sample' : 'pending orders'} data (${cleanedData.length} rows) remove ho jayega aur workspace bilkul clean ho jayega. Refresh karne par bhi demo data wapas nahi aayega. Continue?`,
      confirmLabel: isDemoData ? 'Remove Demo Data' : 'Clear All Data',
      tone: 'danger',
      onConfirm: () => {
        setConfirmPrompt(null);
        setCleanedData([]);
        setArchive([]);
        setDemandMeta({});
        setCurrentMatrix(null);
        setUndoStack([]);
        setHasUnsavedEdits(false);
        setVehicleNo('');
        setRawParties('');
        setRouteFilter('');
        setPlanMode('ALL');
        setQuickPosCode('');
        setLastUnmatchedTokens([]);
        pushToast(
          'success',
          isDemoData ? 'Demo Data Removed' : 'Workspace Cleared',
          'All sample/test data removed. Now click "Import Pending File" to load your real SAP orders.'
        );
      },
    });
  };

  const handleClearCleanedData = () => {
    if (cleanedData.length === 0) return;
    setConfirmPrompt({
      title: isDemoData ? 'Remove Demo Pending Orders' : 'Clear Pending Orders',
      message: `Pending Orders (Cleaned_Data) se saari ${cleanedData.length} rows hata di jayengi.${
        archive.length > 0 ? '\nAapka Demand Archive safe rahega.' : ''
      } Continue?`,
      confirmLabel: isDemoData ? 'Remove Demo Data' : 'Clear Pending Orders',
      tone: 'danger',
      onConfirm: () => {
        setConfirmPrompt(null);
        setCleanedData([]);
        pushToast(
          'success',
          isDemoData ? 'Demo Orders Removed' : 'Pending Orders Cleared',
          'Pending Orders is now empty. Import your real SAP pending file whenever ready.'
        );
      },
    });
  };

  // HARD RESET EVERYTHING (ALL DATA + COLOUR CODE CLR-001 + FG STOCK + BACKUPS + CLOUD)
  const handleHardResetEverything = () => {
    const cloudHint =
      firebaseUser && cloudWorkspace
        ? `\n• Connected Cloud Workspace (${cloudWorkspace.joinCode}) bhi poori tarah reset hoga.`
        : '';
    setConfirmPrompt({
      title: 'Hard Reset Everything (All Data + Colour Code)',
      message:
        `Ye option sab kuch bilkul zero / fresh start kar dega:\n` +
        `• Pending Orders (${cleanedData.length} rows)\n` +
        `• Demand Archive (${distinctDemandCount} demands)\n` +
        `• Unique Colour Code Counter (${colorCounter} -> reset to 0, agla demand CLR-001 hoga)\n` +
        `• Current FG Stock Master (${fgStock.length} SKUs) & Deduction Mode\n` +
        `• Archive Backups (${backups.length} snapshots), Driver/Gate Pass Meta & Bag Weight (50 kg)` +
        cloudHint +
        `\n\nKya aap sach mein sab kuch Hard Reset karna chahte hain?`,
      confirmLabel: 'Yes, Hard Reset Everything',
      tone: 'danger',
      onConfirm: () => {
        setConfirmPrompt(null);
        const emptyOps = createEmptyWorkspaceOpsConfig();
        const emptyDigest = computeSyncDigest([], [], 0, 50, {}, [], emptyOps);
        lastCloudDigestRef.current = emptyDigest;
        isApplyingRemoteRef.current = true;

        try {
          localStorage.setItem(STORAGE_KEYS.cleaned, JSON.stringify([]));
          localStorage.setItem(STORAGE_KEYS.archive, JSON.stringify([]));
          localStorage.setItem(STORAGE_KEYS.colorCounter, JSON.stringify(0));
          localStorage.setItem(STORAGE_KEYS.backups, JSON.stringify([]));
          localStorage.setItem(STORAGE_KEYS.autoSave, JSON.stringify(true));
          localStorage.setItem(STORAGE_KEYS.demandMeta, JSON.stringify({}));
          localStorage.setItem(STORAGE_KEYS.bagWeightKg, JSON.stringify(50));
          localStorage.setItem(STORAGE_KEYS.fgStock, JSON.stringify([]));
          localStorage.setItem(STORAGE_KEYS.fgDeductionMode, JSON.stringify('UNPUNCHED'));
          localStorage.setItem(STORAGE_KEYS.opsConfig, JSON.stringify(emptyOps));
          localStorage.removeItem(STORAGE_KEYS.pendingBaseline);
          localStorage.removeItem(STORAGE_KEYS.pendingDiff);
        } catch {
          // Storage quota ignored
        }

        setCleanedData([]);
        setArchive([]);
        setColorCounter(0);
        setBackups([]);
        setDemandMeta({});
        setDefaultBagWeightKg(50);
        setFgStock([]);
        setFgDeductionMode('UNPUNCHED');
        setOpsConfig(emptyOps);
        setPendingDiff(null);
        setAutoSaveEnabled(true);
        setSelectedPlannerRoute('ALL');
        setCurrentMatrix(null);
        setUndoStack([]);
        setHasUnsavedEdits(false);
        setVehicleNo('');
        setRawParties('');
        setRouteFilter('');
        setPlanMode('ALL');
        setQuickPosCode('');
        setLastUnmatchedTokens([]);
        setShowBackupModal(false);
        setShowPreviewModal(false);
        setShowManualExcelModal(false);
        setShowReverseLoadingModal(false);
        setShowA5ChallanModal(false);
        setShowDowngradeModal(false);
        setShowBorrowModal(false);
        setShowBulkObdModal(false);
        setShowWhatsAppParserModal(false);
        setShowSapBillingModal(false);
        setShowEodWizard(false);
        setShowPendingDiffModal(false);
        setManualModalState(null);
        setActiveTab('quick_input');

        const activeCloudUser = firebaseUser;
        const activeWorkspaceId = cloudWorkspace?.workspaceId;
        const prevPendingCount = shardCountsRef.current.pending;
        const prevArchiveCount = shardCountsRef.current.archive;
        shardCountsRef.current = { pending: 0, archive: 0 };

        setTimeout(() => {
          isApplyingRemoteRef.current = false;
        }, 500);

        if (activeCloudUser && activeWorkspaceId) {
          void hardResetCloudWorkspace(
            activeCloudUser,
            activeWorkspaceId,
            prevPendingCount,
            prevArchiveCount
          )
            .then(() => {
              pushToast(
                'success',
                'Hard Reset Complete (Local + Cloud)',
                'Sabhi orders, archive, FG stock, backups aur Colour Code (CLR-001) reset ho chuke hain.'
              );
            })
            .catch((err) => {
              pushToast(
                'error',
                'Cloud Hard Reset Warning',
                err instanceof Error ? err.message : 'Local reset complete, cloud wipe retry needed.'
              );
            });
        } else {
          pushToast(
            'success',
            'Hard Reset Complete',
            'Sabhi data, FG stock, backups aur Colour Code (ab CLR-001 se start hoga) poori tarah reset ho gaya hai.'
          );
        }
      },
    });
  };

  // 1. GENERATE DEMAND IN EXACT TYPED SEQUENCE
  const handleGenerateDemand = () => {
    const cleanVeh = vehicleNo.trim().toUpperCase();
    const effectiveInput = rawParties.trim() || quickPosCode.trim();
    if (!cleanVeh || !effectiveInput) {
      pushToast(
        'warning',
        'Missing Input',
        'Please enter Gaadi Number and Parties (Agency No, DR Code, Sales Order, or POS Code).'
      );
      return;
    }

    if (cleanedData.length === 0) {
      const tokens = tokenizeInSequence(effectiveInput);
      setLastUnmatchedTokens(tokens);
      pushToast(
        'warning',
        'No Pending Orders',
        'Pending Orders (Cleaned Data) is empty. Import a pending order file or use "Manual / Missing Order Entry".'
      );
      return;
    }

    const result = generateDemandInTypedSequence({
      vehicleNo: cleanVeh,
      rawParties,
      routeFilter,
      cleanedData,
      archive,
      colorCounter,
      planMode,
      posCodeInput: quickPosCode,
    });

    if (!result) {
      const tokens = tokenizeInSequence(effectiveInput);
      const unmatched = tokens.filter((tok) => {
        const kRaw = tok.trim().toUpperCase();
        const kClean = kRaw.replace(/[\s-]+/g, '');
        const kDigits = extractDigits(kRaw);
        return !cleanedData.some(
          (row) =>
            (Number(row.openQuantity) || 0) > 0 &&
            routeMatches(row.route, routeFilter) &&
            matchesPartyToken(
              row.drCode,
              row.agency,
              row.salesOrder,
              row.partyName,
              kRaw,
              kClean,
              kDigits,
              row.posCode || '',
              row.altDrCode || ''
            )
        );
      });
      setLastUnmatchedTokens(unmatched.length > 0 ? unmatched : tokens);
      pushToast(
        'info',
        unmatched.length > 0 ? 'Order Not Found in Pending List' : 'No Pending Qty Left',
        unmatched.length > 0
          ? `${unmatched.join(', ')} not found in Pending Orders — agar nayi file mein Column AA (DR/POS) hai to dobara Import karein ya "Manual / Missing Order Entry" se add karein.`
          : `No unplanned pending quantity remains for vehicle ${cleanVeh}${
              routeFilter ? ` on Route ${routeFilter}` : ''
            }. Matching orders may already be planned in Archive.`
      );
      return;
    }

    setLastUnmatchedTokens(result.unmatchedTokens);
    setArchive((prev) => [...prev, ...result.archiveRecords]);
    setColorCounter(result.nextColorCounter);
    seedDemandMetaFromVehicle(result.matrix.demandId, result.matrix.vehicleNo);
    setCurrentMatrix(result.matrix);
    setUndoStack([]);
    setHasUnsavedEdits(false);
    setActiveTab('demand_view');
    appendActivityLog(
      'DEMAND_CREATED',
      `Created ${result.matrix.vehicleNo} (${result.matrix.colorCode})`,
      `${result.matrix.demandId} · ${result.matrix.rows.length} stops · Route ${result.matrix.route || 'ALL'}`
    );

    const extraNotes = [
      result.multiSoRowCount > 0 ? `${result.multiSoRowCount} multi-SO alert row(s)` : null,
      result.overQtyCount > 0 ? `${result.overQtyCount} over-open-qty cell(s)` : null,
      result.unmatchedTokens.length > 0
        ? `Not found (use Manual Entry): ${result.unmatchedTokens.join(', ')}`
        : null,
    ]
      .filter(Boolean)
      .join(' · ');

    pushToast(
      'success',
      `Demand Ready (${result.matrix.colorCode})`,
      `Saved ${result.matrix.demandId} for ${cleanVeh}. Merged & Individual sheets synced.${
        extraNotes ? ` ${extraNotes}.` : ''
      }`
    );
  };

  // 19. SUBMIT MANUAL / MISSING ORDER / POS / OPEN MARKET DEMAND
  const handleSubmitManualDemand = (
    payload: ManualDemandEntryPayload,
    targetMode: 'create' | 'append'
  ): boolean => {
    if (targetMode === 'append' && currentMatrix && !currentMatrix.isMultiDemand) {
      if (checkLockedDemandGuard(currentMatrix.demandId)) return false;
      const appended = appendManualLinesToMatrix({
        matrix: currentMatrix,
        payload,
        cleanedData,
        archive,
      });
      if (!appended) {
        pushToast('warning', 'Invalid Manual Line', 'Please enter a Product Code and Qty > 0.');
        return false;
      }
      pushUndoSnapshot(currentMatrix);
      setCurrentMatrix(appended.updatedMatrix);
      setHasUnsavedEdits(true);
      setLastUnmatchedTokens((prev) =>
        prev.filter((tok) => {
          const tUp = tok.toUpperCase();
          return (
            tUp !== payload.drCode.toUpperCase() &&
            tUp !== payload.agNo.toUpperCase() &&
            tUp !== payload.posCode.toUpperCase()
          );
        })
      );
      setActiveTab('demand_view');
      pushToast(
        'success',
        `Manual Line Added to ${currentMatrix.vehicleNo}`,
        `Added ${appended.addedQty} qty (${appended.addedProducts} item(s)) to ${currentMatrix.demandId}.`
      );
      return true;
    }

    const created = createManualDemand({
      payload,
      cleanedData,
      archive,
      colorCounter,
    });
    if (!created) {
      pushToast(
        'warning',
        'Invalid Manual Demand',
        'Please enter Vehicle No, Product Code, and Quantity greater than 0.'
      );
      return false;
    }

    setArchive((prev) => [...prev, ...created.archiveRecords]);
    setColorCounter(created.nextColorCounter);
    seedDemandMetaFromVehicle(created.matrix.demandId, created.matrix.vehicleNo);
    setCurrentMatrix(created.matrix);
    setUndoStack([]);
    setHasUnsavedEdits(false);
    setLastUnmatchedTokens((prev) =>
      prev.filter((tok) => {
        const tUp = tok.toUpperCase();
        return (
          tUp !== payload.drCode.toUpperCase() &&
          tUp !== payload.agNo.toUpperCase() &&
          tUp !== payload.posCode.toUpperCase()
        );
      })
    );
    setActiveTab('demand_view');
    pushToast(
      'success',
      `Manual Demand Ready (${created.matrix.colorCode})`,
      `Created ${created.matrix.demandId} for ${created.matrix.vehicleNo}. All sheets synced.`
    );
    return true;
  };

  // 21. SUBMIT UPLOADED MANUAL DEMAND EXCEL (supports no DR / no Party & FG500014 auto-map)
  const handleSubmitManualExcelPlan = (payload: ManualExcelPlanSubmitPayload): boolean => {
    if (payload.target === 'add_pending') {
      const pendingRows = convertManualExcelToPendingRows({
        route: payload.route,
        channel: payload.channel,
        posCode: payload.posCode,
        productColumns: payload.productColumns,
        rows: payload.rows,
      });
      if (pendingRows.length === 0) {
        pushToast(
          'warning',
          'No Valid Rows',
          'Selected rows mein koi positive quantity nahi mili.'
        );
        return false;
      }
      setCleanedData((prev) => {
        const prevIsDemo = prev.length > 0 && prev.every((r) => r.id.startsWith('smp_'));
        return prevIsDemo ? pendingRows : [...prev, ...pendingRows];
      });
      if (payload.route.trim()) {
        setSelectedPlannerRoute(payload.route.trim());
      }
      setActiveTab('route_planner');
      const totalQty = pendingRows.reduce((s, r) => s + r.openQuantity, 0);
      pushToast(
        'success',
        'Manual Excel Loaded for Route Planning',
        `Added ${pendingRows.length} order lines (${totalQty} qty) from "${payload.fileName}" into Pending Orders & Route Plan.`
      );
      return true;
    }

    if (payload.target === 'append_demand' && currentMatrix && !currentMatrix.isMultiDemand) {
      if (checkLockedDemandGuard(currentMatrix.demandId)) return false;
      const appended = appendManualExcelToMatrix({
        matrix: currentMatrix,
        route: payload.route,
        channel: payload.channel,
        posCode: payload.posCode,
        productColumns: payload.productColumns,
        rows: payload.rows,
        cleanedData,
        archive,
      });
      if (!appended) {
        pushToast(
          'warning',
          'Nothing Appended',
          'Selected rows mein positive quantity aur valid product column check karein.'
        );
        return false;
      }
      pushUndoSnapshot(currentMatrix);
      setCurrentMatrix(appended.updatedMatrix);
      setHasUnsavedEdits(true);
      setActiveTab('demand_view');
      pushToast(
        'success',
        `Manual Excel Added to ${currentMatrix.vehicleNo}`,
        `Added ${appended.addedRows} row(s) (${appended.addedQty} qty) into ${currentMatrix.demandId}.`
      );
      return true;
    }

    const created = createDemandFromManualExcel({
      vehicleNo: payload.vehicleNo,
      route: payload.route,
      channel: payload.channel,
      posCode: payload.posCode,
      productColumns: payload.productColumns,
      rows: payload.rows,
      cleanedData,
      archive,
      colorCounter,
    });
    if (!created) {
      pushToast(
        'warning',
        'Invalid Manual Excel Plan',
        'Gaadi Number aur kam se kam 1 positive quantity row zaroori hai.'
      );
      return false;
    }

    setArchive((prev) => [...prev, ...created.archiveRecords]);
    setColorCounter(created.nextColorCounter);
    seedDemandMetaFromVehicle(created.matrix.demandId, created.matrix.vehicleNo);
    setCurrentMatrix(created.matrix);
    setUndoStack([]);
    setHasUnsavedEdits(false);
    setActiveTab('demand_view');
    const fg500014Qty = created.archiveRecords
      .filter((r) => r.materialCode.trim().toUpperCase() === 'FG500014')
      .reduce((s, r) => s + r.qty, 0);
    pushToast(
      'success',
      `Manual Excel Planned (${created.matrix.colorCode})`,
      `Created ${created.matrix.demandId} for ${created.matrix.vehicleNo} (${created.matrix.rows.length} rows${
        fg500014Qty > 0 ? ` · FG500014: ${fg500014Qty}` : ''
      }). All sheets synced.`
    );
    return true;
  };

  // Inline quantity editing, row sequence reordering, row/col deletion, undo, rename & append
  const pushUndoSnapshot = (snapshot: DemandMatrixData) => {
    setUndoStack((prev) => [...prev.slice(-19), snapshot]);
  };

  const handleUndoMatrixEdit = () => {
    if (undoStack.length === 0) return;
    const previous = undoStack[undoStack.length - 1];
    setUndoStack((prev) => prev.slice(0, -1));
    setCurrentMatrix(previous);
    setHasUnsavedEdits(true);
    pushToast(
      'info',
      'Last Edit Undone',
      autoSaveEnabled
        ? 'Restored previous state and auto-syncing all sheets.'
        : 'Restored previous state in Demand View.'
    );
  };

  const handleMatrixQuantityChange = (rowIndex: number, prodKey: string, newQty: number) => {
    if (currentMatrix && !currentMatrix.isMultiDemand) {
      if (checkLockedDemandGuard(currentMatrix.demandId)) return;
      const now = Date.now();
      const cellKey = `${currentMatrix.demandId}::${rowIndex}::${prodKey}`;
      const last = lastQtyUndoRef.current;
      if (!last || last.key !== cellKey || now - last.at > 650) {
        pushUndoSnapshot(currentMatrix);
      }
      lastQtyUndoRef.current = { key: cellKey, at: now };
    }
    setCurrentMatrix((prev) => {
      if (!prev || prev.isMultiDemand) return prev;
      const nextRows = prev.rows.map((r, idx) =>
        idx === rowIndex
          ? {
              ...r,
              quantities: {
                ...r.quantities,
                [prodKey]: newQty,
              },
            }
          : r
      );
      return { ...prev, rows: nextRows };
    });
    setHasUnsavedEdits(true);
  };

  const handleMatrixSalesOrderChange = (rowIndex: number, newSo: string) => {
    const cleanSo = newSo.trim().toUpperCase();
    if (!cleanSo || !currentMatrix || currentMatrix.isMultiDemand) return;
    if (checkLockedDemandGuard(currentMatrix.demandId)) return;
    pushUndoSnapshot(currentMatrix);
    setCurrentMatrix((prev) => {
      if (!prev || prev.isMultiDemand) return prev;
      const nextRows = prev.rows.map((r, idx) =>
        idx === rowIndex ? { ...r, salesOrder: cleanSo } : r
      );
      const { rows: annotated } = annotateMultiSalesOrders(nextRows);
      return { ...prev, rows: annotated };
    });
    setHasUnsavedEdits(true);
    pushToast(
      'success',
      'Sales Order Updated',
      autoSaveEnabled
        ? `Sales Order updated to ${cleanSo} — auto-saving under same ${currentMatrix.colorCode} (${currentMatrix.demandId}).`
        : `Sales Order updated to ${cleanSo}. Click Save Edited Demand to persist.`
    );
  };

  const handleMoveMatrixRow = (rowIndex: number, direction: -1 | 1) => {
    if (currentMatrix && !currentMatrix.isMultiDemand) {
      if (checkLockedDemandGuard(currentMatrix.demandId)) return;
      const targetIndex = rowIndex + direction;
      if (targetIndex >= 0 && targetIndex < currentMatrix.rows.length) {
        pushUndoSnapshot(currentMatrix);
      }
    }
    setCurrentMatrix((prev) => {
      if (!prev || prev.isMultiDemand) return prev;
      const targetIndex = rowIndex + direction;
      if (targetIndex < 0 || targetIndex >= prev.rows.length) return prev;
      const nextRows = [...prev.rows];
      const [moved] = nextRows.splice(rowIndex, 1);
      nextRows.splice(targetIndex, 0, moved);
      return { ...prev, rows: nextRows };
    });
    setHasUnsavedEdits(true);
  };

  const handleDeleteMatrixRow = (rowIndex: number) => {
    if (currentMatrix && !currentMatrix.isMultiDemand) {
      if (checkLockedDemandGuard(currentMatrix.demandId)) return;
      pushUndoSnapshot(currentMatrix);
    }
    setCurrentMatrix((prev) => {
      if (!prev || prev.isMultiDemand) return prev;
      const remaining = prev.rows.filter((_, idx) => idx !== rowIndex);
      const { rows: annotated } = annotateMultiSalesOrders(remaining);
      return { ...prev, rows: annotated };
    });
    setHasUnsavedEdits(true);
    pushToast(
      'info',
      'Row Deleted',
      autoSaveEnabled
        ? 'Row removed — auto-saving to Archive & syncing all sheets. Use Undo if needed.'
        : 'Row removed from Demand View. Click "2. Save Edited Demand" to update Archive & sync all sheets.'
    );
  };

  const handleDeleteMatrixColumn = (prodKey: string) => {
    if (currentMatrix && !currentMatrix.isMultiDemand) {
      if (checkLockedDemandGuard(currentMatrix.demandId)) return;
      pushUndoSnapshot(currentMatrix);
    }
    setCurrentMatrix((prev) => {
      if (!prev || prev.isMultiDemand) return prev;
      const nextProducts = prev.products.filter((p) => p.key !== prodKey);
      const nextRows = prev.rows.map((r) => {
        const nextQty = { ...r.quantities };
        delete nextQty[prodKey];
        return { ...r, quantities: nextQty };
      });
      return { ...prev, products: nextProducts, rows: nextRows };
    });
    setHasUnsavedEdits(true);
    pushToast(
      'info',
      'Product Column Deleted',
      autoSaveEnabled
        ? 'Column removed — auto-saving to Archive & syncing all sheets. Use Undo if needed.'
        : 'Column removed from Demand View. Click "2. Save Edited Demand" to update Archive & sync all sheets.'
    );
  };

  const handleRenameVehicleNo = (newVehNo: string) => {
    const cleanVeh = newVehNo.trim().toUpperCase();
    if (!cleanVeh || !currentMatrix || currentMatrix.isMultiDemand) return;
    if (checkLockedDemandGuard(currentMatrix.demandId)) return;
    pushUndoSnapshot(currentMatrix);
    setCurrentMatrix((prev) => {
      if (!prev || prev.isMultiDemand) return prev;
      return {
        ...prev,
        vehicleNo: cleanVeh,
        rows: prev.rows.map((r) => ({ ...r, vehicleNo: cleanVeh })),
      };
    });
    setHasUnsavedEdits(true);
    pushToast(
      'success',
      'Vehicle Number Updated',
      `Gaadi No changed to ${cleanVeh} across Demand View, Archive, Row-Wise & Daily Summary.`
    );
  };

  const handleAppendPartiesToCurrentMatrix = (rawTokens: string): boolean => {
    if (!currentMatrix || currentMatrix.isMultiDemand) return false;
    if (checkLockedDemandGuard(currentMatrix.demandId)) return false;
    const res = appendPartiesToMatrix({
      matrix: currentMatrix,
      rawParties: rawTokens,
      cleanedData,
      archive,
    });
    if (!res) {
      pushToast(
        'info',
        'No Pending Balance Added',
        'No remaining unplanned quantity found for the entered AG / DR / Sales Order.'
      );
      return false;
    }
    pushUndoSnapshot(currentMatrix);
    setCurrentMatrix(res.updatedMatrix);
    setHasUnsavedEdits(true);
    pushToast(
      'success',
      'Parties Added to Truck',
      `Appended ${res.addedQty} qty (${res.addedRowCount} new row${
        res.addedRowCount === 1 ? '' : 's'
      }) into ${currentMatrix.vehicleNo}.${
        res.unmatchedTokens.length > 0 ? ` Unmatched: ${res.unmatchedTokens.join(', ')}.` : ''
      }`
    );
    return true;
  };

  // 17. SPLIT SELECTED ROWS FROM CURRENT TRUCK TO A NEW TRUCK (UNIQUE COLOUR)
  const handleSplitRowsToNewTruck = (rowIndices: number[], newVehicleNo: string): boolean => {
    const cleanVeh = newVehicleNo.trim().toUpperCase();
    if (!cleanVeh || !currentMatrix || currentMatrix.isMultiDemand) return false;
    if (checkLockedDemandGuard(currentMatrix.demandId)) return false;

    const indexSet = new Set(rowIndices);
    if (indexSet.size === 0) return false;
    if (indexSet.size >= currentMatrix.rows.length) {
      pushToast(
        'warning',
        'Cannot Move Every Row',
        'All rows are selected. Use "Change Gaadi No" to rename the entire truck instead of splitting.'
      );
      return false;
    }

    const movedRows = currentMatrix.rows.filter((_, idx) => indexSet.has(idx));
    const stayRows = currentMatrix.rows.filter((_, idx) => !indexSet.has(idx));

    const targetIdUp = currentMatrix.demandId.trim().toUpperCase();
    const existingForId = archive.filter((r) => r.demandId.trim().toUpperCase() === targetIdUp);
    const prevStatus = existingForId.find((r) => r.status)?.status || 'Planned';
    const prevObdNo = existingForId.find((r) => r.sapObdNo)?.sapObdNo || '';
    const preservedColor =
      existingForId.find((r) => r.colorCode)?.colorCode || currentMatrix.colorCode;
    const prevDeducted = existingForId.some(isArchiveDeducted);

    const now = new Date();
    const newDemandId = buildUniqueDemandId(archive, cleanVeh, now);
    const usedColors = new Set<string>(
      archive.map((r) => (r.colorCode || '').trim().toUpperCase()).filter(Boolean)
    );
    usedColors.add(preservedColor.toUpperCase());
    const { code: newColorCode, nextCounter } = nextUnusedColorCode(usedColors, colorCounter);

    const existingMetaByKey = new Map<string, ArchiveRecord>();
    const existingMetaByDrMat = new Map<string, ArchiveRecord>();
    for (const rec of existingForId) {
      const k = buildOrderPlanKey(
        rec.drCode,
        rec.salesOrder,
        rec.materialCode,
        rec.agNo,
        rec.posCode || '',
        rec.partyName
      );
      if (k && !existingMetaByKey.has(k)) existingMetaByKey.set(k, rec);
      const drMatKey = `${(rec.drCode || '').trim().toUpperCase()}||${(rec.materialCode || '').trim().toUpperCase()}`;
      if (!existingMetaByDrMat.has(drMatKey)) existingMetaByDrMat.set(drMatKey, rec);
    }

    const stayArchiveLines: ArchiveRecord[] = [];
    let sIdx = 0;
    for (const row of stayRows) {
      for (const prod of currentMatrix.products) {
        const q = Number(row.quantities[prod.key]) || 0;
        if (q > 0) {
          sIdx += 1;
          const k = buildOrderPlanKey(
            row.drCode,
            row.salesOrder,
            prod.materialCode,
            row.agNo,
            row.posCode || '',
            row.partyName
          );
          const drMatKey = `${(row.drCode || '').trim().toUpperCase()}||${prod.materialCode.trim().toUpperCase()}`;
          const prevRec =
            (k ? existingMetaByKey.get(k) : undefined) || existingMetaByDrMat.get(drMatKey);
          const origQty = Math.max(
            Number(row.originalQuantities?.[prod.key]) || 0,
            Number(prevRec?.originalPendingQty) || 0
          );
          stayArchiveLines.push({
            id: `${currentMatrix.demandId}_sp_${sIdx}_${Math.random().toString(36).slice(2, 6)}`,
            demandId: currentMatrix.demandId,
            dateTime: currentMatrix.dateTime,
            vehicleNo: currentMatrix.vehicleNo,
            route: row.route,
            agNo: row.agNo,
            drCode: row.drCode,
            salesOrder: row.salesOrder,
            partyName: row.partyName,
            materialCode: prod.materialCode,
            productDescription: prod.productDescription,
            qty: q,
            status: prevStatus,
            sapObdNo: prevObdNo,
            colorCode: preservedColor,
            deducted: prevDeducted,
            channel: row.channel || currentMatrix.planChannel,
            posCode: row.posCode || currentMatrix.posCode,
            isManual: row.isManual,
            orderDate: row.orderDate || prevRec?.orderDate,
            distributionChannel: row.distributionChannel || prevRec?.distributionChannel,
            originalPendingQty: origQty > q ? origQty : undefined,
            shortageReason: origQty > q ? prevRec?.shortageReason || 'Partial Allocation' : undefined,
          });
        }
      }
    }

    const movedArchiveLines: ArchiveRecord[] = [];
    let mIdx = 0;
    let movedTotalQty = 0;
    for (const row of movedRows) {
      for (const prod of currentMatrix.products) {
        const q = Number(row.quantities[prod.key]) || 0;
        if (q > 0) {
          mIdx += 1;
          movedTotalQty += q;
          const k = buildOrderPlanKey(
            row.drCode,
            row.salesOrder,
            prod.materialCode,
            row.agNo,
            row.posCode || '',
            row.partyName
          );
          const drMatKey = `${(row.drCode || '').trim().toUpperCase()}||${prod.materialCode.trim().toUpperCase()}`;
          const prevRec =
            (k ? existingMetaByKey.get(k) : undefined) || existingMetaByDrMat.get(drMatKey);
          const origQty = Math.max(
            Number(row.originalQuantities?.[prod.key]) || 0,
            Number(prevRec?.originalPendingQty) || 0
          );
          movedArchiveLines.push({
            id: `${newDemandId}_mv_${mIdx}_${Math.random().toString(36).slice(2, 6)}`,
            demandId: newDemandId,
            dateTime: now.toISOString(),
            vehicleNo: cleanVeh,
            route: row.route,
            agNo: row.agNo,
            drCode: row.drCode,
            salesOrder: row.salesOrder,
            partyName: row.partyName,
            materialCode: prod.materialCode,
            productDescription: prod.productDescription,
            qty: q,
            status: prevDeducted ? 'DEDUCTED' : 'Planned',
            sapObdNo: '',
            colorCode: newColorCode,
            deducted: prevDeducted,
            channel: row.channel || currentMatrix.planChannel,
            posCode: row.posCode || currentMatrix.posCode,
            isManual: row.isManual,
            orderDate: row.orderDate || prevRec?.orderDate,
            distributionChannel: row.distributionChannel || prevRec?.distributionChannel,
            originalPendingQty: origQty > q ? origQty : undefined,
            shortageReason: origQty > q ? prevRec?.shortageReason || 'Partial Allocation' : undefined,
          });
        }
      }
    }

    if (movedArchiveLines.length === 0 || stayArchiveLines.length === 0) {
      pushToast(
        'warning',
        'Split Needs Positive Quantities',
        'Both the remaining truck and the new split truck must have at least 1 positive quantity.'
      );
      return false;
    }

    setArchive((prev) => {
      const firstIdx = prev.findIndex((r) => r.demandId.trim().toUpperCase() === targetIdUp);
      const withoutTarget = prev.filter((r) => r.demandId.trim().toUpperCase() !== targetIdUp);
      const updatedExisting =
        firstIdx === -1
          ? [...withoutTarget, ...stayArchiveLines]
          : (() => {
              const beforeCount = prev
                .slice(0, firstIdx)
                .filter((r) => r.demandId.trim().toUpperCase() !== targetIdUp).length;
              return [
                ...withoutTarget.slice(0, beforeCount),
                ...stayArchiveLines,
                ...withoutTarget.slice(beforeCount),
              ];
            })();
      return [...updatedExisting, ...movedArchiveLines];
    });
    setColorCounter(nextCounter);

    const activeStayProducts = currentMatrix.products.filter((prod) =>
      stayRows.some((r) => (Number(r.quantities[prod.key]) || 0) > 0)
    );
    const { rows: annotatedStay } = annotateMultiSalesOrders(stayRows);
    setCurrentMatrix({
      ...currentMatrix,
      products: activeStayProducts.length > 0 ? activeStayProducts : currentMatrix.products,
      rows: annotatedStay,
    });
    setUndoStack([]);
    setHasUnsavedEdits(false);

    pushToast(
      'success',
      `Split to ${cleanVeh} (${newColorCode})`,
      `Moved ${movedRows.length} row(s) (Qty ${movedTotalQty}) into new demand ${newDemandId}. All 10 sheets synced.`
    );
    return true;
  };

  const handleExportRowWiseSafe = async (lines: RowWiseDemandLine[], label: string) => {
    try {
      await exportRowWiseExcel(lines, label);
      pushToast(
        'success',
        'Row-Wise Sheet Exported',
        `Downloaded colour-formatted Demand_Row_Wise (${lines.length} lines) with live =SUM() formula.`
      );
    } catch (err) {
      pushToast(
        'error',
        'Export Failed',
        err instanceof Error ? err.message : 'Unable to export Row-Wise sheet.'
      );
    }
  };

  const handleExportWorkbookSafe = async () => {
    try {
      await exportFullWorkbookExcel({
        cleanedData,
        archive,
        currentMatrix,
        quickInput: { vehicleNo, rawParties, routeFilter },
        demandMeta,
        defaultBagWeightKg,
        fgStock: effectiveFgStock,
        fgDeductionMode,
        fgBaselineAt: opsConfig.fgBaselineAt,
      });
      pushToast(
        'success',
        'Colour Workbook Exported',
        'Downloaded full workbook .xlsx with Route Summary, FG Stock Master, Product Tally, live =SUM() formulas, and sheet tab colours.'
      );
    } catch (err) {
      pushToast(
        'error',
        'Export Failed',
        err instanceof Error ? err.message : 'Unable to generate Excel workbook.'
      );
    }
  };

  const handleImportFgStockFile = async (file: File) => {
    try {
      const { items, fileName } = await parseFgStockFile(file);
      const snapshotIso = items[0]?.updatedAt || new Date().toISOString();
      const openingTotalBags = items.reduce((s, it) => s + (Number(it.stockQty) || 0), 0);
      setFgStock(items);
      setOpsConfig((prev) => ({
        ...prev,
        fgBaselineAt: snapshotIso,
        openingFgSnapshotBags: openingTotalBags,
        openingFgSnapshotAt: snapshotIso,
      }));
      const receiptsCount = opsConfig.productionReceipts.length;
      if (receiptsCount > 0) {
        setConfirmPrompt({
          title: 'Fresh Morning Opening FG Imported',
          message: `Imported ${items.length} SKUs into Opening FG Stock from "${fileName}".\n\nAbhi ${receiptsCount} Daytime Mill Production receipt(s) recorded hain. Kya aap purane daytime mill receipts ko clear karke bilkul fresh morning stock start karna chahte hain?`,
          confirmLabel: 'Yes, Clear Old Mill Receipts',
          cancelLabel: 'No, Keep Daytime Receipts',
          tone: 'primary',
          onConfirm: () => {
            setConfirmPrompt(null);
            setOpsConfig((prev) => ({
              ...prev,
              productionReceipts: [],
              fgBaselineAt: snapshotIso,
              openingFgSnapshotBags: openingTotalBags,
              openingFgSnapshotAt: snapshotIso,
            }));
            appendActivityLog(
              'PRODUCTION_ADDED',
              'Morning Opening FG Reset',
              `Loaded ${items.length} SKUs from ${fileName} & cleared old daytime mill receipts`
            );
            pushToast(
              'success',
              'Fresh FG Stock Ready',
              `Imported ${items.length} SKUs from ${fileName} (daytime mill receipts cleared; earlier pre-upload demands will not double-deduct).`
            );
          },
          onCancel: () => {
            appendActivityLog(
              'PRODUCTION_ADDED',
              'Opening FG Updated (Mill Kept)',
              `Loaded ${items.length} SKUs from ${fileName}; kept ${receiptsCount} daytime receipt(s)`
            );
            pushToast(
              'success',
              'Fresh FG Updated + Mill Kept',
              `Loaded ${items.length} SKUs from ${fileName}; kept daytime mill production & cleared pre-upload demand double-deduction.`
            );
          },
        });
      } else {
        appendActivityLog(
          'PRODUCTION_ADDED',
          'Morning Opening FG Imported',
          `Loaded ${items.length} SKUs from ${fileName}`
        );
        pushToast(
          'success',
          'Fresh FG Stock Loaded',
          `Imported ${items.length} SKUs from ${fileName}. Earlier bills/demands before this upload will not double-deduct.`
        );
      }
    } catch (err) {
      pushToast(
        'error',
        'FG Stock Import Failed',
        err instanceof Error ? err.message : 'Unable to parse FG Stock file.'
      );
    }
  };

  const handleUpdateFgStockFromPlanner = useCallback((nextStock: FgStockItem[]) => {
    const prevStock = fgStockRef.current;
    setFgStock(nextStock);
    if (nextStock.length === 0) {
      setOpsConfig((prev) => ({
        ...prev,
        fgBaselineAt: '',
        openingFgSnapshotBags: 0,
        openingFgSnapshotAt: '',
      }));
      return;
    }
    const prevIds = new Set(prevStock.map((item) => item.id));
    const isFullReplacement =
      prevStock.length === 0 || !nextStock.some((item) => prevIds.has(item.id));
    if (isFullReplacement || !opsConfigRef.current.fgBaselineAt) {
      const nextBaseline = nextStock[0]?.updatedAt || new Date().toISOString();
      const totalOpeningBags = nextStock.reduce((s, it) => s + (Number(it.stockQty) || 0), 0);
      setOpsConfig((prev) => ({
        ...prev,
        fgBaselineAt: nextBaseline,
        openingFgSnapshotBags: totalOpeningBags,
        openingFgSnapshotAt: nextBaseline,
      }));
    }
  }, []);

  const handleDownloadFgTemplateSafe = async () => {
    try {
      await downloadFgStockTemplate(cleanedData, effectiveFgStock);
      pushToast(
        'success',
        'FG Stock Template Downloaded',
        'Fill Current FG Stock column in FG_Stock_Template.xlsx and import it back.'
      );
    } catch (err) {
      pushToast(
        'error',
        'Template Export Failed',
        err instanceof Error ? err.message : 'Unable to download FG stock template.'
      );
    }
  };

  const handleExportRouteWiseExcelSafe = async (
    mode: 'single' | 'all_routes_separate',
    currentPlan: ComputeRoutePlanResult
  ) => {
    try {
      await exportRouteWisePlanExcel({
        mode,
        selectedRoute: selectedPlannerRoute,
        currentPlan,
        cleanedData,
        archive,
        fgStock: effectiveFgStock,
        fgDeductionMode,
        fgBaselineAt: opsConfig.fgBaselineAt,
        defaultBagWeightKg,
      });
      pushToast(
        'success',
        mode === 'all_routes_separate'
          ? 'All Routes Workbook Exported'
          : `Route ${selectedPlannerRoute} Exported`,
        mode === 'all_routes_separate'
          ? 'Downloaded multi-sheet .xlsx with a separate dedicated sheet for every Route + FG Stock Master.'
          : `Downloaded Route_Plan_${selectedPlannerRoute}.xlsx based on Live FG Stock.`
      );
    } catch (err) {
      pushToast(
        'error',
        'Route Export Failed',
        err instanceof Error ? err.message : 'Unable to export Route-Wise Excel.'
      );
    }
  };

  const handleCreateDemandFromRoute = (
    targetVehicleNo: string,
    routeLabel: string,
    lines: RoutePlanLine[]
  ): boolean => {
    const res = createDemandFromRouteLines({
      vehicleNo: targetVehicleNo,
      routeLabel,
      lines,
      cleanedData,
      archive,
      colorCounter,
    });
    if (!res) {
      pushToast(
        'warning',
        'Cannot Create Demand',
        'Enter a valid Gaadi Number and ensure at least 1 included line has FG-allocated Qty > 0.'
      );
      return false;
    }
    setArchive((prev) => [...prev, ...res.archiveRecords]);
    setColorCounter(res.nextColorCounter);
    seedDemandMetaFromVehicle(res.matrix.demandId, res.matrix.vehicleNo);
    setCurrentMatrix(res.matrix);
    setUndoStack([]);
    setHasUnsavedEdits(false);
    setActiveTab('demand_view');
    pushToast(
      'success',
      `Route Demand Created (${res.matrix.colorCode})`,
      `Created ${res.matrix.demandId} for ${res.matrix.vehicleNo} from FG-allocated Route ${routeLabel}.`
    );
    return true;
  };

  const handleExportCurrentSheetSafe = async (overrideMatrix?: DemandMatrixData) => {
    const target = overrideMatrix || currentMatrix;
    if (!target) return;
    try {
      await exportSingleMatrixExcel(
        target,
        cleanedData,
        'demand_view',
        archive,
        demandMeta[target.demandId],
        defaultBagWeightKg,
        includeQrInExcel
      );
      pushToast(
        'success',
        'Demand Sheet Exported',
        `Downloaded ${target.demandId} with live formulas, Driver/Gate Pass info, and MT weight.`
      );
    } catch (err) {
      pushToast(
        'error',
        'Export Failed',
        err instanceof Error ? err.message : 'Unable to export sheet.'
      );
    }
  };

  const handleExportProductTallySafe = async () => {
    try {
      const tallyToExport =
        activeTab === 'product_tally'
          ? productTallyRows
          : buildProductTally(archive, defaultBagWeightKg);
      await exportProductTallyExcel(tallyToExport);
      pushToast(
        'success',
        'Godown Tally Exported',
        `Downloaded Product_Godown_Tally.xlsx (${tallyToExport.length} materials with vehicle breakup & MT).`
      );
    } catch (err) {
      pushToast(
        'error',
        'Export Failed',
        err instanceof Error ? err.message : 'Unable to export Product Tally.'
      );
    }
  };

  const handleImportArchiveBackupFile = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    try {
      const { records, fileName } = await parseArchiveBackupFile(file);
      const { normalized, nextColorCounter } = normalizeArchiveRecords(records, colorCounter);
      setArchive(normalized);
      setColorCounter(nextColorCounter);
      const summaries = getDistinctDemandSummaries(normalized);
      if (summaries.length > 0) {
        setCurrentMatrix(
          buildDemandMatrixFromArchiveIds(normalized, [summaries[summaries.length - 1].demandId])
        );
      } else {
        setCurrentMatrix(null);
      }
      setHasUnsavedEdits(false);
      setShowBackupModal(false);
      pushToast(
        'success',
        'Archive Restored from Excel',
        `Imported ${normalized.length} rows (${summaries.length} demands) from ${fileName}.`
      );
    } catch (err) {
      pushToast(
        'error',
        'Backup Import Failed',
        err instanceof Error ? err.message : 'Unable to read backup file.'
      );
    }
  };

  // 2. SAVE CURRENT / EDITED DEMAND_VIEW INTO ARCHIVE (supports Auto-Save & manual Save)
  const executeSaveEditedDemand = useCallback(
    (matrix: DemandMatrixData, options?: { silent?: boolean }) => {
      const targetIdUp = matrix.demandId.trim().toUpperCase();
      const currentArchive = archiveRef.current;
      const existingForId = currentArchive.filter(
        (r) => r.demandId.trim().toUpperCase() === targetIdUp
      );
      const prevObdNo = existingForId.find((r) => r.sapObdNo?.trim())?.sapObdNo || '';
      const prevStatus = existingForId.reduce(
        (best, r) => pickHigherDemandStatus(best, r.status),
        'Planned'
      );
      const preservedColor =
        existingForId.find((r) => r.colorCode)?.colorCode || matrix.colorCode;
      const prevDeducted = existingForId.some(isArchiveDeducted);

      const existingMetaByKey = new Map<string, ArchiveRecord>();
      const existingMetaByDrMat = new Map<string, ArchiveRecord>();
      for (const rec of existingForId) {
        const k = buildOrderPlanKey(
          rec.drCode,
          rec.salesOrder,
          rec.materialCode,
          rec.agNo,
          rec.posCode || '',
          rec.partyName
        );
        if (k && !existingMetaByKey.has(k)) existingMetaByKey.set(k, rec);
        const drMatKey = `${(rec.drCode || '').trim().toUpperCase()}||${(rec.materialCode || '').trim().toUpperCase()}`;
        if (!existingMetaByDrMat.has(drMatKey)) existingMetaByDrMat.set(drMatKey, rec);
      }

      const cleanMetaByKey = new Map<string, CleanedOrderRow>();
      const cleanMetaByDrMat = new Map<string, CleanedOrderRow>();
      for (const cr of cleanedRef.current) {
        const k = buildOrderPlanKey(
          cr.drCode,
          cr.salesOrder,
          cr.productCode,
          cr.agency,
          cr.posCode || '',
          cr.partyName
        );
        if (k && !cleanMetaByKey.has(k)) cleanMetaByKey.set(k, cr);
        const drMatKey = `${(cr.drCode || '').trim().toUpperCase()}||${(cr.productCode || '').trim().toUpperCase()}`;
        if (!cleanMetaByDrMat.has(drMatKey)) cleanMetaByDrMat.set(drMatKey, cr);
      }

      const newLines: ArchiveRecord[] = [];
      let idx = 0;
      for (const row of matrix.rows) {
        for (const prod of matrix.products) {
          const q = Number(row.quantities[prod.key]) || 0;
          if (q > 0) {
            idx += 1;
            const k = buildOrderPlanKey(
              row.drCode,
              row.salesOrder,
              prod.materialCode,
              row.agNo,
              row.posCode || '',
              row.partyName
            );
            const drMatKey = `${(row.drCode || '').trim().toUpperCase()}||${prod.materialCode.trim().toUpperCase()}`;
            const prevRec = (k ? existingMetaByKey.get(k) : undefined) || existingMetaByDrMat.get(drMatKey);
            const cleanRec = (k ? cleanMetaByKey.get(k) : undefined) || cleanMetaByDrMat.get(drMatKey);

            const baselineOrig = Math.max(
              Number(row.originalQuantities?.[prod.key]) || 0,
              Number(prevRec?.originalPendingQty) || 0,
              prevRec && q < (Number(prevRec.qty) || 0) ? Number(prevRec.qty) || 0 : 0,
              !prevDeducted && cleanRec ? Number(cleanRec.openQuantity) || 0 : 0
            );
            const isShort = baselineOrig > q;
            const shortageReason = isShort
              ? prevRec?.shortageReason ||
                (prevRec && q < (Number(prevRec.qty) || 0)
                  ? 'Manual Qty Reduction'
                  : 'Partial Allocation')
              : undefined;

            newLines.push({
              id: `${matrix.demandId}_ed_${idx}_${Math.random().toString(36).slice(2, 6)}`,
              demandId: matrix.demandId,
              dateTime: matrix.dateTime,
              vehicleNo: matrix.vehicleNo,
              route: row.route,
              agNo: row.agNo,
              drCode: row.drCode,
              salesOrder: row.salesOrder,
              partyName: row.partyName,
              materialCode: prod.materialCode,
              productDescription: prod.productDescription,
              qty: q,
              status: prevStatus,
              sapObdNo: prevObdNo,
              colorCode: preservedColor,
              deducted: prevDeducted,
              channel: row.channel || matrix.planChannel,
              posCode: row.posCode || matrix.posCode,
              isManual: row.isManual,
              orderDate: row.orderDate || prevRec?.orderDate || cleanRec?.orderDate,
              distributionChannel:
                row.distributionChannel ||
                prevRec?.distributionChannel ||
                cleanRec?.distributionChannel,
              originalPendingQty: isShort ? baselineOrig : undefined,
              shortageReason,
            });
          }
        }
      }

      if (newLines.length === 0) {
        if (!options?.silent) {
          pushToast(
            'warning',
            'Zero Quantity',
            'All quantities are 0. Use "7. Delete Demand & Sync" to remove this demand completely.'
          );
        }
        return false;
      }

      // Replace demand lines in-place to preserve chronological order across Merged & Individual sheets
      setArchive((prev) => {
        const firstIdx = prev.findIndex(
          (r) => r.demandId.trim().toUpperCase() === targetIdUp
        );
        const withoutTarget = prev.filter(
          (r) => r.demandId.trim().toUpperCase() !== targetIdUp
        );
        if (firstIdx === -1) {
          return [...withoutTarget, ...newLines];
        }
        const beforeCount = prev
          .slice(0, firstIdx)
          .filter((r) => r.demandId.trim().toUpperCase() !== targetIdUp).length;
        return [
          ...withoutTarget.slice(0, beforeCount),
          ...newLines,
          ...withoutTarget.slice(beforeCount),
        ];
      });

      // If this demand was previously deducted from Cleaned_Data, reconcile the exact qty delta
      if (prevDeducted) {
        setCleanedData((prevCleaned) =>
          reconcileCleanedDataForDeductedChange(prevCleaned, existingForId, newLines)
        );
      }

      setHasUnsavedEdits(false);
      if (!options?.silent) {
        pushToast(
          'success',
          'Demand Updated & Synced',
          `Saved ${matrix.demandId} (${preservedColor}) and refreshed Merged + Individual sheets.`
        );
      }
      return true;
    },
    [pushToast]
  );

  // Debounced Auto-Save & Sync whenever Demand_View is edited with Auto-Save ON
  useEffect(() => {
    if (!autoSaveEnabled || !hasUnsavedEdits || !currentMatrix || currentMatrix.isMultiDemand) {
      return;
    }
    const timer = setTimeout(() => {
      executeSaveEditedDemand(currentMatrix, { silent: true });
    }, 350);
    return () => clearTimeout(timer);
  }, [autoSaveEnabled, hasUnsavedEdits, currentMatrix, executeSaveEditedDemand]);

  const handleSaveEditedDemand = () => {
    if (!currentMatrix) {
      pushToast('info', 'Nothing to Save', 'No active demand is loaded in Demand View.');
      return;
    }
    if (
      currentMatrix.isMultiDemand ||
      currentMatrix.colorCode.toUpperCase() === 'CLR-ALL' ||
      currentMatrix.demandId.toUpperCase().endsWith('_DEMANDS')
    ) {
      pushToast(
        'warning',
        'Single Demand Required',
        'Multiple demands are currently open. Load a single Demand ID via "3. Preview Saved Demand" to edit and save.'
      );
      return;
    }

    const overMap = computeOverOpenQtyMap(currentMatrix, cleanedData, archive);
    if (overMap.size > 0) {
      setConfirmPrompt({
        title: 'Over Open Quantity Warning',
        message: `${overMap.size} cell(s) exceed the available Open Quantity in Cleaned Data.\n\nDo you still want to save this demand into the Archive?`,
        confirmLabel: 'Save Anyway',
        tone: 'primary',
        onConfirm: () => {
          setConfirmPrompt(null);
          executeSaveEditedDemand(currentMatrix);
        },
      });
      return;
    }

    executeSaveEditedDemand(currentMatrix);
  };
  saveActionRef.current = handleSaveEditedDemand;

  // 3. PREVIEW SAVED DEMAND HANDLERS
  const handleLoadSingleDemand = (demandId: string) => {
    const mat = buildDemandMatrixFromArchiveIds(archive, [demandId]);
    if (!mat) {
      pushToast('error', 'Not Found', `Demand ID "${demandId}" was not found in archive.`);
      return;
    }
    setCurrentMatrix(mat);
    setUndoStack([]);
    setHasUnsavedEdits(false);
    setActiveTab('demand_view');
    pushToast(
      'info',
      `Loaded ${mat.colorCode}`,
      `Demand ${mat.demandId} is open in Demand View. Edit quantities and click Save Edited Demand to update.`
    );
  };

  const handleLoadVehicleDemands = (vehNo: string) => {
    const ids = getDistinctDemandSummaries(archive)
      .filter((d) => d.vehicleNo.toUpperCase() === vehNo.toUpperCase())
      .map((d) => d.demandId);
    if (ids.length === 0) return;
    const mat = buildDemandMatrixFromArchiveIds(archive, ids, {
      vehicleNo: vehNo.toUpperCase(),
      demandId: `${vehNo.toUpperCase()}_${ids.length}_DEMANDS`,
      colorCode: ids.length === 1 ? undefined : 'CLR-ALL',
    });
    if (!mat) return;
    setCurrentMatrix(mat);
    setUndoStack([]);
    setHasUnsavedEdits(false);
    setActiveTab('demand_view');
    pushToast(
      'info',
      `Vehicle ${vehNo.toUpperCase()} Loaded`,
      `Showing ${ids.length} combined demand(s) in Demand View.`
    );
  };

  // 4. SAP PUNCH LIST
  const handleExportSapPunch = () => {
    if (!currentMatrix) {
      pushToast('warning', 'No Active Demand', 'Generate or preview a demand first.');
      return;
    }

    const overCount = computeOverOpenQtyMap(currentMatrix, cleanedData, archive).size;
    const computedPunchCount = buildSapPunchList(currentMatrix).length;
    const targetId = currentMatrix.isMultiDemand ? '' : currentMatrix.demandId;

    if (targetId) {
      setArchive((prev) =>
        prev.map((rec) =>
          rec.demandId.trim().toUpperCase() === targetId.trim().toUpperCase() &&
          (!rec.status || rec.status === 'Planned')
            ? { ...rec, status: 'SAP Punch Ready' }
            : rec
        )
      );
    }

    setActiveTab('sap_punch');
    pushToast(
      'success',
      'SAP Punch List Ready',
      `Prepared ${computedPunchCount} punch line(s) in OBD_Punch_Sheet.${
        overCount > 0 ? ` Warning: ${overCount} over-open-qty cell(s).` : ''
      }`
    );
  };

  // 5. BACKUP DEMAND ARCHIVE
  const handleCreateBackup = async () => {
    if (archive.length === 0) {
      pushToast('info', 'Empty Archive', 'There are no archived rows to back up.');
      return;
    }
    const now = new Date();
    const pad = (n: number) => String(n).padStart(2, '0');
    const stampStr = `${now.getFullYear()}${pad(now.getMonth() + 1)}${pad(now.getDate())}_${pad(
      now.getHours()
    )}${pad(now.getMinutes())}${pad(now.getSeconds())}`;

    const snapshot: ArchiveBackupSnapshot = {
      id: `bkp_${stampStr}`,
      name: `Bkp_${stampStr}`,
      createdAt: now.toISOString(),
      recordCount: archive.length,
      demandCount: getDistinctDemandSummaries(archive).length,
      records: archive,
    };

    setBackups((prev) => [snapshot, ...prev.slice(0, 14)]);
    await exportArchiveBackupExcel(archive, stampStr);
    pushToast(
      'success',
      'Archive Backup Created',
      `Saved snapshot ${snapshot.name} and downloaded colour-formatted Demand_Archive_${stampStr}.xlsx.`
    );
  };

  const handleRestoreBackup = (snapshot: ArchiveBackupSnapshot) => {
    setArchive(snapshot.records);
    const summaries = getDistinctDemandSummaries(snapshot.records);
    if (summaries.length > 0) {
      setCurrentMatrix(
        buildDemandMatrixFromArchiveIds(snapshot.records, [summaries[summaries.length - 1].demandId])
      );
    } else {
      setCurrentMatrix(null);
    }
    setHasUnsavedEdits(false);
    pushToast(
      'success',
      'Backup Restored',
      `Restored ${snapshot.recordCount} rows (${snapshot.demandCount} demands) from ${snapshot.name}.`
    );
  };

  // 18. START NEW DISPATCH DAY (AUTO-BACKUP + CLEAR ARCHIVE, PRESERVE UNIQUE COLOUR COUNTER)
  const handleStartNewDay = () => {
    if (archive.length === 0) {
      pushToast('info', 'Already Fresh', 'Demand Archive is already empty for a new day.');
      return;
    }
    setConfirmPrompt({
      title: '18. Start New Dispatch Day (Auto-Backup & Clear)',
      message:
        `Aaj ke ${distinctDemandCount} demands (${archive.length} rows) ka pehle backup snapshot + colour .xlsx download hoga, aur phir Demand Archive clear ho jayega.\n\nUnique Colour Counter (${colorCounter}) safe rahega taaki kal bhi koi colour repeat na ho. Continue?`,
      confirmLabel: 'Backup & Start New Day',
      tone: 'danger',
      onConfirm: () => {
        setConfirmPrompt(null);
        void (async () => {
          await handleCreateBackup();
          setArchive([]);
          setCurrentMatrix(null);
          setUndoStack([]);
          setHasUnsavedEdits(false);
          setVehicleNo('');
          setRawParties('');
          setRouteFilter('');
          setPlanMode('ALL');
          setQuickPosCode('');
          setLastUnmatchedTokens([]);
          setActiveTab('quick_input');
          pushToast(
            'success',
            'New Dispatch Day Ready',
            'Today Archive backed up & cleared. Unique colour sequence preserved for next day.'
          );
        })();
      },
    });
  };

  // 6. DEDUCT ARCHIVED QTY FROM CLEANED_DATA
  const handleDeductArchived = () => {
    if (archive.length === 0 || cleanedData.length === 0) {
      pushToast('warning', 'Missing Data', 'Both Cleaned Data and Demand Archive are required.');
      return;
    }

    setConfirmPrompt({
      title: '6. Deduct Archived Qty from Cleaned Data',
      message:
        'Subtract all non-DEDUCTED archive quantities from Cleaned Data Open Quantity and mark those archive records as DEDUCTED?\n\n(If you already adjusted when importing a new pending file, click Cancel.)',
      confirmLabel: 'Deduct Quantities',
      tone: 'primary',
      onConfirm: () => {
        setConfirmPrompt(null);
        const res = deductArchivedFromCleaned(cleanedData, archive);
        if (!res.hadNewToDeduct) {
          pushToast(
            'info',
            'Already Deducted',
            'All archived rows are already marked DEDUCTED. No new quantities to subtract.'
          );
          return;
        }
        setCleanedData(res.updatedCleaned);
        setArchive(res.updatedArchive);
        pushToast(
          'success',
          'Cleaned Data Updated',
          `Adjusted ${res.adjustedCount} pending order line(s) and marked archive rows DEDUCTED.`
        );
      },
    });
  };

  // 7. DELETE DEMAND & SYNC (also restores Cleaned_Data qty if demand was previously deducted)
  const handleConfirmDeleteDemand = (targetId: string) => {
    const targetUp = targetId.trim().toUpperCase();
    const removedRows = archive.filter(
      (r) => r.demandId.trim().toUpperCase() === targetUp
    );
    const nextArchive = archive.filter(
      (r) => r.demandId.trim().toUpperCase() !== targetUp
    );
    setArchive(nextArchive);
    setDemandMeta((prev) => {
      if (!(targetId in prev)) return prev;
      const copy = { ...prev };
      delete copy[targetId];
      return copy;
    });

    if (removedRows.some(isArchiveDeducted)) {
      setCleanedData((prev) => reconcileCleanedDataForDeductedChange(prev, removedRows, []));
    }

    if (
      currentMatrix &&
      currentMatrix.demandId.trim().toUpperCase() === targetUp
    ) {
      setCurrentMatrix(null);
      setHasUnsavedEdits(false);
    }

    pushToast(
      'success',
      'Demand Deleted & Synced',
      `Removed ${targetId} from Archive, restored pending balance, and synced all sheets.`
    );
  };

  // 8. DAILY SUMMARY & OPTIONAL CLEAR QUICK_INPUT
  const handleClearQuickInput = () => {
    setVehicleNo('');
    setRawParties('');
    setRouteFilter('');
    setPlanMode('ALL');
    setQuickPosCode('');
    setLastUnmatchedTokens([]);
    pushToast('info', 'Quick Input Cleared', 'Ready for the next vehicle sequence.');
  };

  // 9. MARK SAP OBD / PUNCHED
  const handleConfirmMarkObd = (targetId: string, obdNo: string) => {
    let hits = 0;
    setArchive((prev) =>
      prev.map((rec) => {
        if (rec.demandId.trim().toUpperCase() === targetId.trim().toUpperCase()) {
          hits += 1;
          return {
            ...rec,
            status: isArchiveDeducted(rec) ? 'SAP Punched (Deducted)' : 'SAP Punched',
            sapObdNo: obdNo || rec.sapObdNo,
          };
        }
        return rec;
      })
    );

    if (hits === 0) {
      pushToast('warning', 'Not Found', `Demand ID "${targetId}" was not found in Archive.`);
    } else {
      pushToast(
        'success',
        'Marked SAP Punched',
        `Updated ${targetId} (${hits} lines)${obdNo ? ` · OBD ${obdNo}` : ''}.`
      );
    }
  };

  const handleBulkMarkObd = (demandIds: string[], obdNo: string) => {
    const idSet = new Set(demandIds.map((id) => id.trim().toUpperCase()));
    if (idSet.size === 0) return;
    let hits = 0;
    setArchive((prev) =>
      prev.map((rec) => {
        if (idSet.has(rec.demandId.trim().toUpperCase())) {
          hits += 1;
          return {
            ...rec,
            status: isArchiveDeducted(rec) ? 'SAP Punched (Deducted)' : 'SAP Punched',
            sapObdNo: obdNo || rec.sapObdNo,
          };
        }
        return rec;
      })
    );
    pushToast(
      'success',
      `Batch Marked ${idSet.size} Demand(s)`,
      `Updated ${hits} archive line(s) to SAP Punched${obdNo ? ` · OBD ${obdNo}` : ''}.`
    );
  };

  // Theme & Density handlers
  const handleSelectTheme = (nextThemeId: AppThemeId) => {
    setAppThemeId(nextThemeId);
    saveActiveThemeId(nextThemeId);
  };

  const handleSetDefaultTheme = (targetThemeId: AppThemeId) => {
    setDefaultThemeId(targetThemeId);
    saveDefaultThemeId(targetThemeId);
    const def = getThemeDefinition(targetThemeId);
    pushToast(
      'success',
      'Default Theme Saved',
      `"${def.name}" will now load as your startup theme on this workstation.`
    );
  };

  const handleChangeDensity = (density: TableDensityMode) => {
    setTableDensity(density);
    saveTableDensity(density);
  };

  // 11. IMPORT PENDING ORDER FILE (.xlsx / .xls / .xlsm / .csv)
  // Morning Opening FG Stock, Daytime Production Receipts, and Mill Pipeline are ALWAYS preserved!
  const handleFileChange = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;

    try {
      const { rows, fileName, detectedColumns } = await parsePendingOrderFile(file);
      const colSummary =
        detectedColumns.length > 0 ? ` · Columns: ${detectedColumns.join(', ')}` : '';

      const finalizeUploadDiff = () => {
        const prevBaseline = readStorage<PendingOrderBaselineItem[]>(
          STORAGE_KEYS.pendingBaseline,
          []
        );
        const diff =
          prevBaseline.length > 0 ? computePendingDiff(prevBaseline, rows, fileName) : null;
        const nextBaseline = buildPendingBaseline(rows);
        try {
          localStorage.setItem(STORAGE_KEYS.pendingBaseline, JSON.stringify(nextBaseline));
          if (diff) {
            localStorage.setItem(STORAGE_KEYS.pendingDiff, JSON.stringify(diff));
          }
        } catch {
          // Storage quota ignored
        }
        if (diff) {
          setPendingDiff(diff);
          setShowPendingDiffModal(true);
        }
        appendActivityLog(
          'PENDING_UPLOADED',
          'SAP Pending Orders Uploaded',
          `${fileName} (${rows.length} rows). Opening FG & Mill Production preserved.`
        );
      };

      const hasUndeductedArchive = archive.some((r) => !isArchiveDeducted(r));

      if (hasUndeductedArchive) {
        const summaries = getDistinctDemandSummaries(archive);
        const archiveDemands: SmartReconcileDemandOption[] = summaries.map((s) => ({
          demandId: s.demandId,
          vehicleNo: s.vehicleNo,
          route: s.route,
          colorCode: s.colorCode,
          totalQty: s.totalQty,
          status: s.status,
          sapObdNo: s.sapObdNo,
        }));
        setPendingReuploadState({
          rows,
          fileName,
          colSummary,
          archiveDemands,
          finalizeUploadDiff,
        });
      } else {
        setCleanedData(rows);
        setActiveTab('cleaned_data');
        finalizeUploadDiff();
        pushToast(
          'success',
          'Pending Orders Imported',
          `Loaded ${rows.length} rows from ${fileName}${colSummary}. Live FG Stock safe.`
        );
      }
    } catch (err) {
      pushToast(
        'error',
        'Import Failed',
        err instanceof Error ? err.message : 'Unable to read the selected file.'
      );
    }
  };

  // Smart Dispatch & Ops Handlers (Fair Rationing, Resize+Split, Borrow Stock, Bulk OBD, Multi-Truck, Templates)
  const handleApplyFairRationing = (shortages: VariantShortageInfo[]) => {
    if (!currentMatrix || currentMatrix.isMultiDemand) return;
    if (checkLockedDemandGuard(currentMatrix.demandId)) return;
    const res = applyFairRationingToMatrix({
      matrix: currentMatrix,
      shortages,
    });
    if (!res) {
      pushToast(
        'info',
        'No Rationing Needed',
        'Short-stock quantities already fit within Ready FG Availability.'
      );
      return;
    }
    pushUndoSnapshot(currentMatrix);
    setCurrentMatrix(res.updatedMatrix);
    setHasUnsavedEdits(true);
    pushToast(
      'success',
      'Short Stock Fairly Rationed',
      `Proportionally adjusted ${res.adjustedSkus} short SKU(s) (−${res.totalReducedBags} bags) across dealers. Cuts appear in Partial Materials.`
    );
  };

  const handleApplyResizeAndSplit = (
    movedRowIndices: number[],
    newCapMt: number,
    newMaxBags: number,
    splitVehicleNo: string
  ) => {
    if (!currentMatrix || currentMatrix.isMultiDemand) return;
    handleUpdateLogisticsMeta(currentMatrix.demandId, {
      truckCapacityMt: newCapMt,
      maxBags: newMaxBags,
    });
    if (movedRowIndices.length > 0 && splitVehicleNo.trim()) {
      const ok = handleSplitRowsToNewTruck(movedRowIndices, splitVehicleNo);
      if (ok) {
        appendActivityLog(
          'DEMAND_SPLIT',
          `Resized ${currentMatrix.vehicleNo} → ${newCapMt} MT`,
          `Moved ${movedRowIndices.length} overflow stop(s) to ${splitVehicleNo}`
        );
      }
    }
  };

  const handleExecuteBorrowStock = (params: {
    fromDemandId: string;
    toDemandId: string;
    materialCode: string;
    borrowQty: number;
  }) => {
    const { fromDemandId, toDemandId, materialCode, borrowQty } = params;
    const normSku = normalizeSkuKey(materialCode);
    if (!normSku || borrowQty <= 0) return;

    let remainingToDeduct = borrowQty;
    let deductedActual = 0;

    const updatedArchive: ArchiveRecord[] = [];
    for (const rec of archive) {
      if (
        remainingToDeduct > 0 &&
        rec.demandId.trim().toUpperCase() === fromDemandId.trim().toUpperCase() &&
        normalizeSkuKey(rec.materialCode) === normSku &&
        (Number(rec.qty) || 0) > 0
      ) {
        const curQty = Number(rec.qty) || 0;
        const cut = Math.min(curQty, remainingToDeduct);
        remainingToDeduct -= cut;
        deductedActual += cut;
        const nextQty = curQty - cut;
        if (nextQty > 0) {
          const orig = Math.max(Number(rec.originalPendingQty) || 0, curQty);
          updatedArchive.push({
            ...rec,
            qty: nextQty,
            originalPendingQty: orig > nextQty ? orig : undefined,
            shortageReason: `Stock Borrowed to ${toDemandId}`,
          });
        }
      } else {
        updatedArchive.push(rec);
      }
    }

    if (deductedActual <= 0) {
      pushToast('warning', 'Borrow Failed', 'No matching stock available to release from target truck.');
      return;
    }

    setArchive(updatedArchive);
    if (
      currentMatrix &&
      currentMatrix.demandId.trim().toUpperCase() === fromDemandId.trim().toUpperCase()
    ) {
      const rebuilt = buildDemandMatrixFromArchiveIds(updatedArchive, [fromDemandId]);
      setCurrentMatrix(rebuilt);
    }
    appendActivityLog(
      'STOCK_BORROWED',
      `Borrowed ${deductedActual} bags (${materialCode})`,
      `Released from ${fromDemandId} → ready for ${toDemandId}`
    );
    pushToast(
      'success',
      `Borrowed ${deductedActual} Bags`,
      `Released ${deductedActual} bags of ${materialCode} from ${fromDemandId}. Ready FG for ${toDemandId} updated immediately.`
    );
  };

  const handleApplyBulkObdMatches = (pairs: Array<{ demandId: string; obdNo: string }>) => {
    const map = new Map<string, string>();
    for (const p of pairs) {
      map.set(p.demandId.trim().toUpperCase(), p.obdNo.trim().toUpperCase());
    }
    if (map.size === 0) return;

    let updatedLines = 0;
    setArchive((prev) =>
      prev.map((rec) => {
        const obd = map.get(rec.demandId.trim().toUpperCase());
        if (!obd) return rec;
        updatedLines += 1;
        return {
          ...rec,
          status: isArchiveDeducted(rec) ? 'SAP Punched (Deducted)' : 'SAP Punched',
          sapObdNo: obd,
        };
      })
    );
    appendActivityLog(
      'OBD_PUNCHED',
      `Bulk OBD Auto-Matched (${map.size} Demand)`,
      `Updated ${updatedLines} archive line(s) from SAP OBD paste-back`
    );
    pushToast(
      'success',
      `SAP Bulk OBD Marked (${map.size} Demands)`,
      `Updated ${updatedLines} line(s) across ${map.size} demand(s).`
    );
  };

  const handleCreateMultiplePackTrucks = (
    plans: MultiTruckPackPlan[],
    vehicleNames: Record<number, string>
  ) => {
    if (plans.length === 0) return;
    let runningArchive = [...archive];
    let runningCounter = colorCounter;
    const newMetaEntries: Record<string, DemandLogisticsMeta> = {};
    let lastMatrix: DemandMatrixData | null = null;
    let createdCount = 0;

    for (const plan of plans) {
      const targetVeh = (vehicleNames[plan.truckIndex] || plan.suggestedVehicleNo).trim().toUpperCase();
      const res = createDemandFromRouteLines({
        vehicleNo: targetVeh,
        routeLabel: plan.routeLabel || 'ALL',
        lines: plan.lines,
        cleanedData,
        archive: runningArchive,
        colorCounter: runningCounter,
      });
      if (!res) continue;
      runningArchive = [...runningArchive, ...res.archiveRecords];
      runningCounter = res.nextColorCounter;
      lastMatrix = res.matrix;
      createdCount += 1;
      const matchedDir = opsConfigRef.current.vehicleDirectory.find(
        (v) => v.vehicleNo.trim().toUpperCase() === res.matrix.vehicleNo.trim().toUpperCase()
      );
      newMetaEntries[res.matrix.demandId] = {
        driverName: matchedDir?.driverName || '',
        driverMobile: matchedDir?.driverMobile || '',
        transporterName: matchedDir?.transporterName || '',
        lrChallanNo: '',
        truckCapacityMt: plan.targetCapacityMt || matchedDir?.defaultCapacityMt || 0,
        maxBags: matchedDir?.maxBags || 0,
      };
    }

    if (createdCount === 0 || !lastMatrix) {
      pushToast('warning', 'No Demands Created', 'Check pending balances and capacities.');
      return;
    }

    setArchive(runningArchive);
    setColorCounter(runningCounter);
    setDemandMeta((prev) => ({ ...prev, ...newMetaEntries }));
    setCurrentMatrix(lastMatrix);
    setUndoStack([]);
    setHasUnsavedEdits(false);
    setActiveTab(createdCount === 1 ? 'demand_view' : 'demand_archive');
    appendActivityLog(
      'DEMAND_CREATED',
      `Auto-Packed ${createdCount} Balanced Trucks`,
      `Created ${createdCount} truck demand(s) via Multi-Truck Auto-Packer`
    );
    pushToast(
      'success',
      `Created ${createdCount} Balanced Truck(s)`,
      createdCount === 1
        ? `Opened ${lastMatrix.demandId} (${lastMatrix.vehicleNo}).`
        : `All ${createdCount} demands added to Archive & Merged views.`
    );
  };

  const handleSaveMilkRunTemplate = (name: string) => {
    if (!currentMatrix || currentMatrix.isMultiDemand) return;
    const tokens = uniqueNonEmpty(
      currentMatrix.rows.map((r) => r.agNo || r.drCode || r.salesOrder)
    );
    if (tokens.length === 0) return;
    const meta = demandMeta[currentMatrix.demandId];
    setOpsConfig((prev) => ({
      ...prev,
      milkRunTemplates: [
        {
          id: `tpl_${Date.now()}`,
          name: name.trim(),
          route: currentMatrix.route || 'ALL',
          vehicleNo: currentMatrix.vehicleNo,
          capacityMt: meta?.truckCapacityMt || 16,
          maxBags: meta?.maxBags || 0,
          partyTokens: tokens,
          createdAt: new Date().toISOString(),
        },
        ...prev.milkRunTemplates,
      ],
    }));
    pushToast(
      'success',
      'Milk-Run Template Saved',
      `Saved "${name.trim()}" (${tokens.length} dealers) for 1-click weekly reuse.`
    );
  };

  const handleLoadQuickInputWithDraft = (draft: {
    tokensText: string;
    vehicleNo?: string;
    routeFilter?: string;
    planMode?: QuickPlanMode;
    posCode?: string;
  }) => {
    setRawParties(draft.tokensText);
    if (draft.vehicleNo) setVehicleNo(draft.vehicleNo);
    if (draft.routeFilter) setRouteFilter(draft.routeFilter);
    if (draft.planMode) setPlanMode(draft.planMode);
    if (draft.posCode) setQuickPosCode(draft.posCode);
    setActiveTab('quick_input');
    pushToast(
      'info',
      'Draft Loaded in Quick Input',
      'Review vehicle number and preview live stock before generating demand.'
    );
  };

  const handleCopyHandoverSummary = () => {
    const text = buildShiftHandoverText({
      archive,
      cleanedData,
      demandMeta,
      productionReceipts: opsConfig.productionReceipts,
      millPipeline: opsConfig.millPipeline,
      activityLog: opsConfig.activityLog,
      defaultBagWeightKg,
    });
    void copyTextToClipboard(text, 'Shift Handover Summary');
  };

  const currentMatrixShortVariants = useMemo(() => {
    if (!showBorrowModal || !currentMatrix) return [];
    const raw = computeMatrixVariantShortages({
      matrix: currentMatrix,
      fgStock: effectiveFgStock,
      archive,
      fgDeductionMode,
      fgBaselineAt: opsConfig.fgBaselineAt,
      defaultBagWeightKg,
    });
    return enrichVariantShortagesWithPipeline({
      variants: raw,
      openingFgStock: fgStock,
      productionReceipts: opsConfig.productionReceipts,
      millPipeline: opsConfig.millPipeline,
    }).filter((v) => v.isShort);
  }, [
    showBorrowModal,
    currentMatrix,
    effectiveFgStock,
    fgStock,
    opsConfig.productionReceipts,
    opsConfig.millPipeline,
    opsConfig.fgBaselineAt,
    archive,
    fgDeductionMode,
    defaultBagWeightKg,
  ]);

  // 12. APPLY ALL LOGIC & SYNC EVERYTHING
  const handleApplyAllAndSync = () => {
    const { normalized, updatedDemandCount, nextColorCounter } = normalizeArchiveRecords(
      archive,
      colorCounter
    );
    setArchive(normalized);
    setColorCounter(nextColorCounter);

    if (currentMatrix && !currentMatrix.isMultiDemand) {
      const refreshed = buildDemandMatrixFromArchiveIds(normalized, [currentMatrix.demandId]);
      if (refreshed) {
        setCurrentMatrix(refreshed);
        setHasUnsavedEdits(false);
      }
    }

    pushToast(
      'success',
      'All Logic Applied & Synced',
      `Demands unique-coded/updated: ${updatedDemandCount} · All workbook views synced · B&W Landscape Print ready.`
    );
  };

  const activeNavMeta = SHEET_NAV_ITEMS.find((item) => item.id === activeTab) || SHEET_NAV_ITEMS[0];

  const getTabCountLabel = (id: SheetTabId): string | null => {
    switch (id) {
      case 'route_planner':
        return navCounts.routeCount > 0 ? `${navCounts.routeCount}R` : null;
      case 'fg_pipeline':
        return navCounts.activePipelineCount > 0 ? String(navCounts.activePipelineCount) : null;
      case 'row_wise':
        return archive.length > 0 ? String(archive.length) : null;
      case 'product_tally':
        return navCounts.materialCount > 0 ? String(navCounts.materialCount) : null;
      case 'partial_materials':
        return navCounts.partialCount > 0 ? String(navCounts.partialCount) : null;
      case 'dispatch_register':
        return navCounts.distinctDemands > 0 || navCounts.positiveOpenCount > 0
          ? String(navCounts.distinctDemands + navCounts.positiveOpenCount)
          : null;
      case 'loading_floor':
        return navCounts.activeYardCount > 0 ? String(navCounts.activeYardCount) : null;
      case 'freight_ledger':
      case 'demand_archive':
        return navCounts.distinctDemands > 0 ? String(navCounts.distinctDemands) : null;
      case 'sap_punch':
        return navCounts.sapLineCount > 0 ? String(navCounts.sapLineCount) : null;
      case 'daily_summary':
        return navCounts.vehicleCount > 0 ? String(navCounts.vehicleCount) : null;
      case 'cleaned_data':
        return cleanedData.length > 0 ? String(cleanedData.length) : null;
      default:
        return null;
    }
  };

  return (
    <div className="min-h-screen flex gd-app-shell">
      {/* Hidden File Picker for 11. Import Pending File */}
      <input
        ref={fileInputRef}
        type="file"
        accept=".xlsx,.xls,.xlsm,.csv"
        onChange={handleFileChange}
        className="hidden"
      />
      {/* Hidden File Picker for Importing Archive Backup .xlsx */}
      <input
        ref={backupFileInputRef}
        type="file"
        accept=".xlsx,.xls,.xlsm"
        onChange={handleImportArchiveBackupFile}
        className="hidden"
      />

      {/* Hidden File Picker for Importing Full Workspace JSON Backup */}
      <input
        ref={jsonWorkspaceInputRef}
        type="file"
        accept=".json,application/json"
        onChange={handleImportFullWorkspaceJsonFile}
        className="hidden"
      />

      {/* Mobile Sidebar Backdrop */}
      {sidebarOpen && (
        <div
          className="fixed inset-0 z-40 bg-slate-900/40 lg:hidden no-print"
          onClick={() => setSidebarOpen(false)}
        />
      )}

      {/* Left Sidebar Navigation (248px) */}
      <aside
        className={`no-print gd-sidebar fixed lg:sticky top-0 left-0 z-40 h-screen w-[248px] shrink-0 bg-slate-900 text-slate-200 flex flex-col border-r border-slate-800 transition-transform duration-150 ${
          sidebarOpen ? 'translate-x-0' : '-translate-x-full lg:translate-x-0'
        }`}
      >
        <div className="h-14 px-5 flex items-center justify-between border-b border-slate-800 gd-sidebar-divider">
          <button
            type="button"
            onClick={() => {
              setActiveTab('quick_input');
              setSidebarOpen(false);
            }}
            className="text-base font-bold tracking-tight text-white font-display whitespace-nowrap shrink-0"
          >
            GaadiDispatch
          </button>
          <button
            type="button"
            onClick={() => setSidebarOpen(false)}
            aria-label="Close sidebar"
            className="lg:hidden p-1 text-slate-400 hover:text-white"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <nav className="flex-1 overflow-y-auto py-3 px-3 space-y-1">
          <div className="px-1.5 pb-2 space-y-1.5">
            <div className="flex items-center justify-between text-[10px] font-semibold uppercase tracking-wider text-slate-400">
              <span>Role Desk Mode</span>
              {deskMode !== 'BILLING' && (
                <button
                  type="button"
                  onClick={() => setShowAllDeskTabs((v) => !v)}
                  className="text-sky-400 hover:underline normal-case font-medium"
                >
                  {showAllDeskTabs ? 'Focused' : 'All Tabs'}
                </button>
              )}
            </div>
            <div className="grid grid-cols-3 gap-1 bg-slate-950/60 p-0.5 rounded-md border border-slate-800">
              {(
                [
                  ['BILLING', 'Billing'],
                  ['GODOWN', 'Godown'],
                  ['GATE', 'Gate'],
                ] as const
              ).map(([modeId, label]) => (
                <button
                  key={modeId}
                  type="button"
                  onClick={() => {
                    setDeskMode(modeId);
                    setShowAllDeskTabs(false);
                    const allowed = DESK_MODE_TABS[modeId];
                    if (allowed && !allowed.includes(activeTab)) {
                      setActiveTab(allowed[0]);
                    }
                  }}
                  className={`py-1 rounded text-[11px] font-semibold transition-colors ${
                    deskMode === modeId
                      ? 'bg-blue-600 text-white'
                      : 'text-slate-400 hover:text-white'
                  }`}
                >
                  {label}
                </button>
              ))}
            </div>
          </div>

          <div className="px-2.5 pb-1 text-[11px] font-medium text-slate-400">
            Workbook Sheets
          </div>
          {SHEET_NAV_ITEMS.filter((item) => {
            if (showAllDeskTabs) return true;
            const allowed = DESK_MODE_TABS[deskMode];
            return !allowed || allowed.includes(item.id);
          }).map((item) => {
            const Icon = item.icon;
            const isActive = activeTab === item.id;
            const countLabel = getTabCountLabel(item.id);
            return (
              <button
                key={item.id}
                type="button"
                onClick={() => {
                  setActiveTab(item.id);
                  setSidebarOpen(false);
                }}
                className={`w-full px-2.5 py-2 rounded-md flex items-center justify-between gap-2 text-xs font-medium transition-colors whitespace-nowrap ${
                  isActive
                    ? 'gd-sidebar-item-active bg-slate-800 text-white'
                    : 'gd-sidebar-item text-slate-300 hover:bg-slate-800/60 hover:text-white'
                }`}
              >
                <span className="flex items-center gap-2.5 min-w-0">
                  <span
                    className="w-2 h-2 rounded-[2px] shrink-0"
                    style={{ backgroundColor: SHEET_TAB_COLORS[item.id] }}
                  />
                  <Icon className="w-3.5 h-3.5 shrink-0 text-slate-400" />
                  <span className="truncate">{item.label}</span>
                </span>
                {countLabel && (
                  <span className="font-mono-num text-[11px] text-slate-400 shrink-0">
                    {countLabel}
                  </span>
                )}
              </button>
            );
          })}
        </nav>

        {/* Sidebar Bottom Utilities */}
        <div className="p-3 border-t border-slate-800 gd-sidebar-divider space-y-1.5">
          <button
            type="button"
            onClick={() => {
              setShowGlobalSearch(true);
              setSidebarOpen(false);
            }}
            className="w-full px-3 py-2 text-xs font-medium text-slate-200 hover:text-white bg-slate-800/70 hover:bg-slate-800 rounded-md flex items-center justify-between transition-colors whitespace-nowrap"
          >
            <span className="flex items-center gap-2">
              <Search className="w-3.5 h-3.5 text-slate-400" />
              Quick Search
            </span>
            <span className="font-mono-num text-[10px] text-slate-400">Ctrl+K</span>
          </button>

          <button
            type="button"
            onClick={() => {
              setShowCloudModal(true);
              setSidebarOpen(false);
            }}
            className={`w-full px-3 py-2 text-xs font-semibold rounded-md flex items-center justify-between transition-colors whitespace-nowrap ${
              firebaseUser && cloudWorkspace
                ? 'bg-emerald-950/60 text-emerald-300 hover:bg-emerald-900/60'
                : 'text-sky-300 hover:text-sky-200 hover:bg-slate-800'
            }`}
          >
            <span className="flex items-center gap-2 truncate">
              <Cloud className="w-3.5 h-3.5 shrink-0" />
              <span className="truncate">
                {firebaseUser && cloudWorkspace ? 'Cloud Sync (Live)' : 'Multi-PC Cloud Sync'}
              </span>
            </span>
            {cloudWorkspace?.joinCode && (
              <span className="font-mono-num text-[10px] text-emerald-400 shrink-0">
                {cloudWorkspace.joinCode}
              </span>
            )}
          </button>

          <button
            type="button"
            onClick={() => {
              setShowBackupModal(true);
              setSidebarOpen(false);
            }}
            className="w-full px-3 py-2 text-xs font-medium text-slate-300 hover:text-white hover:bg-slate-800 rounded-md flex items-center justify-between transition-colors whitespace-nowrap"
          >
            <span className="flex items-center gap-2">
              <DatabaseBackup className="w-3.5 h-3.5 text-slate-400" />
              Archive Backups
            </span>
            <span className="font-mono-num text-[11px] text-slate-400">{backups.length}</span>
          </button>

          <button
            type="button"
            onClick={() => {
              setShowEodWizard(true);
              setSidebarOpen(false);
            }}
            className="w-full px-3 py-2 text-xs font-semibold text-emerald-300 hover:text-emerald-200 hover:bg-slate-800 rounded-md flex items-center gap-2 transition-colors whitespace-nowrap"
          >
            <CheckCircle2 className="w-3.5 h-3.5" />
            EOD Closing Wizard
          </button>

          <button
            type="button"
            onClick={() => {
              handleApplyAllAndSync();
              setSidebarOpen(false);
            }}
            className="w-full px-3 py-2 text-xs font-medium text-slate-300 hover:text-white hover:bg-slate-800 rounded-md flex items-center gap-2 transition-colors whitespace-nowrap"
          >
            <RefreshCw className="w-3.5 h-3.5 text-slate-400" />
            Apply All &amp; Sync
          </button>

          <button
            type="button"
            onClick={() => {
              setShowExcelMacroModal(true);
              setSidebarOpen(false);
            }}
            className="w-full px-3 py-2 text-xs font-semibold text-teal-300 hover:text-teal-200 hover:bg-slate-800 rounded-md flex items-center gap-2 transition-colors whitespace-nowrap"
          >
            <Code2 className="w-3.5 h-3.5" />
            Excel + VBA Macro Kit
          </button>

          <button
            type="button"
            onClick={handleExportWorkbookSafe}
            className="w-full px-3 py-2 text-xs font-medium text-emerald-300 hover:text-emerald-200 hover:bg-slate-800 rounded-md flex items-center gap-2 transition-colors whitespace-nowrap"
          >
            <FileSpreadsheet className="w-3.5 h-3.5" />
            Export Workbook (.xlsx)
          </button>

          <button
            type="button"
            onClick={() => {
              setShowThemeModal(true);
              setSidebarOpen(false);
            }}
            className="w-full px-3 py-2 text-xs font-medium text-slate-200 hover:text-white gd-sidebar-item rounded-md flex items-center justify-between transition-colors whitespace-nowrap"
          >
            <span className="flex items-center gap-2 truncate">
              <Palette className="w-3.5 h-3.5 text-slate-400 shrink-0" />
              <span className="truncate">Themes &amp; Display</span>
            </span>
            <span className="text-[10px] text-slate-400 shrink-0">
              {getThemeDefinition(appThemeId).isDark ? 'Dark' : 'ERP'}
            </span>
          </button>

          {(cleanedData.length > 0 || archive.length > 0) && (
            <button
              type="button"
              onClick={() => {
                setSidebarOpen(false);
                handleRemoveDemoOrResetData();
              }}
              className="w-full px-3 py-2 text-xs font-medium text-red-300 hover:text-red-200 hover:bg-slate-800 rounded-md flex items-center gap-2 transition-colors whitespace-nowrap"
            >
              <Trash2 className="w-3.5 h-3.5" />
              {isDemoData ? 'Remove Demo Data' : 'Reset / Clear Data'}
            </button>
          )}

          <button
            type="button"
            onClick={() => {
              setSidebarOpen(false);
              handleHardResetEverything();
            }}
            className="w-full px-3 py-2 text-xs font-semibold text-rose-200 bg-rose-950/50 hover:bg-rose-900/70 hover:text-white border border-rose-800/60 rounded-md flex items-center justify-between gap-2 transition-colors whitespace-nowrap"
          >
            <span className="flex items-center gap-2">
              <RotateCcw className="w-3.5 h-3.5 text-rose-400" />
              Hard Reset (All + Colour)
            </span>
            <span className="font-mono-num text-[10px] text-rose-300">
              #{colorCounter}
            </span>
          </button>
        </div>
      </aside>

      {/* Main Content Area */}
      <div className="flex-1 min-w-0 flex flex-col">
        {/* Top Bar Contract: 3 exact zones separated by gap-8 */}
        <header className="no-print gd-header sticky top-0 z-30 h-14 bg-white border-b border-slate-200 px-4 lg:px-6 flex items-center justify-between gap-8">
          {/* Zone 1: Single-line breadcrumb / mobile menu */}
          <div className="flex items-center gap-3 min-w-0">
            <button
              type="button"
              onClick={() => setSidebarOpen(true)}
              aria-label="Open navigation"
              className="lg:hidden p-1.5 text-slate-600 hover:text-slate-900 rounded-md hover:bg-slate-100"
            >
              <Menu className="w-5 h-5" />
            </button>
            <div className="flex items-center gap-2 text-sm whitespace-nowrap shrink-0">
              <span className="text-slate-500">Operations</span>
              <span className="text-slate-300">/</span>
              <span className="font-semibold text-slate-900">{activeNavMeta.label}</span>
            </div>
          </div>

          {/* Zone 2: Clean single-line text nav links */}
          <nav className="hidden xl:flex items-center gap-6 text-sm font-medium text-slate-600">
            {(
              [
                ['quick_input', 'Quick Input'],
                ['route_planner', 'Route Plan'],
                ['fg_pipeline', 'FG Pipeline & Ops'],
                ['demand_view', 'Demand View'],
                ['sap_punch', 'SAP Punch'],
                ['demand_archive', 'Archive'],
              ] as const
            ).map(([tabId, label]) => (
              <button
                key={tabId}
                type="button"
                onClick={() => setActiveTab(tabId)}
                className={`whitespace-nowrap shrink-0 transition-colors pb-0.5 ${
                  activeTab === tabId
                    ? 'text-slate-900 border-b-2 border-blue-700'
                    : 'hover:text-slate-900'
                }`}
              >
                {label}
              </button>
            ))}
          </nav>

          {/* Zone 3: Offline status, PWA Install, QR Scanner, Theme selector & primary Import action CTA */}
          <div className="shrink-0 flex items-center gap-2">
            <OfflineIndicator />
            <PWAInstallButton />
            <button
              type="button"
              onClick={() => setShowQrScannerModal(true)}
              title="Scan Demand QR via Camera or Image"
              className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium text-sky-900 bg-sky-50 border border-sky-300 hover:bg-sky-100 rounded-md transition-colors whitespace-nowrap shrink-0"
            >
              <ScanLine className="w-3.5 h-3.5 text-sky-700" />
              <span className="hidden sm:inline">Scan QR</span>
            </button>
            <button
              type="button"
              onClick={() => setShowThemeModal(true)}
              title="Switch Software Theme & Default Display"
              className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md transition-colors whitespace-nowrap shrink-0"
            >
              <Palette className="w-3.5 h-3.5" />
              <span className="hidden sm:inline">Theme</span>
            </button>
            <button
              type="button"
              onClick={() => fileInputRef.current?.click()}
              className="gd-primary-btn inline-flex items-center gap-1.5 px-4 py-2 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-md transition-colors whitespace-nowrap shrink-0"
            >
              <Upload className="w-3.5 h-3.5" />
              Import Pending File
            </button>
          </div>
        </header>

        {/* Active Sheet Viewport */}
        <main className="flex-1 p-4 lg:p-6 max-w-[1600px] w-full mx-auto">
          {activeTab === 'quick_input' && (
            <QuickInputView
              vehicleNo={vehicleNo}
              rawParties={rawParties}
              routeFilter={routeFilter}
              planMode={planMode}
              posCode={quickPosCode}
              lastUnmatchedTokens={lastUnmatchedTokens}
              onChangeVehicleNo={setVehicleNo}
              onChangeRawParties={(val) => {
                setRawParties(val);
                if (lastUnmatchedTokens.length > 0) setLastUnmatchedTokens([]);
              }}
              onChangeRouteFilter={setRouteFilter}
              onChangePlanMode={setPlanMode}
              onChangePosCode={setQuickPosCode}
              onOpenManualDemand={(prefillDr) =>
                setManualModalState({ open: true, mode: 'create', prefillDr })
              }
              onOpenManualExcelUpload={() => setShowManualExcelModal(true)}
              cleanedData={cleanedData}
              archive={archive}
              fgStock={effectiveFgStock}
              openingFgStock={fgStock}
              productionReceipts={opsConfig.productionReceipts}
              millPipeline={opsConfig.millPipeline}
              agencyRules={opsConfig.agencyRules}
              vehicleDirectory={opsConfig.vehicleDirectory}
              adjacentRoutePairs={opsConfig.adjacentRoutePairs}
              skuSubstitutes={opsConfig.skuSubstitutes}
              materialSlocs={opsConfig.materialSlocs}
              fgDeductionMode={fgDeductionMode}
              fgBaselineAt={opsConfig.fgBaselineAt}
              defaultBagWeightKg={defaultBagWeightKg}
              currentMatrix={currentMatrix}
              hasUnsavedEdits={hasUnsavedEdits}
              onGenerateDemand={handleGenerateDemand}
              onSaveEditedDemand={handleSaveEditedDemand}
              onOpenPreviewModal={() => setShowPreviewModal(true)}
              onExportSapPunch={handleExportSapPunch}
              onOpenBackupModal={() => setShowBackupModal(true)}
              onDeductArchived={handleDeductArchived}
              onOpenDeleteModal={() =>
                setDeleteDefaultId(
                  currentMatrix && !currentMatrix.isMultiDemand ? currentMatrix.demandId : ''
                )
              }
              onOpenDailySummary={() => setActiveTab('daily_summary')}
              onOpenMarkObdModal={() =>
                setMarkObdDefaultId(
                  currentMatrix && !currentMatrix.isMultiDemand ? currentMatrix.demandId : ''
                )
              }
              onOpenRemainingBalance={() => setActiveTab('remaining_balance')}
              onTriggerImportFile={() => fileInputRef.current?.click()}
              onApplyAllAndSync={handleApplyAllAndSync}
              onClearQuickInput={handleClearQuickInput}
              onExportWorkbook={handleExportWorkbookSafe}
              onOpenExcelMacroModal={() => setShowExcelMacroModal(true)}
              onOpenRoutePlanner={() => setActiveTab('route_planner')}
              onOpenPipelineHub={() => {
                setOpsHubInitialSubTab('fg_pipeline');
                setActiveTab('fg_pipeline');
              }}
              onOpenWhatsAppParser={() => setShowWhatsAppParserModal(true)}
              isDemoData={isDemoData}
              onRemoveDemoData={handleRemoveDemoOrResetData}
            />
          )}

          {activeTab === 'route_planner' && (
            <RoutePlannerView
              cleanedData={cleanedData}
              archive={archive}
              fgStock={effectiveFgStock}
              openingFgStock={fgStock}
              selectedRoute={selectedPlannerRoute}
              fgDeductionMode={fgDeductionMode}
              fgBaselineAt={opsConfig.fgBaselineAt}
              defaultBagWeightKg={defaultBagWeightKg}
              onSelectRoute={setSelectedPlannerRoute}
              onChangeFgDeductionMode={setFgDeductionMode}
              onUpdateFgStock={handleUpdateFgStockFromPlanner}
              onImportFgStockFile={(file) => {
                void handleImportFgStockFile(file);
              }}
              onDownloadFgTemplate={() => {
                void handleDownloadFgTemplateSafe();
              }}
              onExportRouteExcel={(mode, plan) => {
                void handleExportRouteWiseExcelSafe(mode, plan);
              }}
              onCreateDemandFromRoute={handleCreateDemandFromRoute}
              onGoToQuickInput={() => setActiveTab('quick_input')}
              onTriggerImportPending={() => fileInputRef.current?.click()}
              onOpenManualExcelUpload={() => setShowManualExcelModal(true)}
              vehicleDirectory={opsConfig.vehicleDirectory}
            />
          )}

          {activeTab === 'fg_pipeline' && (
            <FgPipelineAndOpsHub
              cleanedData={cleanedData}
              archive={archive}
              openingFgStock={fgStock}
              currentMatrix={currentMatrix}
              fgDeductionMode={fgDeductionMode}
              defaultBagWeightKg={defaultBagWeightKg}
              demandMeta={demandMeta}
              opsConfig={opsConfig}
              pendingDiff={pendingDiff}
              initialSubTab={opsHubInitialSubTab}
              onUpdateOpsConfig={setOpsConfig}
              onImportOpeningFgFile={(file) => {
                void handleImportFgStockFile(file);
              }}
              onOpenCurrentDemand={() => setActiveTab('demand_view')}
              onLoadQuickInputWithDraft={handleLoadQuickInputWithDraft}
              onCreateMultiplePackTrucks={handleCreateMultiplePackTrucks}
              onOpenRouteForPlanner={(rt) => {
                setSelectedPlannerRoute(rt);
                setActiveTab('route_planner');
              }}
              onOpenEodWizard={() => setShowEodWizard(true)}
              onOpenBulkObdModal={() => setShowBulkObdModal(true)}
              onOpenSapBillingReconciler={() => setShowSapBillingModal(true)}
            />
          )}

          {activeTab === 'demand_view' && (
            <DemandViewPage
              matrix={currentMatrix}
              cleanedData={cleanedData}
              archive={archive}
              fgStock={effectiveFgStock}
              openingFgStock={fgStock}
              productionReceipts={opsConfig.productionReceipts}
              millPipeline={opsConfig.millPipeline}
              vehicleDirectory={opsConfig.vehicleDirectory}
              adjacentRoutePairs={opsConfig.adjacentRoutePairs}
              agencyRules={opsConfig.agencyRules}
              materialSlocs={opsConfig.materialSlocs}
              fgDeductionMode={fgDeductionMode}
              fgBaselineAt={opsConfig.fgBaselineAt}
              logisticsMeta={currentMatrix ? demandMeta[currentMatrix.demandId] : undefined}
              defaultBagWeightKg={defaultBagWeightKg}
              onUpdateLogisticsMeta={handleUpdateLogisticsMeta}
              onChangeDefaultBagWeightKg={setDefaultBagWeightKg}
              hasUnsavedEdits={hasUnsavedEdits}
              autoSaveEnabled={autoSaveEnabled}
              canUndo={undoStack.length > 0}
              onToggleAutoSave={() => {
                setAutoSaveEnabled((prev) => {
                  const next = !prev;
                  pushToast(
                    'info',
                    `Auto-Save ${next ? 'Enabled' : 'Paused'}`,
                    next
                      ? 'Demand View edits now save automatically to Archive and sync all sheets.'
                      : 'Manual Save mode active — click "2. Save Edited Demand" to persist changes.'
                  );
                  return next;
                });
              }}
              onUndo={handleUndoMatrixEdit}
              onQuantityChange={handleMatrixQuantityChange}
              onSalesOrderChange={handleMatrixSalesOrderChange}
              onMoveRow={handleMoveMatrixRow}
              onDeleteRow={handleDeleteMatrixRow}
              onDeleteColumn={handleDeleteMatrixColumn}
              onRenameVehicleNo={handleRenameVehicleNo}
              onAppendParties={handleAppendPartiesToCurrentMatrix}
              onOpenManualModal={() =>
                setManualModalState({ open: true, mode: 'append' })
              }
              onOpenManualExcelModal={() => setShowManualExcelModal(true)}
              onSplitRowsToTruck={handleSplitRowsToNewTruck}
              onSaveEditedDemand={handleSaveEditedDemand}
              onExportSapPunch={handleExportSapPunch}
              onOpenRowWise={() => setActiveTab('row_wise')}
              onOpenMarkObdModal={() =>
                setMarkObdDefaultId(
                  currentMatrix && !currentMatrix.isMultiDemand ? currentMatrix.demandId : ''
                )
              }
              onGoToQuickInput={() => setActiveTab('quick_input')}
              onExportCurrentSheet={handleExportCurrentSheetSafe}
              onExportWorkbook={handleExportWorkbookSafe}
              onOpenReverseLoading={() => setShowReverseLoadingModal(true)}
              onOpenA5Challan={() => setShowA5ChallanModal(true)}
              onOpenBatchChallan={() => setShowBatchChallanModal(true)}
              onOpenQrDownload={() => {
                setQrModalMatrix(null);
                setShowDemandQrModal(true);
              }}
              onOpenQrScanner={() => setShowQrScannerModal(true)}
              showQrOnDemands={showQrOnDemands}
              onToggleShowQrOnDemands={toggleShowQrOnDemands}
              onOpenDowngradeModal={() => setShowDowngradeModal(true)}
              onOpenBorrowStockModal={() => setShowBorrowModal(true)}
              onApplyFairRationing={handleApplyFairRationing}
              onSaveMilkRunTemplate={handleSaveMilkRunTemplate}
            />
          )}

          {activeTab === 'row_wise' && (
            <RowWiseDemandView
              currentMatrix={currentMatrix}
              archive={archive}
              onExportRowWiseExcel={handleExportRowWiseSafe}
              onExportWorkbook={handleExportWorkbookSafe}
              onLoadDemand={handleLoadSingleDemand}
              onGoToQuickInput={() => setActiveTab('quick_input')}
            />
          )}

          {activeTab === 'all_merged' && (
            <div className="space-y-4">
              <div className="no-print bg-white border border-slate-200 rounded-lg px-4 py-3 flex flex-wrap items-center justify-between gap-3">
                <div>
                  <h1 className="text-base font-semibold text-slate-900">
                    All Demands Merged (All_Demands_Merged)
                  </h1>
                  <p className="text-xs text-slate-500 mt-0.5">
                    Auto-synced consolidated view across all {distinctDemandCount} archived demands
                  </p>
                </div>
                <div className="flex flex-wrap items-center gap-2">
                  {mergedMatrix && (
                    <>
                      <QuickCopyButton
                        getText={() =>
                          uniqueNonEmpty(mergedMatrix.rows.map((r) => r.salesOrder)).join('\n')
                        }
                        label={`Copy All SOs (${uniqueNonEmpty(mergedMatrix.rows.map((r) => r.salesOrder)).length})`}
                        copiedLabel="SOs Copied"
                        toastLabel="All Merged Sales Orders"
                        tone="amber"
                      />
                      <QuickCopyButton
                        getText={() =>
                          uniqueNonEmpty(mergedMatrix.rows.map((r) => r.drCode)).join('\n')
                        }
                        label={`Copy All DRs (${uniqueNonEmpty(mergedMatrix.rows.map((r) => r.drCode)).length})`}
                        copiedLabel="DRs Copied"
                        toastLabel="All Merged DR Codes"
                        tone="blue"
                      />
                    </>
                  )}
                  <button
                    type="button"
                    onClick={() => window.print()}
                    className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md whitespace-nowrap"
                  >
                    <Printer className="w-3.5 h-3.5" />
                    Print B&amp;W
                  </button>
                  {mergedMatrix && (
                    <button
                      type="button"
                      onClick={() =>
                        exportSingleMatrixExcel(mergedMatrix, cleanedData, 'all_merged', archive)
                      }
                      className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md whitespace-nowrap"
                    >
                      <FileSpreadsheet className="w-3.5 h-3.5 text-blue-700" />
                      Merged .xlsx
                    </button>
                  )}
                  <button
                    type="button"
                    onClick={handleExportWorkbookSafe}
                    className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md whitespace-nowrap"
                  >
                    <FileSpreadsheet className="w-3.5 h-3.5 text-emerald-700" />
                    Full Workbook .xlsx
                  </button>
                </div>
              </div>

              {mergedMatrix ? (
                <DemandMatrixTable
                  matrix={mergedMatrix}
                  cleanedData={cleanedData}
                  archive={archive}
                  fgStock={effectiveFgStock}
                  fgDeductionMode={fgDeductionMode}
                  fgBaselineAt={opsConfig.fgBaselineAt}
                />
              ) : (
                <div className="bg-white border border-slate-200 rounded-lg p-12 text-center text-sm text-slate-500">
                  No archived demands yet. Generate a demand in Quick Input to populate All Merged.
                </div>
              )}
            </div>
          )}

          {activeTab === 'all_individual' && (
            <div className="space-y-6">
              <div className="no-print bg-white border border-slate-200 rounded-lg px-4 py-3 flex flex-wrap items-center justify-between gap-3">
                <div>
                  <h1 className="text-base font-semibold text-slate-900">
                    All Demands Individual (All_Demands_Individual)
                  </h1>
                  <p className="text-xs text-slate-500 mt-0.5">
                    {individualMatrices.length} color-coded demand blocks stacked on one printable
                    sheet
                  </p>
                </div>
                <div className="flex flex-wrap items-center gap-2">
                  {individualMatrices.length > 0 && (
                    <>
                      <QuickCopyButton
                        getText={() =>
                          uniqueNonEmpty(
                            individualMatrices.flatMap((blk) => blk.rows.map((r) => r.salesOrder))
                          ).join('\n')
                        }
                        label={`Copy All SOs (${
                          uniqueNonEmpty(
                            individualMatrices.flatMap((blk) => blk.rows.map((r) => r.salesOrder))
                          ).length
                        })`}
                        copiedLabel="SOs Copied"
                        toastLabel="All Demands Sales Orders"
                        tone="amber"
                      />
                      <QuickCopyButton
                        getText={() =>
                          uniqueNonEmpty(
                            individualMatrices.flatMap((blk) => blk.rows.map((r) => r.drCode))
                          ).join('\n')
                        }
                        label={`Copy All DRs (${
                          uniqueNonEmpty(
                            individualMatrices.flatMap((blk) => blk.rows.map((r) => r.drCode))
                          ).length
                        })`}
                        copiedLabel="DRs Copied"
                        toastLabel="All Demands DR Codes"
                        tone="blue"
                      />
                    </>
                  )}
                  <button
                    type="button"
                    onClick={toggleShowQrOnDemands}
                    title="Har Individual Demand block par Unique QR dikhayein ya hide karein"
                    className={`inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium rounded-md border whitespace-nowrap ${
                      showQrOnDemands
                        ? 'bg-emerald-50 text-emerald-800 border-emerald-300 hover:bg-emerald-100'
                        : 'bg-white text-slate-600 border-slate-300 hover:bg-slate-50'
                    }`}
                  >
                    <QrCode className="w-3.5 h-3.5" />
                    Unique QR: {showQrOnDemands ? 'ON' : 'OFF'}
                  </button>
                  <button
                    type="button"
                    onClick={() => window.print()}
                    className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md whitespace-nowrap"
                  >
                    <Printer className="w-3.5 h-3.5" />
                    Print All B&amp;W
                  </button>
                  <button
                    type="button"
                    onClick={handleExportWorkbookSafe}
                    className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md whitespace-nowrap"
                  >
                    <FileSpreadsheet className="w-3.5 h-3.5 text-emerald-700" />
                    Full Workbook .xlsx
                  </button>
                </div>
              </div>

              {individualMatrices.length === 0 ? (
                <div className="bg-white border border-slate-200 rounded-lg p-12 text-center text-sm text-slate-500">
                  No archived demands yet. Generate a demand in Quick Input to populate individual
                  blocks.
                </div>
              ) : (
                <div className="space-y-6">
                  {individualMatrices.map((blk) => (
                    <div
                      key={blk.demandId}
                      className="space-y-2 print-demand-page-break print-a4-single-page"
                    >
                      <div className="no-print flex items-center justify-end">
                        <button
                          type="button"
                          onClick={() => handleLoadSingleDemand(blk.demandId)}
                          className="text-xs font-medium text-blue-700 hover:underline"
                        >
                          Open {blk.colorCode} ({blk.demandId}) in editable Demand View →
                        </button>
                      </div>
                      <DemandMatrixTable
                        matrix={blk}
                        cleanedData={cleanedData}
                        archive={archive}
                        fgStock={effectiveFgStock}
                        fgDeductionMode={fgDeductionMode}
                        fgBaselineAt={opsConfig.fgBaselineAt}
                        logisticsMeta={demandMeta[blk.demandId]}
                        defaultBagWeightKg={defaultBagWeightKg}
                        compact
                        showUniqueQr={showQrOnDemands}
                        onOpenQrDownload={() => {
                          setQrModalMatrix(blk);
                          setShowDemandQrModal(true);
                        }}
                      />
                    </div>
                  ))}
                </div>
              )}
            </div>
          )}

          {activeTab === 'sap_punch' && (
            <SapPunchView
              lines={sapPunchLines}
              currentMatrix={currentMatrix}
              materialSlocs={opsConfig.materialSlocs}
              onOpenBulkObdModal={() => setShowBulkObdModal(true)}
              onOpenSapBillingReconciler={() => setShowSapBillingModal(true)}
              onExportExcel={() => {
                void exportSapPunchExcel(sapPunchLines, currentMatrix?.demandId || 'Current');
              }}
              onGoToDemandView={() => setActiveTab('demand_view')}
            />
          )}

          {activeTab === 'product_tally' && (
            <ProductTallyView
              rows={productTallyRows}
              defaultBagWeightKg={defaultBagWeightKg}
              onChangeDefaultBagWeightKg={setDefaultBagWeightKg}
              onExportTallyExcel={() => {
                void handleExportProductTallySafe();
              }}
              onExportWorkbook={handleExportWorkbookSafe}
              onGoToQuickInput={() => setActiveTab('quick_input')}
            />
          )}

          {activeTab === 'partial_materials' && (
            <PartialMaterialsView
              cleanedData={cleanedData}
              archive={archive}
              onLoadDemand={handleLoadSingleDemand}
              onUpdateShortageReason={handleUpdateShortageReason}
              onExportPartialExcel={(rows, summaries) => {
                void exportPartialMaterialsExcel(rows, summaries);
              }}
              onExportWorkbook={handleExportWorkbookSafe}
            />
          )}

          {activeTab === 'dispatch_register' && (
            <DispatchRegisterView
              cleanedData={cleanedData}
              archive={archive}
              defaultBagWeightKg={defaultBagWeightKg}
              demandMeta={demandMeta}
              onPlanRoute={(rt) => {
                setSelectedPlannerRoute(rt);
                setActiveTab('route_planner');
              }}
              onLoadDemand={handleLoadSingleDemand}
              onExportRegisterExcel={(register, filteredDetails) => {
                void exportDispatchRegisterExcel(register, filteredDetails);
              }}
              onExportWorkbook={handleExportWorkbookSafe}
            />
          )}

          {activeTab === 'loading_floor' && (
            <LoadingFloorView
              archive={archive}
              demandMeta={demandMeta}
              materialSlocs={opsConfig.materialSlocs}
              defaultBagWeightKg={defaultBagWeightKg}
              onUpdateLogisticsMeta={handleUpdateLogisticsMeta}
              onLoadDemand={handleLoadSingleDemand}
              onGoToQuickInput={() => setActiveTab('quick_input')}
            />
          )}

          {activeTab === 'freight_ledger' && (
            <FreightSettlementView
              archive={archive}
              demandMeta={demandMeta}
              vehicleDirectory={opsConfig.vehicleDirectory}
              defaultBagWeightKg={defaultBagWeightKg}
              onUpdateLogisticsMeta={handleUpdateLogisticsMeta}
              onLoadDemand={handleLoadSingleDemand}
              onGoToQuickInput={() => setActiveTab('quick_input')}
            />
          )}

          {activeTab === 'demand_archive' && (
            <DemandArchiveView
              archive={archive}
              onLoadDemand={handleLoadSingleDemand}
              onMarkObdForId={(id) => setMarkObdDefaultId(id)}
              onBulkMarkObd={handleBulkMarkObd}
              onDeleteDemandId={(id) => setDeleteDefaultId(id)}
              onOpenBackupModal={() => setShowBackupModal(true)}
              onOpenBulkObdModal={() => setShowBulkObdModal(true)}
              onOpenSapBillingReconciler={() => setShowSapBillingModal(true)}
              onOpenBatchChallan={() => setShowBatchChallanModal(true)}
              onGoToQuickInput={() => setActiveTab('quick_input')}
            />
          )}

          {activeTab === 'daily_summary' && (
            <DailySummaryView
              rows={dailySummaryRows}
              onClearQuickInputAndGo={() => {
                handleClearQuickInput();
                setActiveTab('quick_input');
              }}
              onExportWorkbook={handleExportWorkbookSafe}
            />
          )}

          {activeTab === 'remaining_balance' && (
            <RemainingBalanceView
              rows={remainingBalanceRows}
              onDeductArchived={handleDeductArchived}
            />
          )}

          {activeTab === 'cleaned_data' && (
            <CleanedDataView
              rows={cleanedData}
              isDemoData={isDemoData}
              onTriggerImport={() => fileInputRef.current?.click()}
              onDownloadTemplate={() => {
                void downloadPendingOrderTemplate(SAMPLE_PENDING_ORDERS);
              }}
              onLoadSampleData={() => {
                setCleanedData(SAMPLE_PENDING_ORDERS);
                pushToast(
                  'info',
                  'Sample Data Loaded',
                  `Loaded ${SAMPLE_PENDING_ORDERS.length} sample SAP pending order rows.`
                );
              }}
              onClearCleanedData={handleClearCleanedData}
              onDeductArchived={handleDeductArchived}
            />
          )}
        </main>
      </div>

      {/* Action Modals */}
      {showPreviewModal && (
        <PreviewSavedDemandModal
          archive={archive}
          onClose={() => setShowPreviewModal(false)}
          onSelectSingleDemand={handleLoadSingleDemand}
          onSelectVehicleDemands={handleLoadVehicleDemands}
          onSelectAllMerged={() => setActiveTab('all_merged')}
          onSelectAllIndividual={() => setActiveTab('all_individual')}
        />
      )}

      {markObdDefaultId !== null && (
        <MarkObdModal
          archive={archive}
          defaultDemandId={markObdDefaultId}
          onClose={() => setMarkObdDefaultId(null)}
          onConfirm={handleConfirmMarkObd}
        />
      )}

      {deleteDefaultId !== null && (
        <DeleteDemandModal
          archive={archive}
          defaultDemandId={deleteDefaultId}
          onClose={() => setDeleteDefaultId(null)}
          onConfirmDelete={handleConfirmDeleteDemand}
        />
      )}

      {showBackupModal && (
        <BackupManagerModal
          backups={backups}
          archiveCount={archive.length}
          colorCounter={colorCounter}
          onClose={() => setShowBackupModal(false)}
          onCreateBackup={() => {
            void handleCreateBackup();
          }}
          onImportBackupExcel={() => backupFileInputRef.current?.click()}
          onExportFullJson={handleExportFullWorkspaceJson}
          onImportFullJson={() => jsonWorkspaceInputRef.current?.click()}
          onRestoreBackup={handleRestoreBackup}
          onDownloadBackupExcel={(snap) => {
            void exportArchiveBackupExcel(snap.records, snap.name.replace(/^Bkp_/, ''));
          }}
          onStartNewDay={handleStartNewDay}
          onHardResetAll={handleHardResetEverything}
        />
      )}

      {showExcelMacroModal && (
        <ExcelMacroExportModal
          onClose={() => setShowExcelMacroModal(false)}
          onExportWorkbook={handleExportWorkbookSafe}
          onNotify={(type, title, message) => pushToast(type, title, message)}
        />
      )}

      {manualModalState?.open && (
        <ManualDemandModal
          mode={manualModalState.mode}
          activeMatrix={currentMatrix}
          cleanedData={cleanedData}
          archive={archive}
          defaultVehicleNo={vehicleNo}
          defaultRoute={routeFilter}
          defaultChannel={(planMode === 'ALL' ? 'STANDARD' : planMode) as DispatchChannel}
          defaultPosCode={quickPosCode}
          defaultDrCode={manualModalState.prefillDr}
          onClose={() => setManualModalState(null)}
          onSubmit={handleSubmitManualDemand}
        />
      )}

      {showManualExcelModal && (
        <ManualExcelUploadModal
          activeMatrix={currentMatrix}
          cleanedData={cleanedData}
          archive={archive}
          defaultVehicleNo={vehicleNo}
          defaultRoute={routeFilter || (selectedPlannerRoute !== 'ALL' ? selectedPlannerRoute : '')}
          defaultChannel={(planMode === 'ALL' ? 'STANDARD' : planMode) as DispatchChannel}
          defaultPosCode={quickPosCode}
          onClose={() => setShowManualExcelModal(false)}
          onSubmitPlan={handleSubmitManualExcelPlan}
        />
      )}

      {showCloudModal && (
        <CloudSyncModal
          userEmail={firebaseUser?.email ?? null}
          userName={firebaseUser?.displayName ?? null}
          workspace={cloudWorkspace}
          syncBusy={syncBusy}
          onClose={() => setShowCloudModal(false)}
          onSignInGoogle={handleSignInGoogle}
          onSignOut={handleSignOutCloud}
          onPushNow={handleManualPushCloud}
          onJoinWorkspaceCode={handleJoinWorkspaceCode}
        />
      )}

      {showGlobalSearch && (
        <GlobalSearchModal
          cleanedData={cleanedData}
          archive={archive}
          fgStock={effectiveFgStock}
          onClose={() => setShowGlobalSearch(false)}
          onSelectDemand={handleLoadSingleDemand}
          onOpenRoute={(rt) => {
            setSelectedPlannerRoute(rt);
            setActiveTab('route_planner');
          }}
          onQueuePartyToken={(tok, rt) => {
            setRawParties((prev) => (prev.trim() ? `${prev.trim()} ${tok}` : tok));
            if (rt) setRouteFilter(rt);
            setActiveTab('quick_input');
          }}
          onOpenFgMaster={() => {
            setOpsHubInitialSubTab('fg_pipeline');
            setActiveTab('fg_pipeline');
          }}
        />
      )}

      {showReverseLoadingModal && (
        <ReverseLoadingSlipModal
          open={showReverseLoadingModal}
          onClose={() => setShowReverseLoadingModal(false)}
          matrix={currentMatrix}
          materialSlocs={opsConfig.materialSlocs}
          defaultBagWeightKg={defaultBagWeightKg}
          fgStock={effectiveFgStock}
        />
      )}

      {showA5ChallanModal && (
        <A5DriverChallanModal
          open={showA5ChallanModal}
          onClose={() => setShowA5ChallanModal(false)}
          matrix={currentMatrix}
          logisticsMeta={currentMatrix ? demandMeta[currentMatrix.demandId] : undefined}
          archive={archive}
          defaultBagWeightKg={defaultBagWeightKg}
        />
      )}

      {showBatchChallanModal && (
        <BatchA5ChallanModal
          open={showBatchChallanModal}
          onClose={() => setShowBatchChallanModal(false)}
          matrices={individualMatrices}
          demandMeta={demandMeta}
          archive={archive}
          defaultBagWeightKg={defaultBagWeightKg}
        />
      )}

      {showDowngradeModal && (
        <TruckDowngradeModal
          open={showDowngradeModal}
          onClose={() => setShowDowngradeModal(false)}
          matrix={currentMatrix}
          defaultBagWeightKg={defaultBagWeightKg}
          onApplyResizeAndSplit={handleApplyResizeAndSplit}
        />
      )}

      {showBorrowModal && (
        <BorrowStockModal
          open={showBorrowModal}
          onClose={() => setShowBorrowModal(false)}
          matrix={currentMatrix}
          shortVariants={currentMatrixShortVariants}
          archive={archive}
          onExecuteBorrow={handleExecuteBorrowStock}
        />
      )}

      {showBulkObdModal && (
        <SapBulkObdPasteModal
          open={showBulkObdModal}
          onClose={() => setShowBulkObdModal(false)}
          archive={archive}
          onApplyBulkObdMatches={handleApplyBulkObdMatches}
        />
      )}

      {showWhatsAppParserModal && (
        <WhatsAppOrderParserModal
          open={showWhatsAppParserModal}
          onClose={() => setShowWhatsAppParserModal(false)}
          cleanedData={cleanedData}
          archive={archive}
          vehicleDirectory={opsConfig.vehicleDirectory}
          defaultBagWeightKg={defaultBagWeightKg}
          onApplyDraft={handleLoadQuickInputWithDraft}
        />
      )}

      {showSapBillingModal && (
        <SapBillingReconcilerModal
          open={showSapBillingModal}
          onClose={() => setShowSapBillingModal(false)}
          archive={archive}
          onApplyMatchedObds={handleApplyBulkObdMatches}
          onLoadDemand={handleLoadSingleDemand}
        />
      )}

      {showEodWizard && (
        <EodClosingWizardModal
          open={showEodWizard}
          onClose={() => setShowEodWizard(false)}
          archive={archive}
          cleanedData={cleanedData}
          demandMeta={demandMeta}
          productionReceipts={opsConfig.productionReceipts}
          millPipeline={opsConfig.millPipeline}
          fgStock={effectiveFgStock}
          openingBaselineBags={opsConfig.openingFgSnapshotBags}
          onCopyHandoverSummary={handleCopyHandoverSummary}
          onDownloadArchiveBackup={() => {
            const stamp = localDateIso().replace(/-/g, '');
            void exportArchiveBackupExcel(archive, stamp);
          }}
          onSaveBackupSnapshot={(name) => {
            const now = new Date();
            const snap: ArchiveBackupSnapshot = {
              id: `bkp_${Date.now()}`,
              name,
              createdAt: now.toISOString(),
              recordCount: archive.length,
              demandCount: getDistinctDemandSummaries(archive).length,
              records: archive,
            };
            setBackups((prev) => [snap, ...prev.slice(0, 14)]);
            pushToast('success', 'EOD Snapshot Saved', `Saved "${name}" (${archive.length} lines).`);
          }}
          onOpenMarkObd={() => setMarkObdDefaultId('')}
        />
      )}

      {showPendingDiffModal && (
        <PendingDiffModal
          open={showPendingDiffModal}
          onClose={() => setShowPendingDiffModal(false)}
          diff={pendingDiff}
          onOpenFullDiffHub={() => {
            setOpsHubInitialSubTab('radars_diff');
            setActiveTab('fg_pipeline');
          }}
        />
      )}

      {pendingReuploadState && (
        <SmartPendingReconcileModal
          open={Boolean(pendingReuploadState)}
          pendingCount={pendingReuploadState.rows.length}
          archiveDemands={pendingReuploadState.archiveDemands}
          onCancel={() => setPendingReuploadState(null)}
          onConfirmSelective={(selectedDemandIds) => {
            const target = pendingReuploadState;
            setPendingReuploadState(null);
            if (!target) return;
            const { updatedCleaned, updatedArchive, adjustedCount } =
              adjustCleanedAgainstSelectedArchive(target.rows, archive, selectedDemandIds);
            setCleanedData(updatedCleaned);
            setArchive(updatedArchive);
            setActiveTab('cleaned_data');
            target.finalizeUploadDiff();
            pushToast(
              'success',
              'Pending Orders Imported & Reconciled',
              `Loaded ${target.rows.length} rows (${adjustedCount} adjusted across ${selectedDemandIds.length} demand(s)${target.colSummary}). Live FG Stock safe.`
            );
          }}
          onSkipReconcile={() => {
            const target = pendingReuploadState;
            setPendingReuploadState(null);
            if (!target) return;
            setCleanedData(target.rows);
            setArchive((prev) =>
              prev.map((rec) =>
                isArchiveDeducted(rec)
                  ? rec
                  : {
                      ...rec,
                      deducted: true,
                      status:
                        (rec.status || '').trim() === 'SAP Punched'
                          ? 'SAP Punched (Deducted)'
                          : 'DEDUCTED',
                    }
              )
            );
            setActiveTab('cleaned_data');
            target.finalizeUploadDiff();
            pushToast(
              'success',
              'Pending Orders Imported',
              `Loaded ${target.rows.length} fresh rows from ${target.fileName}${target.colSummary}. Live FG Stock safe.`
            );
          }}
        />
      )}

      {showDemandQrModal && (
        <DemandQrDownloadModal
          open={showDemandQrModal}
          onClose={() => {
            setShowDemandQrModal(false);
            setQrModalMatrix(null);
          }}
          matrix={qrModalMatrix || currentMatrix}
          logisticsMeta={
            (qrModalMatrix || currentMatrix)
              ? demandMeta[(qrModalMatrix || currentMatrix)!.demandId]
              : undefined
          }
          archive={archive}
          defaultBagWeightKg={defaultBagWeightKg}
          showQrOnDemands={showQrOnDemands}
          onToggleShowQrOnDemands={toggleShowQrOnDemands}
          includeQrInExcel={includeQrInExcel}
          onToggleIncludeQrInExcel={toggleIncludeQrInExcel}
          onDownloadExcelNow={(target) => handleExportCurrentSheetSafe(target)}
          onOpenDecodedQrDemand={(decoded) => {
            setShowDemandQrModal(false);
            setQrModalMatrix(null);
            setQrAutoDownloaded(false);
            setQrScannedDemand(decoded);
          }}
          onOpenCameraScanner={() => {
            setShowDemandQrModal(false);
            setQrModalMatrix(null);
            setShowQrScannerModal(true);
          }}
        />
      )}

      {showQrScannerModal && (
        <QrScannerModal
          open={showQrScannerModal}
          onClose={() => setShowQrScannerModal(false)}
          onDecoded={(decoded) => {
            setShowQrScannerModal(false);
            setQrAutoDownloaded(false);
            setQrScannedDemand(decoded);
          }}
        />
      )}

      {qrScannedDemand && (
        <QrScannedLandingModal
          decoded={qrScannedDemand}
          autoTriggered={qrAutoDownloaded}
          currentDockStage={demandMeta[qrScannedDemand.matrix.demandId]?.dockStage}
          onUpdateDockStage={(demandId, stage) => {
            handleUpdateLogisticsMeta(demandId, {
              dockStage: stage,
              stageUpdatedAt: new Date().toISOString(),
            });
            pushToast(
              'success',
              `Dock Stage → ${stage}`,
              `Demand ${demandId} updated to stage ${stage}.`
            );
          }}
          onDownloadAgain={() => {
            void exportSingleMatrixExcel(
              qrScannedDemand.matrix,
              [],
              'demand_view',
              [],
              qrScannedDemand.logisticsMeta,
              defaultBagWeightKg,
              includeQrInExcel
            );
          }}
          onLoadIntoDemandView={() => {
            setCurrentMatrix(qrScannedDemand.matrix);
            setActiveTab('demand_view');
            setQrScannedDemand(null);
            try {
              const cleanUrl = `${window.location.origin}${window.location.pathname}`;
              window.history.replaceState({}, '', cleanUrl);
            } catch {
              // Ignore
            }
          }}
          onDismiss={() => {
            setQrScannedDemand(null);
            try {
              const cleanUrl = `${window.location.origin}${window.location.pathname}`;
              window.history.replaceState({}, '', cleanUrl);
            } catch {
              // Ignore
            }
          }}
        />
      )}

      {showThemeModal && (
        <ThemeSettingsModal
          activeThemeId={appThemeId}
          defaultThemeId={defaultThemeId}
          tableDensity={tableDensity}
          onSelectTheme={handleSelectTheme}
          onSetDefaultTheme={handleSetDefaultTheme}
          onChangeDensity={handleChangeDensity}
          onClose={() => setShowThemeModal(false)}
        />
      )}

      {confirmPrompt && (
        <ConfirmDialogModal
          title={confirmPrompt.title}
          message={confirmPrompt.message}
          confirmLabel={confirmPrompt.confirmLabel}
          cancelLabel={confirmPrompt.cancelLabel}
          tone={confirmPrompt.tone}
          onConfirm={confirmPrompt.onConfirm}
          onCancel={() => {
            const cb = confirmPrompt.onCancel;
            setConfirmPrompt(null);
            if (cb) cb();
          }}
        />
      )}

      {/* Toast Notification Stack */}
      {toasts.length > 0 && (
        <div className="no-print fixed bottom-4 right-4 z-50 flex flex-col gap-2 max-w-sm w-full pointer-events-none">
          {toasts.map((t) => (
            <div
              key={t.id}
              className={`pointer-events-auto bg-white border rounded-lg shadow-lg px-4 py-3 flex items-start justify-between gap-3 text-xs ${
                t.type === 'error'
                  ? 'border-red-300 text-red-900'
                  : t.type === 'warning'
                  ? 'border-amber-300 text-amber-900'
                  : t.type === 'success'
                  ? 'border-emerald-300 text-slate-900'
                  : 'border-slate-300 text-slate-900'
              }`}
            >
              <div className="min-w-0">
                <div className="font-semibold">{t.title}</div>
                <div className="text-slate-600 mt-0.5 leading-relaxed">{t.message}</div>
              </div>
              <button
                type="button"
                aria-label="Dismiss notification"
                onClick={() => setToasts((prev) => prev.filter((item) => item.id !== t.id))}
                className="text-slate-400 hover:text-slate-700 shrink-0"
              >
                <X className="w-3.5 h-3.5" />
              </button>
            </div>
          ))}
        </div>
      )}
    </div>
  );
}

export default App;
