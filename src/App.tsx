import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { onAuthStateChanged, User } from 'firebase/auth';
import {
  AlertTriangle,
  Archive,
  BarChart3,
  BookMarked,
  BookOpen,
  Calculator,
  CheckCircle2,
  ClipboardList,
  Cloud,
  Code2,
  Command,
  Database,
  DatabaseBackup,
  Factory,
  FileCode2,
  FileSpreadsheet,
  FileText,
  Focus,
  FolderSync,
  History,
  IndianRupee,
  Keyboard,
  KeyRound,
  Layers,
  LayoutGrid,
  List,
  Maximize2,
  Menu,
  Minimize2,
  Monitor,
  Package,
  PackageCheck,
  Palette,
  PanelLeftClose,
  PanelLeftOpen,
  Pin,
  Printer,
  QrCode,
  Receipt,
  RefreshCw,
  RotateCcw,
  Route as RouteIcon,
  Scale,
  ScanLine,
  Search,
  ShieldAlert,
  ShieldCheck,
  SlidersHorizontal,
  Stamp,
  Star,
  Table2,
  Trash2,
  Truck,
  Undo2,
  Upload,
  UserCheck,
  Wrench,
  X,
} from 'lucide-react';
import {
  ArchiveBackupSnapshot,
  ArchiveRecord,
  BillingSkuRateEntry,
  BulkObdPairMatch,
  CleanedOrderRow,
  CloudWorkspaceInfo,
  DayCloseRecord,
  DemandLogisticsMeta,
  DemandMatrixData,
  DeskMode,
  DispatchActivityEntry,
  DispatchChannel,
  DockStageId,
  FgDeductionMode,
  FgDiffSummary,
  FgStockItem,
  GateQueueEntry,
  ManualDemandEntryPayload,
  MultiTruckBatchLine,
  MultiTruckPackPlan,
  PartyBillingDetailEntry,
  PartyRouteMasterEntry,
  PendingDiffSummary,
  PendingOrderBaselineItem,
  PendingUploadBatch,
  QuickPlanMode,
  RoutePlanLine,
  RowWiseDemandLine,
  SheetTabId,
  ShortNameAliases,
  ToastNotice,
  UndoActionSnapshot,
  VariantShortageInfo,
  VehicleDirectoryEntry,
  VehicleWarningEntry,
  WorkspaceBrandingConfig,
  WorkspaceOpsConfig,
} from './types/demand';
import { SAMPLE_PENDING_ORDERS } from './data/samplePendingOrders';
import {
  auth,
  changeCurrentUserPassword,
  isQuotaExceededFirestoreError,
  isTransientOfflineFirestoreError,
  refreshCurrentAuthUser,
  registerNewUserWithEmail,
  resendVerificationEmail,
  resumeFirestoreNetwork,
  sendForgotPasswordEmail,
  signInWithEmail,
  signInWithGoogle,
  signOutUser,
  updateCurrentUserDisplayName,
} from './firebase';
import {
  AppUserProfile,
  BOOTSTRAPPED_ADMIN_EMAIL,
  bootstrapUserWorkspace,
  clearCloudWriteQuotaPause,
  CloudSyncMode,
  computePendingOrdersDigest,
  fetchGlobalAuthPolicy,
  getCloudWritePausedUntilMs,
  hardResetCloudWorkspace,
  isCloudWritePaused,
  joinWorkspaceByCode,
  loadCloudSyncMode,
  pushWorkspaceStateToCloud,
  saveCloudSyncMode,
  saveGlobalAuthPolicy,
  subscribeToCloudWorkspace,
  syncSelfProfileDisplayName,
} from './utils/cloudSync';
import { COPIED_EVENT_NAME, CopiedNoticeDetail, copyTextToClipboard, uniqueNonEmpty } from './utils/clipboard';
import { extractDigits, nextUnusedColorCode, SHEET_TAB_COLORS } from './utils/colorEngine';
import {
  adjustCleanedAgainstSelectedArchive,
  analyzeSmartPendingReconcile,
  annotateMultiSalesOrders,
  appendManualExcelToMatrix,
  appendManualLinesToMatrix,
  appendPartiesToMatrix,
  assignSalesOrderLineItems,
  buildAllIndividualMatrices,
  buildAllMergedMatrix,
  buildDailyVehicleSummary,
  buildDemandMatrixFromArchiveIds,
  buildOrderPlanKey,
  buildProductTally,
  buildRemainingOpenBalance,
  buildSapPunchList,
  buildSapVl01nGridText,
  buildSapVl01nVbsScript,
  buildUniqueDemandId,
  computeMatrixVariantShortages,
  computeOverOpenQtyMap,
  ComputeRoutePlanResult,
  convertManualExcelToPendingRows,
  createDemandFromManualExcel,
  createDemandFromRouteLines,
  createManualDemand,
  deductArchivedFromCleaned,
  editMatrixProductColumn,
  enrichMatrixOrderMetadata,
  generateDemandInTypedSequence,
  getDemandMetaEntry,
  getDistinctDemandSummaries,
  isArchiveDeducted,
  localDateIso,
  matchesPartyTokenForPlanMode,
  normalizeArchiveRecords,
  normalizeDateIso,
  normalizeDemandMetaKey,
  normalizePlantCode,
  normalizeSkuKey,
  parseUnitWeightKg,
  pickHigherDemandStatus,
  reconcileCleanedDataForDeductedChange,
  routeMatches,
  syncManualEntryIntoPendingList,
  tokenizeInSequence,
} from './utils/demandEngine';
import {
  applyFairRationingToMatrix,
  buildEffectiveFgStock,
  buildFgDiffSummary,
  buildFullWorkspaceJsonPayload,
  buildMonthlyMisSummary,
  buildPendingBaseline,
  buildShiftHandoverText,
  buildWhatsAppDispatchSlip,
  computePendingDiff,
  createEmptyWorkspaceOpsConfig,
  DEFAULT_WORKSPACE_OPS_CONFIG,
  enrichVariantShortagesWithPipeline,
  fitAvailableFgFifoToMatrix,
  parseFullWorkspaceJsonPayload,
  reconcileSapBillingAgainstArchive,
} from './utils/opsEngine';
import {
  clearQuickInputAutoDraft,
  ensureAutoShortNameAliases,
  expandAliasTokensInInput,
  isDateLockedByDayClose,
  isHoldPlaceholderVehicle,
  loadDayCloseRecords,
  loadDismissedShortNameKeys,
  loadQuickInputAutoDraft,
  loadShortNameAliases,
  loadUndoSnapshots,
  loadVehicleWarnings,
  nextHoldPlaceholderVehicle,
  normalizeAliasCode,
  pushUndoSnapshotToList,
  removeUndoSnapshotFromList,
  saveDayCloseRecords,
  saveDismissedShortNameKeys,
  saveQuickInputAutoDraft,
  saveShortNameAliases,
  saveVehicleWarnings,
} from './utils/dispatchExtras';
import {
  exportBatchDemandsPdf,
  exportBatchThermalSlipsPdf,
} from './utils/shiftReportsPdf';
import { normalizeCustomBuilderConfig } from './utils/customBuilderEngine';
import {
  cleanPendingOrdersManual,
  downloadFgStockTemplate,
  downloadPendingOrderTemplate,
  exportArchiveBackupExcel,
  exportCleanedAndSummaryReportExcel,
  exportDispatchRegisterExcel,
  exportFullWorkbookExcel,
  exportMasterSheetExcel,
  exportMonthlyMisExcel,
  exportPartialMaterialsExcel,
  exportProductTallyExcel,
  exportRouteWisePlanExcel,
  exportRowWiseExcel,
  exportSapPunchExcel,
  exportSingleMatrixExcel,
  loadDedupePartialSoEnabled,
  loadSapColumnMapping,
  parseArchiveBackupFile,
  parseFgStockFile,
  parsePendingOrderFile,
  parseSapBillingReportFile,
  PendingCleanStats,
  SapColumnMappingProfile,
  SapHeaderMappingError,
  saveDedupePartialSoEnabled,
  saveSapColumnMapping,
} from './utils/excelIO';
import { QuickInputView } from './components/QuickInputView';
import { RoutePlannerView } from './components/RoutePlannerView';
import { FgPipelineAndOpsHub, OpsHubSubTab } from './components/FgPipelineAndOpsHub';
import { DemandHeaderEditPayload, DemandMatrixTable, DemandViewPage, InlineMatrixRowPatch } from './components/DemandMatrixView';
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
  ResetDataOptionsModal,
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
import { downloadDemandPdf, generateQrImageDataUrlSafe } from './utils/demandPdf';
import {
  buildDemandHideClassNames,
  DEMAND_PRINT_SETTINGS_EVENT,
  loadDemandPrintSettings,
} from './utils/demandPrintSettings';
import { ManualDemandModal } from './components/ManualDemandModal';
import {
  ManualExcelPlanSubmitPayload,
  ManualExcelUploadModal,
} from './components/ManualExcelUploadModal';
import { GlobalSearchModal } from './components/GlobalSearchModal';
import { QuickCopyButton } from './components/CopyableValue';
import { LoadingFloorView, FreightSettlementView } from './components/LoadingFloorAndFreightViews';
import { TruckLoadingSequenceView } from './components/TruckLoadingSequenceView';
import {
  SapBillingMismatchSyncItem,
  SapBillingReconcilerModal,
  WhatsAppOrderParserModal,
} from './components/SmartOpsModals';
import { MasterSheetView } from './components/MasterSheetView';
import { SelfBuilderView } from './components/SelfBuilderView';
import { SkippedOrdersModal } from './components/SkippedOrdersModal';
import { ThemeSettingsModal } from './components/ThemeSettingsModal';
import { ShortcutsHelpModal } from './components/ShortcutsHelpModal';
import { SupervisorPinModal, SupervisorPinVerifyRequest } from './components/SupervisorPinModal';
import { UserGuideModal } from './components/UserGuideModal';
import { downloadUserGuidePdf } from './utils/userGuidePdf';
import { BrandStampSignatureModal } from './components/BrandStampSignatureModal';
import { DeliveryBillingDocModal } from './components/DeliveryBillingDocModal';
import {
  loadBrandingLocalMirror,
  resolveBrandingConfig,
  saveBrandingLocalMirror,
} from './utils/documentBranding';
import { MatrixRowEditPayload, RowWiseLineEditPayload } from './components/EditDemandLineModal';
import {
  clearCopiedSalesOrders,
  getNextUncopiedFromStorage,
  markSalesOrderCopied,
  markSalesOrdersCopied,
} from './utils/soCopyTracker';
import { OfflineIndicator, PWAInstallButton } from './components/PWAInstallControls';
import { SoundControlsPopover } from './components/VisualEffects';
import { classifyToastSound, loadSoundSettings, playSoundFx, saveSoundSettings, speakAlert } from './utils/soundFx';
import { OfflinePortableModal } from './components/OfflinePortableModal';
import { WatchFolderModal } from './components/WatchFolderModal';
import { SapCleanSummaryModal, SapSummaryModalTab } from './components/SapCleanSummaryModal';
import { SpotlightActionItem, SpotlightCommandModal } from './components/SpotlightCommandModal';
import { TruckBalancerModal } from './components/TruckBalancerModal';
import { PartyHistoryDrawer, PartyHistoryTarget } from './components/PartyHistoryDrawer';
import { FloatingCalculatorWidget } from './components/FloatingCalculatorWidget';
import { FloatingSapPunchStrip } from './components/FloatingSapPunchStrip';
import { ThermalTicketModal } from './components/ThermalTicketModal';
import {
  AdminConsoleModal,
  AppHealthSnapshot,
  AuthAccountModal,
  AuthModalTab,
} from './components/AuthAccountModal';
import {
  exportExactOfflineHtmlApp,
  exportPortableExeBuilderKit,
  exportWindowsPortableLauncherKit,
} from './utils/offlineHtmlExporter';
import {
  buildWatchFileSignature,
  classifyWatchedSpreadsheet,
  clearProcessedWatchSignatures,
  clearProcessedWatchSignaturesByType,
  computeFastContentHash,
  CURRENT_WATCH_CONFIG_VERSION,
  detectWatchBackend,
  ensureBrowserDirPermission,
  FileSystemDirectoryHandleLike,
  filterEntriesMatchingModeKeywords,
  getWatchProcessedHash,
  getWatchProcessedKind,
  getWatchProcessedName,
  isWatchFileStable,
  loadBrowserDirHandleFromIdb,
  loadProcessedWatchSignatures,
  loadWatchFolderConfig,
  loadWatchSyncLogs,
  parseWhitelistCsv,
  readWatchedEntryAsFile,
  saveBrowserDirHandleToIdb,
  saveProcessedWatchSignatures,
  saveWatchFolderConfig,
  saveWatchSyncLogs,
  scanElectronOrBrowserFolder,
  WatchDetectedFileType,
  WatchFolderConfig,
  WatchSyncLogEntry,
} from './utils/watchFolderSync';
import {
  ACTUAL_NATIVE_DISPLAY_SIZE,
  applyThemeToDocument,
  AppThemeId,
  DisplaySizeSettings,
  getInitialActiveThemeId,
  getInitialDisplaySize,
  getInitialTableDensity,
  getSavedDefaultDisplaySize,
  getSavedDefaultThemeId,
  getThemeDefinition,
  loadThemeSchedule,
  normalizeDisplaySizeSettings,
  resolveScheduledThemeId,
  saveActiveThemeId,
  saveDefaultDisplaySize,
  saveDefaultThemeId,
  saveDisplaySize,
  saveTableDensity,
  saveThemeSchedule,
  SubWindowSizeMode,
  TableDensityMode,
  ThemeScheduleSettings,
  WorkspaceWidthMode,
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
  fgDiff: 'gaadidispatch_v21_fg_diff',
  showQrOnDemands: 'gaadidispatch_v17_show_qr_on_demands',
  includeQrInExcel: 'gaadidispatch_v17_include_qr_in_excel',
  deskMode: 'gaadidispatch_v17_desk_mode',
  requireLoginOnStartup: 'gaadidispatch_require_login_v1',
  pinnedTabs: 'gaadidispatch_v21_pinned_tabs',
  pendingBatches: 'gaadidispatch_v22_pending_batches',
  activePendingBatchId: 'gaadidispatch_v22_active_pending_batch_id',
  demoDismissed: 'gaadidispatch_demo_dismissed_v1',
  resetWatermark: 'gaadidispatch_local_reset_watermark_v1',
  watchResetCutoff: 'gaadidispatch_watch_reset_cutoff_v1',
};

type LocalResetScope = 'pending' | 'pending_archive' | 'fg' | 'hard';
interface LocalResetWatermark {
  atMs: number;
  scope?: LocalResetScope;
  pendingAtMs?: number;
  archiveAtMs?: number;
  fgAtMs?: number;
  hardMetaAtMs?: number;
}

function loadLocalResetWatermark(): LocalResetWatermark | null {
  try {
    const raw = localStorage.getItem(STORAGE_KEYS.resetWatermark);
    if (!raw) return null;
    const parsed = JSON.parse(raw) as Partial<LocalResetWatermark>;
    if (!parsed || typeof parsed.atMs !== 'number') return null;
    const legacyScope = parsed.scope;
    const pendingAtMs =
      typeof parsed.pendingAtMs === 'number'
        ? parsed.pendingAtMs
        : legacyScope === 'pending' || legacyScope === 'pending_archive' || legacyScope === 'hard'
        ? parsed.atMs
        : undefined;
    const archiveAtMs =
      typeof parsed.archiveAtMs === 'number'
        ? parsed.archiveAtMs
        : legacyScope === 'pending_archive' || legacyScope === 'hard'
        ? parsed.atMs
        : undefined;
    const fgAtMs =
      typeof parsed.fgAtMs === 'number'
        ? parsed.fgAtMs
        : legacyScope === 'fg' || legacyScope === 'hard'
        ? parsed.atMs
        : undefined;
    const hardMetaAtMs =
      typeof parsed.hardMetaAtMs === 'number'
        ? parsed.hardMetaAtMs
        : legacyScope === 'hard'
        ? parsed.atMs
        : undefined;
    if (!pendingAtMs && !archiveAtMs && !fgAtMs && !hardMetaAtMs) return null;
    return {
      atMs: parsed.atMs,
      pendingAtMs,
      archiveAtMs,
      fgAtMs,
      hardMetaAtMs,
    };
  } catch {
    // ignore storage errors
  }
  return null;
}

function saveLocalResetWatermark(scope: LocalResetScope): void {
  try {
    const now = Date.now();
    const prev = loadLocalResetWatermark();
    const payload: LocalResetWatermark = {
      atMs: now,
      pendingAtMs:
        scope === 'pending' || scope === 'pending_archive' || scope === 'hard'
          ? now
          : prev?.pendingAtMs,
      archiveAtMs:
        scope === 'pending_archive' || scope === 'hard' ? now : prev?.archiveAtMs,
      fgAtMs: scope === 'fg' || scope === 'hard' ? now : prev?.fgAtMs,
      hardMetaAtMs: scope === 'hard' ? now : prev?.hardMetaAtMs,
    };
    localStorage.setItem(STORAGE_KEYS.resetWatermark, JSON.stringify(payload));
  } catch {
    // ignore storage errors
  }
}

function clearLocalResetWatermark(slice: 'all' | 'pending' | 'fg' = 'all'): void {
  try {
    if (slice === 'all') {
      localStorage.removeItem(STORAGE_KEYS.resetWatermark);
      return;
    }
    const prev = loadLocalResetWatermark();
    if (!prev) return;
    const next: LocalResetWatermark = {
      atMs: prev.atMs,
      pendingAtMs: slice === 'pending' ? undefined : prev.pendingAtMs,
      archiveAtMs: prev.archiveAtMs,
      fgAtMs: slice === 'fg' ? undefined : prev.fgAtMs,
      hardMetaAtMs: prev.hardMetaAtMs,
    };
    if (!next.pendingAtMs && !next.archiveAtMs && !next.fgAtMs && !next.hardMetaAtMs) {
      localStorage.removeItem(STORAGE_KEYS.resetWatermark);
    } else {
      localStorage.setItem(STORAGE_KEYS.resetWatermark, JSON.stringify(next));
    }
  } catch {
    // ignore storage errors
  }
}

interface WatchResetCutoff {
  pendingBeforeMs?: number;
  fgBeforeMs?: number;
}

function loadWatchResetCutoff(): WatchResetCutoff | null {
  try {
    const raw = localStorage.getItem(STORAGE_KEYS.watchResetCutoff);
    if (!raw) return null;
    const parsed = JSON.parse(raw) as WatchResetCutoff;
    if (
      parsed &&
      (typeof parsed.pendingBeforeMs === 'number' || typeof parsed.fgBeforeMs === 'number')
    ) {
      return parsed;
    }
  } catch {
    // ignore storage errors
  }
  return null;
}

function saveWatchResetCutoff(patch: { pending?: boolean; fg?: boolean }): void {
  try {
    const now = Date.now();
    const prev = loadWatchResetCutoff() || {};
    const next: WatchResetCutoff = {
      pendingBeforeMs: patch.pending ? now : prev.pendingBeforeMs,
      fgBeforeMs: patch.fg ? now : prev.fgBeforeMs,
    };
    if (!next.pendingBeforeMs && !next.fgBeforeMs) {
      localStorage.removeItem(STORAGE_KEYS.watchResetCutoff);
    } else {
      localStorage.setItem(STORAGE_KEYS.watchResetCutoff, JSON.stringify(next));
    }
  } catch {
    // ignore storage errors
  }
}

function clearWatchResetCutoff(slice: 'all' | 'pending' | 'fg' = 'all'): void {
  try {
    if (slice === 'all') {
      localStorage.removeItem(STORAGE_KEYS.watchResetCutoff);
      return;
    }
    const prev = loadWatchResetCutoff();
    if (!prev) return;
    const next: WatchResetCutoff = {
      pendingBeforeMs: slice === 'pending' ? undefined : prev.pendingBeforeMs,
      fgBeforeMs: slice === 'fg' ? undefined : prev.fgBeforeMs,
    };
    if (!next.pendingBeforeMs && !next.fgBeforeMs) {
      localStorage.removeItem(STORAGE_KEYS.watchResetCutoff);
    } else {
      localStorage.setItem(STORAGE_KEYS.watchResetCutoff, JSON.stringify(next));
    }
  } catch {
    // ignore storage errors
  }
}

function isDemoDismissedLocally(): boolean {
  try {
    return localStorage.getItem(STORAGE_KEYS.demoDismissed) === '1';
  } catch {
    return false;
  }
}

function markDemoDismissedLocally(): void {
  try {
    localStorage.setItem(STORAGE_KEYS.demoDismissed, '1');
  } catch {
    // ignore storage errors
  }
}

function readStorage<T>(key: string, fallback: T): T {
  try {
    const raw = localStorage.getItem(key);
    if (!raw) return fallback;
    return JSON.parse(raw) as T;
  } catch {
    return fallback;
  }
}

const DEFAULT_QUICK_FREIGHT_MODE_KEY = 'gd_default_quick_freight_mode';
const RECENT_QUICK_FREIGHT_PRESETS_KEY = 'gd_recent_quick_freight_presets';

export interface QuickFreightPreset {
  mode: 'FIXED' | 'PER_BAG' | 'PER_MT';
  rate: number;
}

function loadDefaultQuickFreightMode(): '' | 'FIXED' | 'PER_BAG' | 'PER_MT' {
  try {
    const raw = (localStorage.getItem(DEFAULT_QUICK_FREIGHT_MODE_KEY) || '').trim().toUpperCase();
    if (raw === 'PER_BAG' || raw === 'PER_MT' || raw === 'FIXED') return raw;
    return '';
  } catch {
    return '';
  }
}

function saveDefaultQuickFreightMode(mode: '' | 'FIXED' | 'PER_BAG' | 'PER_MT'): void {
  try {
    if (!mode) {
      localStorage.removeItem(DEFAULT_QUICK_FREIGHT_MODE_KEY);
    } else {
      localStorage.setItem(DEFAULT_QUICK_FREIGHT_MODE_KEY, mode);
    }
  } catch {
    // ignore storage errors
  }
}

function loadRecentQuickFreightPresets(): QuickFreightPreset[] {
  try {
    const raw = localStorage.getItem(RECENT_QUICK_FREIGHT_PRESETS_KEY);
    if (!raw) return [];
    const parsed = JSON.parse(raw);
    if (!Array.isArray(parsed)) return [];
    return parsed
      .filter(
        (item): item is QuickFreightPreset =>
          Boolean(item) &&
          (item.mode === 'PER_BAG' || item.mode === 'PER_MT' || item.mode === 'FIXED') &&
          Number(item.rate) > 0
      )
      .slice(0, 4);
  } catch {
    return [];
  }
}

function saveRecentQuickFreightPreset(
  prev: QuickFreightPreset[],
  mode: 'FIXED' | 'PER_BAG' | 'PER_MT',
  rate: number
): QuickFreightPreset[] {
  const cleanRate = Math.round(rate * 100) / 100;
  if (!(cleanRate > 0)) return prev;
  const next = [
    { mode, rate: cleanRate },
    ...prev.filter((p) => !(p.mode === mode && p.rate === cleanRate)),
  ].slice(0, 4);
  try {
    localStorage.setItem(RECENT_QUICK_FREIGHT_PRESETS_KEY, JSON.stringify(next));
  } catch {
    // ignore storage errors
  }
  return next;
}

function removeRecentQuickFreightPreset(
  prev: QuickFreightPreset[],
  idx: number
): QuickFreightPreset[] {
  const next = prev.filter((_, i) => i !== idx);
  try {
    localStorage.setItem(RECENT_QUICK_FREIGHT_PRESETS_KEY, JSON.stringify(next));
  } catch {
    // ignore storage errors
  }
  return next;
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
  shortcut: string;
  icon: React.ComponentType<{ className?: string }>;
}> = [
  { id: 'quick_input', label: 'Quick Input', sheetCode: 'Quick_Input', shortcut: 'Alt+1', icon: LayoutGrid },
  { id: 'route_planner', label: 'Route Plan & FG', sheetCode: 'Route_Wise_Plan', shortcut: 'Alt+2', icon: RouteIcon },
  { id: 'fg_pipeline', label: 'FG Pipeline & Ops', sheetCode: 'FG_Pipeline_Ops', shortcut: 'Alt+3', icon: Factory },
  { id: 'demand_view', label: 'Demand View', sheetCode: 'Demand_View', shortcut: 'Alt+4', icon: Table2 },
  { id: 'row_wise', label: 'Row-Wise Demand', sheetCode: 'Demand_Row_Wise', shortcut: 'Alt+5', icon: List },
  { id: 'all_merged', label: 'All Merged', sheetCode: 'All_Demands_Merged', shortcut: 'Alt+⇧+G', icon: Layers },
  { id: 'all_individual', label: 'All Individual', sheetCode: 'All_Demands_Individual', shortcut: 'Alt+⇧+I', icon: Layers },
  { id: 'sap_punch', label: 'SAP Punch List', sheetCode: 'OBD_Punch_Sheet', shortcut: 'Alt+6', icon: ClipboardList },
  { id: 'product_tally', label: 'Product Tally', sheetCode: 'Product_Tally', shortcut: 'Alt+⇧+P', icon: Package },
  { id: 'partial_materials', label: 'Partial Materials', sheetCode: 'Partial_Reduced_Materials', shortcut: 'Alt+⇧+M', icon: AlertTriangle },
  { id: 'dispatch_register', label: 'Dispatch Register', sheetCode: 'Dispatch_Register', shortcut: 'Alt+⇧+D', icon: BarChart3 },
  { id: 'loading_floor', label: 'Loading Floor', sheetCode: 'Loading_Floor_Guard', shortcut: 'Alt+9', icon: PackageCheck },
  { id: 'loading_sequence', label: 'Bay Sequence Planner', sheetCode: 'Loading_Sequence', shortcut: 'Ctrl+Alt+J', icon: Layers },
  { id: 'freight_ledger', label: 'Freight & Billing', sheetCode: 'Freight_Settlement', shortcut: 'Alt+0', icon: IndianRupee },
  { id: 'master_sheet', label: 'Master Sheet (Veh/DR)', sheetCode: 'Master_Sheet', shortcut: 'Ctrl+Alt+V', icon: BookMarked },
  { id: 'self_builder', label: 'Self-Builder Studio', sheetCode: 'Self_Builder_Studio', shortcut: 'Ctrl+Alt+U', icon: Wrench },
  { id: 'demand_archive', label: 'Demand Archive', sheetCode: 'Demand_Archive', shortcut: 'Alt+7', icon: Archive },
  { id: 'daily_summary', label: 'Daily Summary', sheetCode: 'Daily_Vehicle_Summary', shortcut: 'Alt+Y', icon: Truck },
  { id: 'remaining_balance', label: 'Remaining Balance', sheetCode: 'Remaining_Open_Balance', shortcut: 'Alt+R', icon: Scale },
  { id: 'cleaned_data', label: 'Pending Orders', sheetCode: 'Cleaned_Data', shortcut: 'Alt+8', icon: Database },
];

const DESK_MODE_TABS: Record<DeskMode, SheetTabId[] | null> = {
  BILLING: null,
  GODOWN: [
    'loading_floor',
    'loading_sequence',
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
    'loading_sequence',
    'demand_view',
    'all_individual',
    'freight_ledger',
    'master_sheet',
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

  // Software Theme, Density, Day/Night Schedule & Display Size Preferences
  const [appThemeId, setAppThemeId] = useState<AppThemeId>(() => getInitialActiveThemeId());
  const [defaultThemeId, setDefaultThemeId] = useState<AppThemeId>(() => getSavedDefaultThemeId());
  const [themeSchedule, setThemeSchedule] = useState<ThemeScheduleSettings>(() =>
    loadThemeSchedule()
  );
  const [tableDensity, setTableDensity] = useState<TableDensityMode>(() =>
    getInitialTableDensity()
  );
  const [displaySize, setDisplaySize] = useState<DisplaySizeSettings>(() =>
    getInitialDisplaySize()
  );
  const [defaultDisplaySize, setDefaultDisplaySize] = useState<DisplaySizeSettings>(() =>
    getSavedDefaultDisplaySize()
  );
  const [showThemeModal, setShowThemeModal] = useState(false);
  const [showSizePopover, setShowSizePopover] = useState(false);
  const sizePopoverRef = useRef<HTMLDivElement | null>(null);
  const [showUndoPopover, setShowUndoPopover] = useState(false);
  const undoPopoverRef = useRef<HTMLDivElement | null>(null);

  // Focus / Clean Workspace Mode & Custom Quick-Pin Bar
  const [focusMode, setFocusMode] = useState(false);
  const [pinnedTabs, setPinnedTabs] = useState<SheetTabId[]>(() => {
    const fallback: SheetTabId[] = [
      'quick_input',
      'route_planner',
      'fg_pipeline',
      'demand_view',
      'master_sheet',
      'sap_punch',
      'demand_archive',
    ];
    try {
      const raw = localStorage.getItem(STORAGE_KEYS.pinnedTabs);
      if (!raw) return fallback;
      const parsed = JSON.parse(raw) as unknown[];
      const validIds = new Set(SHEET_NAV_ITEMS.map((item) => item.id));
      const clean = parsed.filter(
        (id): id is SheetTabId => typeof id === 'string' && validIds.has(id as SheetTabId)
      );
      return clean.length > 0 ? clean.slice(0, 8) : fallback;
    } catch {
      return fallback;
    }
  });

  useEffect(() => {
    try {
      localStorage.setItem(STORAGE_KEYS.pinnedTabs, JSON.stringify(pinnedTabs));
    } catch {
      // Ignore storage error
    }
  }, [pinnedTabs]);

  useEffect(() => {
    if (!themeSchedule.enabled) return;
    const applyScheduled = () => {
      const target = resolveScheduledThemeId(themeSchedule, new Date());
      setAppThemeId((prev) => {
        if (prev !== target) saveActiveThemeId(target);
        return target;
      });
    };
    applyScheduled();
    const timer = window.setInterval(applyScheduled, 60000);
    return () => window.clearInterval(timer);
  }, [themeSchedule]);

  useEffect(() => {
    applyThemeToDocument(appThemeId, tableDensity, displaySize);
  }, [appThemeId, tableDensity, displaySize]);

  useEffect(() => {
    if (!showSizePopover && !showUndoPopover) return;
    const onOutside = (ev: MouseEvent) => {
      if (showSizePopover && sizePopoverRef.current && !sizePopoverRef.current.contains(ev.target as Node)) {
        setShowSizePopover(false);
      }
      if (showUndoPopover && undoPopoverRef.current && !undoPopoverRef.current.contains(ev.target as Node)) {
        setShowUndoPopover(false);
      }
    };
    window.addEventListener('mousedown', onOutside);
    return () => window.removeEventListener('mousedown', onOutside);
  }, [showSizePopover, showUndoPopover]);

  // Core workbook state persisted in localStorage
  const [cleanedData, setCleanedData] = useState<CleanedOrderRow[]>(() => {
    let hasStoredCleaned = false;
    try {
      hasStoredCleaned =
        localStorage.getItem(STORAGE_KEYS.cleaned) !== null ||
        isDemoDismissedLocally() ||
        loadLocalResetWatermark() !== null;
    } catch {
      hasStoredCleaned = false;
    }
    const fallback = hasStoredCleaned ? [] : SAMPLE_PENDING_ORDERS;
    return assignSalesOrderLineItems(readStorage<CleanedOrderRow[]>(STORAGE_KEYS.cleaned, fallback));
  });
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
  const [opsConfig, setOpsConfig] = useState<WorkspaceOpsConfig>(() => {
    const stored = readStorage<Partial<WorkspaceOpsConfig>>(
      STORAGE_KEYS.opsConfig,
      DEFAULT_WORKSPACE_OPS_CONFIG
    );
    const mirror = loadBrandingLocalMirror();
    return {
      ...createEmptyWorkspaceOpsConfig(),
      ...stored,
      branding: stored.branding || mirror || undefined,
      customBuilder: normalizeCustomBuilderConfig(stored.customBuilder),
    };
  });
  const [pendingDiff, setPendingDiff] = useState<PendingDiffSummary | null>(() =>
    readStorage<PendingDiffSummary | null>(STORAGE_KEYS.pendingDiff, null)
  );
  const [fgDiff, setFgDiff] = useState<FgDiffSummary | null>(() =>
    readStorage<FgDiffSummary | null>(STORAGE_KEYS.fgDiff, null)
  );
  const [pendingBatches, setPendingBatches] = useState<PendingUploadBatch[]>(() =>
    readStorage<PendingUploadBatch[]>(STORAGE_KEYS.pendingBatches, [])
  );
  const [activePendingBatchId, setActivePendingBatchId] = useState<string>(() => {
    try {
      return localStorage.getItem(STORAGE_KEYS.activePendingBatchId) || '';
    } catch {
      return '';
    }
  });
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

  const activeBranding = useMemo(() => resolveBrandingConfig(opsConfig), [opsConfig]);
  const appBrandTitle = activeBranding.appName;

  useEffect(() => {
    if (typeof document !== 'undefined') {
      document.title = `${appBrandTitle} — Dispatch & Demand Management`;
    }
  }, [appBrandTitle]);

  const handleSaveBranding = useCallback((nextBranding: WorkspaceBrandingConfig) => {
    saveBrandingLocalMirror(nextBranding);
    setOpsConfig((prev) => {
      const nextOps: WorkspaceOpsConfig = { ...prev, branding: nextBranding };
      try {
        localStorage.setItem(STORAGE_KEYS.opsConfig, JSON.stringify(nextOps));
      } catch {
        // ignore storage quota errors
      }
      return nextOps;
    });
  }, []);

  const handleSaveBillingSkuRates = useCallback(
    (nextRates: Record<string, BillingSkuRateEntry>) => {
      setOpsConfig((prev) => {
        const nextOps: WorkspaceOpsConfig = { ...prev, billingSkuRates: nextRates };
        try {
          localStorage.setItem(STORAGE_KEYS.opsConfig, JSON.stringify(nextOps));
        } catch {
          // ignore storage quota errors
        }
        return nextOps;
      });
    },
    []
  );

  const handleSavePartyBillingDetails = useCallback(
    (nextDetails: Record<string, PartyBillingDetailEntry>) => {
      setOpsConfig((prev) => {
        const nextOps: WorkspaceOpsConfig = { ...prev, partyBillingDetails: nextDetails };
        try {
          localStorage.setItem(STORAGE_KEYS.opsConfig, JSON.stringify(nextOps));
        } catch {
          // ignore storage quota errors
        }
        return nextOps;
      });
    },
    []
  );

  const handleAdvanceDocSequence = useCallback(
    (docKind: 'DELIVERY_CHALLAN' | 'TAX_INVOICE', count = 1) => {
      const step = Math.max(1, Math.floor(count || 1));
      setOpsConfig((prev) => {
        const cur = resolveBrandingConfig(prev);
        const nextBranding: WorkspaceBrandingConfig =
          docKind === 'DELIVERY_CHALLAN'
            ? { ...cur, nextChallanSeq: cur.nextChallanSeq + step }
            : { ...cur, nextInvoiceSeq: cur.nextInvoiceSeq + step };
        saveBrandingLocalMirror(nextBranding);
        const nextOps: WorkspaceOpsConfig = { ...prev, branding: nextBranding };
        try {
          localStorage.setItem(STORAGE_KEYS.opsConfig, JSON.stringify(nextOps));
        } catch {
          // ignore storage quota errors
        }
        return nextOps;
      });
    },
    []
  );

  // Firebase Auth, Role & Multi-PC Live Cloud Sync state
  const [firebaseUser, setFirebaseUser] = useState<User | null>(null);
  const [userProfile, setUserProfile] = useState<AppUserProfile | null>(null);
  const [authInitialized, setAuthInitialized] = useState(false);
  const [authPolicyLoaded, setAuthPolicyLoaded] = useState<boolean>(
    () => typeof window !== 'undefined' && window.location.protocol === 'file:'
  );
  const [authPolicySaving, setAuthPolicySaving] = useState(false);
  const [cloudWorkspace, setCloudWorkspace] = useState<CloudWorkspaceInfo | null>(null);
  const [syncBusy, setSyncBusy] = useState(false);
  const [showCloudModal, setShowCloudModal] = useState(false);
  const [showAuthModal, setShowAuthModal] = useState(false);
  const [authModalTab, setAuthModalTab] = useState<AuthModalTab>('login');
  const [showAdminModal, setShowAdminModal] = useState(false);
  const [requireLoginOnStartup, setRequireLoginOnStartup] = useState<boolean>(() => {
    try {
      return localStorage.getItem(STORAGE_KEYS.requireLoginOnStartup) === '1';
    } catch {
      return false;
    }
  });
  const globalAuthPolicyRef = useRef<boolean | null>(null);
  const shardCountsRef = useRef<{ pending: number; archive: number }>({ pending: 0, archive: 0 });
  const isApplyingRemoteRef = useRef(false);
  const remoteApplyTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null);
  const cloudReadyRef = useRef(false);
  const lastCloudDigestRef = useRef('');
  const lastPushedCoreDigestRef = useRef('');
  const lastPushedPendingDigestRef = useRef('');
  const lastPendingSyncPushAtRef = useRef(0);
  const lastWorkspaceServerUpdatedMsRef = useRef(0);
  const [cloudSyncMode, setCloudSyncMode] = useState<CloudSyncMode>(() => loadCloudSyncMode());
  const [cloudQuotaPausedUntilMs, setCloudQuotaPausedUntilMs] = useState<number>(() =>
    getCloudWritePausedUntilMs()
  );
  const quotaToastShownRef = useRef(false);

  const markApplyingRemote = useCallback((durationMs = 250) => {
    isApplyingRemoteRef.current = true;
    if (remoteApplyTimerRef.current) {
      clearTimeout(remoteApplyTimerRef.current);
    }
    remoteApplyTimerRef.current = setTimeout(() => {
      isApplyingRemoteRef.current = false;
      remoteApplyTimerRef.current = null;
    }, durationMs);
  }, []);

  useEffect(() => {
    return () => {
      if (remoteApplyTimerRef.current) {
        clearTimeout(remoteApplyTimerRef.current);
      }
    };
  }, []);

  // Quick Input form state
  const [vehicleNo, setVehicleNo] = useState('');
  const [rawParties, setRawParties] = useState('');
  const [routeFilter, setRouteFilter] = useState('');
  const [planMode, setPlanMode] = useState<QuickPlanMode>('ALL');
  const [quickPosCode, setQuickPosCode] = useState('');
  const [selectedOrderDates, setSelectedOrderDates] = useState<string[]>([]);
  const [defaultQuickFreightMode, setDefaultQuickFreightMode] = useState<
    '' | 'FIXED' | 'PER_BAG' | 'PER_MT'
  >(() => loadDefaultQuickFreightMode());
  const [quickFreightMode, setQuickFreightMode] = useState<'' | 'FIXED' | 'PER_BAG' | 'PER_MT'>(
    () => loadDefaultQuickFreightMode()
  );
  const [quickFreightRate, setQuickFreightRate] = useState('');
  const [recentQuickFreightPresets, setRecentQuickFreightPresets] = useState<QuickFreightPreset[]>(
    () => loadRecentQuickFreightPresets()
  );
  const [lastUnmatchedTokens, setLastUnmatchedTokens] = useState<string[]>([]);
  const [shortNameAliases, setShortNameAliases] = useState<ShortNameAliases>(() =>
    loadShortNameAliases()
  );
  const dismissedShortNamesRef = useRef(loadDismissedShortNameKeys());
  const [allIndBatchPdfBusy, setAllIndBatchPdfBusy] = useState(false);
  const [vehicleWarnings, setVehicleWarnings] = useState<Record<string, VehicleWarningEntry>>(
    () => loadVehicleWarnings()
  );
  const [dayCloseRecords, setDayCloseRecords] = useState<Record<string, DayCloseRecord>>(() =>
    loadDayCloseRecords()
  );
  const dayCloseRecordsRef = useRef<Record<string, DayCloseRecord>>(dayCloseRecords);
  dayCloseRecordsRef.current = dayCloseRecords;
  const [undoSnapshots, setUndoSnapshots] = useState<UndoActionSnapshot[]>(() =>
    loadUndoSnapshots()
  );
  const [restoredAutoDraftAt, setRestoredAutoDraftAt] = useState<string | null>(null);
  const autoDraftHydratedRef = useRef(false);

  // A. Auto-Draft restore on initial load
  useEffect(() => {
    if (autoDraftHydratedRef.current) return;
    autoDraftHydratedRef.current = true;
    const draft = loadQuickInputAutoDraft();
    if (!draft) return;
    if (!vehicleNo && !rawParties && !quickPosCode && !quickFreightRate) {
      setVehicleNo(draft.vehicleNo || '');
      setRawParties(draft.rawParties || '');
      setRouteFilter(draft.routeFilter || '');
      setPlanMode(draft.planMode || 'ALL');
      setQuickPosCode(draft.posCode || '');
      setSelectedOrderDates(Array.isArray(draft.selectedOrderDates) ? draft.selectedOrderDates : []);
      setQuickFreightMode(draft.quickFreightMode || loadDefaultQuickFreightMode());
      setQuickFreightRate(draft.quickFreightRate || '');
      setRestoredAutoDraftAt(draft.savedAtIso);
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  // A. Debounced Quick Input Auto-Draft save
  useEffect(() => {
    if (!autoDraftHydratedRef.current) return;
    const timer = window.setTimeout(() => {
      saveQuickInputAutoDraft({
        vehicleNo,
        rawParties,
        routeFilter,
        planMode,
        posCode: quickPosCode,
        selectedOrderDates,
        quickFreightMode,
        quickFreightRate,
        savedAtIso: new Date().toISOString(),
      });
    }, 350);
    return () => window.clearTimeout(timer);
  }, [
    vehicleNo,
    rawParties,
    routeFilter,
    planMode,
    quickPosCode,
    selectedOrderDates,
    quickFreightMode,
    quickFreightRate,
  ]);

  // Active Demand_View matrix & dirty state
  const [currentMatrix, setCurrentMatrix] = useState<DemandMatrixData | null>(() => {
    const savedArch = readStorage<ArchiveRecord[]>(STORAGE_KEYS.archive, []);
    const summaries = getDistinctDemandSummaries(savedArch);
    if (summaries.length === 0) return null;
    const latest = summaries[summaries.length - 1];
    const mat = buildDemandMatrixFromArchiveIds(savedArch, [latest.demandId]);
    if (!mat) return null;
    let hasStoredCleaned = false;
    try {
      hasStoredCleaned =
        localStorage.getItem(STORAGE_KEYS.cleaned) !== null ||
        isDemoDismissedLocally() ||
        loadLocalResetWatermark() !== null;
    } catch {
      hasStoredCleaned = false;
    }
    const savedCleaned = assignSalesOrderLineItems(
      readStorage<CleanedOrderRow[]>(STORAGE_KEYS.cleaned, hasStoredCleaned ? [] : SAMPLE_PENDING_ORDERS)
    );
    return enrichMatrixOrderMetadata(mat, savedCleaned, savedArch);
  });
  const [baselineMatrix, setBaselineMatrix] = useState<DemandMatrixData | null>(() => currentMatrix);
  useEffect(() => {
    if (!currentMatrix || currentMatrix.isMultiDemand) {
      setBaselineMatrix((prev) => (prev !== null ? null : prev));
      return;
    }
    setBaselineMatrix((prev) => {
      if (!prev || prev.demandId !== currentMatrix.demandId) {
        return currentMatrix;
      }
      return prev;
    });
  }, [currentMatrix?.demandId, currentMatrix?.isMultiDemand]);

  const [demandHideClasses, setDemandHideClasses] = useState<string>(() =>
    buildDemandHideClassNames(loadDemandPrintSettings())
  );
  useEffect(() => {
    const syncHideClasses = () =>
      setDemandHideClasses(buildDemandHideClassNames(loadDemandPrintSettings()));
    window.addEventListener(DEMAND_PRINT_SETTINGS_EVENT, syncHideClasses);
    return () => window.removeEventListener(DEMAND_PRINT_SETTINGS_EVENT, syncHideClasses);
  }, []);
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
  const pendingBatchesRef = useRef<PendingUploadBatch[]>(pendingBatches);
  pendingBatchesRef.current = pendingBatches;
  const activePendingBatchIdRef = useRef<string>(activePendingBatchId);
  activePendingBatchIdRef.current = activePendingBatchId;

  const tagArchiveRecordsWithBatch = useCallback((records: ArchiveRecord[]): ArchiveRecord[] => {
    const activeId = activePendingBatchIdRef.current;
    if (!activeId) return records;
    const batch = pendingBatchesRef.current.find((b) => b.batchId === activeId);
    if (!batch) return records;
    const label = `Upload #${batch.batchSeq} · ${batch.fileName}`;
    return records.map((rec) =>
      rec.pendingBatchId
        ? rec
        : {
            ...rec,
            pendingBatchId: batch.batchId,
            pendingBatchSeq: batch.batchSeq,
            pendingBatchLabel: label,
          }
    );
  }, []);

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
  const [showSkippedOrdersModal, setShowSkippedOrdersModal] = useState(false);
  const [showEodWizard, setShowEodWizard] = useState(false);
  const [showPendingDiffModal, setShowPendingDiffModal] = useState(false);
  const [showShortcutsModal, setShowShortcutsModal] = useState(false);
  const [showUserGuideModal, setShowUserGuideModal] = useState(false);
  const [showSpotlight, setShowSpotlight] = useState(false);
  const [showTruckBalancer, setShowTruckBalancer] = useState(false);
  const [partyHistoryTarget, setPartyHistoryTarget] = useState<PartyHistoryTarget | null>(null);
  const [showCalcWidget, setShowCalcWidget] = useState(false);
  const [showSapStrip, setShowSapStrip] = useState(false);
  const [showThermalModal, setShowThermalModal] = useState(false);
  const [showBrandStampModal, setShowBrandStampModal] = useState(false);
  const [showDeliveryBillingModal, setShowDeliveryBillingModal] = useState(false);
  const [showOfflinePortableModal, setShowOfflinePortableModal] = useState(false);
  const [offlineExportBusy, setOfflineExportBusy] = useState<'html' | 'portable' | 'exe' | null>(null);
  const [showWatchFolderModal, setShowWatchFolderModal] = useState(false);
  const [watchConfig, setWatchConfig] = useState<WatchFolderConfig>(() => loadWatchFolderConfig());
  const watchBackend = useMemo(() => detectWatchBackend(), []);
  const [watchActive, setWatchActive] = useState<boolean>(() => {
    try {
      const cfg = loadWatchFolderConfig();
      return (
        localStorage.getItem('gaadidispatch_watch_enabled_v1') === '1' &&
        detectWatchBackend() === 'electron' &&
        Boolean(cfg.electronFolderPath)
      );
    } catch {
      return false;
    }
  });
  const [watchScanningNow, setWatchScanningNow] = useState(false);
  const [watchNeedsPermissionResume, setWatchNeedsPermissionResume] = useState(false);
  const [watchLastScanIso, setWatchLastScanIso] = useState('');
  const [watchLogs, setWatchLogs] = useState<WatchSyncLogEntry[]>(() => loadWatchSyncLogs());
  const watchBrowserDirHandleRef = useRef<FileSystemDirectoryHandleLike | null>(null);
  const watchScanInFlightRef = useRef(false);
  const watchConfigRef = useRef<WatchFolderConfig>(watchConfig);
  watchConfigRef.current = watchConfig;
  const watchActiveRef = useRef<boolean>(watchActive);
  watchActiveRef.current = watchActive;
  const [watchScanHint, setWatchScanHint] = useState('');
  const watchFirstSeenRef = useRef<Map<string, number>>(new Map());
  const watchSessionSkipRef = useRef<Set<string>>(new Set());
  const watchErrorRetryRef = useRef<Map<string, number>>(new Map());
  const watchEpochRef = useRef(0);
  const watchHardResetInProgressRef = useRef(false);
  const markCurrentFolderFilesSeenRef = useRef<() => Promise<number>>(async () => 0);
  const [sapSummaryModalTab, setSapSummaryModalTab] = useState<SapSummaryModalTab | null>(null);
  const [lastPendingCleanStats, setLastPendingCleanStats] = useState<PendingCleanStats | null>(null);
  const [lastPendingImportFileName, setLastPendingImportFileName] = useState('');
  const [sapColumnMapping, setSapColumnMapping] = useState<SapColumnMappingProfile>(() =>
    loadSapColumnMapping()
  );
  const [dedupePartialSo, setDedupePartialSo] = useState<boolean>(() =>
    loadDedupePartialSoEnabled()
  );
  const [sapMappingPrompt, setSapMappingPrompt] = useState<{
    message: string;
    headers: string[];
    sampleRow: string[];
  } | null>(null);
  const lastPendingFileRef = useRef<File | null>(null);
  const [showDemandHeaderEdit, setShowDemandHeaderEdit] = useState(false);
  const [supervisorPinModalMode, setSupervisorPinModalMode] = useState<'verify' | 'manage' | null>(null);
  const [pinVerifyRequest, setPinVerifyRequest] = useState<SupervisorPinVerifyRequest | null>(null);
  const [showDemandQrModal, setShowDemandQrModal] = useState(false);
  const [showQrScannerModal, setShowQrScannerModal] = useState(false);
  const [qrModalMatrix, setQrModalMatrix] = useState<DemandMatrixData | null>(null);
  const [qrScannedDemand, setQrScannedDemand] = useState<DecodedQrDemand | null>(null);
  const [qrAutoDownloaded, setQrAutoDownloaded] = useState(false);
  const [qrStandaloneMode, setQrStandaloneMode] = useState(false);
  const [qrUrlError, setQrUrlError] = useState<string | null>(null);
  const [isCheckingQrUrl, setIsCheckingQrUrl] = useState<boolean>(() => {
    if (typeof window === 'undefined') return false;
    return window.location.search.includes('qrd=') || window.location.hash.includes('qrd=');
  });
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
    alreadyReducedDemandIds?: string[];
    finalizeUploadDiff: () => void;
    watchPendingSig?: string;
    diffPreview?: {
      addedCount: number;
      removedCount: number;
      addedQty: number;
      removedQty: number;
      netDeltaQty: number;
    } | null;
  } | null>(null);
  const [showResetDataModal, setShowResetDataModal] = useState(false);
  const [confirmPrompt, setConfirmPrompt] = useState<ConfirmPromptState | null>(null);
  const [toasts, setToasts] = useState<ToastNotice[]>([]);

  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const backupFileInputRef = useRef<HTMLInputElement | null>(null);
  const jsonWorkspaceInputRef = useRef<HTMLInputElement | null>(null);
  const lastQtyUndoRef = useRef<{ key: string; at: number } | null>(null);
  const storageQuotaWarnedRef = useRef(false);
  const pushToastRef = useRef<
    (type: ToastNotice['type'], title: string, message: string) => void
  >(() => {});

  const writeStorageSafe = useCallback((key: string, serialized: string): boolean => {
    try {
      localStorage.setItem(key, serialized);
      return true;
    } catch {
      if (!storageQuotaWarnedRef.current) {
        storageQuotaWarnedRef.current = true;
        let bytes = 0;
        try {
          for (let i = 0; i < localStorage.length; i += 1) {
            const k = localStorage.key(i) || '';
            const v = localStorage.getItem(k) || '';
            bytes += (k.length + v.length) * 2;
          }
        } catch {
          // Ignore measurement errors
        }
        const kb = Math.round(bytes / 1024);
        const usageLabel = kb >= 1024 ? `${(kb / 1024).toFixed(2)} MB` : `${kb} KB`;
        pushToastRef.current(
          'warning',
          'Browser Storage Nearly Full',
          `Browser storage (~${usageLabel}) limit par pahunch gaya hai. Daily data safe rakhne ke liye EOD Closing / Export Backup (.xlsx ya JSON) download karke purana archive clean karein.`
        );
      }
      return false;
    }
  }, []);

  // Debounced localStorage persistence for large arrays (keeps typing & UI crisp) + flush on close
  useEffect(() => {
    const timer = setTimeout(() => {
      writeStorageSafe(STORAGE_KEYS.cleaned, JSON.stringify(cleanedData));
    }, 380);
    return () => clearTimeout(timer);
  }, [cleanedData, writeStorageSafe]);

  useEffect(() => {
    const timer = setTimeout(() => {
      writeStorageSafe(STORAGE_KEYS.archive, JSON.stringify(archive));
    }, 380);
    return () => clearTimeout(timer);
  }, [archive, writeStorageSafe]);

  useEffect(() => {
    writeStorageSafe(STORAGE_KEYS.colorCounter, JSON.stringify(colorCounter));
  }, [colorCounter, writeStorageSafe]);

  useEffect(() => {
    const timer = setTimeout(() => {
      writeStorageSafe(STORAGE_KEYS.backups, JSON.stringify(backups));
    }, 450);
    return () => clearTimeout(timer);
  }, [backups, writeStorageSafe]);

  useEffect(() => {
    writeStorageSafe(STORAGE_KEYS.autoSave, JSON.stringify(autoSaveEnabled));
  }, [autoSaveEnabled, writeStorageSafe]);

  useEffect(() => {
    const timer = setTimeout(() => {
      writeStorageSafe(STORAGE_KEYS.demandMeta, JSON.stringify(demandMeta));
    }, 300);
    return () => clearTimeout(timer);
  }, [demandMeta, writeStorageSafe]);

  useEffect(() => {
    writeStorageSafe(STORAGE_KEYS.bagWeightKg, JSON.stringify(defaultBagWeightKg));
  }, [defaultBagWeightKg, writeStorageSafe]);

  useEffect(() => {
    const timer = setTimeout(() => {
      writeStorageSafe(STORAGE_KEYS.fgStock, JSON.stringify(fgStock));
    }, 350);
    return () => clearTimeout(timer);
  }, [fgStock, writeStorageSafe]);

  useEffect(() => {
    writeStorageSafe(STORAGE_KEYS.fgDeductionMode, JSON.stringify(fgDeductionMode));
  }, [fgDeductionMode, writeStorageSafe]);

  useEffect(() => {
    const timer = setTimeout(() => {
      writeStorageSafe(STORAGE_KEYS.opsConfig, JSON.stringify(opsConfig));
    }, 350);
    return () => clearTimeout(timer);
  }, [opsConfig, writeStorageSafe]);

  useEffect(() => {
    writeStorageSafe(STORAGE_KEYS.pendingBatches, JSON.stringify(pendingBatches));
  }, [pendingBatches, writeStorageSafe]);

  useEffect(() => {
    try {
      if (activePendingBatchId) {
        localStorage.setItem(STORAGE_KEYS.activePendingBatchId, activePendingBatchId);
      } else {
        localStorage.removeItem(STORAGE_KEYS.activePendingBatchId);
      }
    } catch {
      // Ignore storage errors
    }
  }, [activePendingBatchId]);

  useEffect(() => {
    const flushStorage = () => {
      writeStorageSafe(STORAGE_KEYS.cleaned, JSON.stringify(cleanedRef.current));
      writeStorageSafe(STORAGE_KEYS.archive, JSON.stringify(archiveRef.current));
      writeStorageSafe(STORAGE_KEYS.backups, JSON.stringify(backupsRef.current));
      writeStorageSafe(STORAGE_KEYS.demandMeta, JSON.stringify(demandMetaRef.current));
      writeStorageSafe(STORAGE_KEYS.fgStock, JSON.stringify(fgStockRef.current));
      writeStorageSafe(STORAGE_KEYS.opsConfig, JSON.stringify(opsConfigRef.current));
      writeStorageSafe(STORAGE_KEYS.pendingBatches, JSON.stringify(pendingBatchesRef.current));
    };
    window.addEventListener('beforeunload', flushStorage);
    window.addEventListener('pagehide', flushStorage);
    return () => {
      window.removeEventListener('beforeunload', flushStorage);
      window.removeEventListener('pagehide', flushStorage);
    };
  }, [writeStorageSafe]);

  const activeTabRef = useRef<SheetTabId>(activeTab);
  activeTabRef.current = activeTab;
  const shortcutActionRef = useRef<(e: KeyboardEvent) => void>(() => {});

  // Global keyboard shortcuts (Ctrl+K, Ctrl+S, Ctrl+Enter, Alt+* dispatch actions, F1 / Alt+H)
  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      shortcutActionRef.current(e);
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, []);

  const pushToast = useCallback(
    (type: ToastNotice['type'], title: string, message: string) => {
      const id = `toast_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`;
      setToasts((prev) => [...prev.slice(-3), { id, type, title, message }]);
      const cue = classifyToastSound(type, title, message);
      if (cue.sound) {
        playSoundFx(cue.sound);
      }
      if (cue.spokenText) {
        speakAlert(cue.spokenText);
      }
      setTimeout(() => {
        setToasts((prev) => prev.filter((t) => t.id !== id));
      }, 5500);
    },
    []
  );
  pushToastRef.current = pushToast;

  const handleChangeCloudSyncMode = useCallback(
    (nextMode: CloudSyncMode) => {
      saveCloudSyncMode(nextMode);
      setCloudSyncMode(nextMode);
      pushToast(
        'info',
        `Cloud Sync Mode: ${
          nextMode === 'SMART' ? 'Smart Saver' : nextMode === 'FULL' ? 'Full Live' : 'Manual Only'
        }`,
        nextMode === 'SMART'
          ? 'Updates batch honge (25s debounce, Activity Log skip) — daily Firestore write quota 85%+ save hoga.'
          : nextMode === 'MANUAL'
          ? 'Auto cloud write band hai — jab zaroorat ho tab "Sync Now" dabayein.'
          : 'Har change 6s me live mirror hoga (daily write quota zyada use hoti hai).'
      );
    },
    [pushToast]
  );

  const getDemandDayCloseLock = useCallback(
    (demandId: string | undefined | null): DayCloseRecord | null => {
      if (!demandId) return null;
      const idUp = demandId.trim().toUpperCase();
      const hit = archiveRef.current.find((r) => r.demandId.trim().toUpperCase() === idUp);
      if (!hit) return null;
      return isDateLockedByDayClose(hit.dateTime, dayCloseRecordsRef.current);
    },
    []
  );

  const isDemandIdLocked = useCallback(
    (demandId: string | undefined | null): boolean => {
      if (!demandId) return false;
      if (getDemandDayCloseLock(demandId)) return true;
      const idUp = demandId.trim().toUpperCase();
      const meta = getDemandMetaEntry(demandMetaRef.current, demandId);
      if (meta?.isLocked === false) return false;
      if (meta?.isLocked === true) return true;
      if (meta?.dockStage === 'OUT') return true;
      return archiveRef.current.some(
        (r) =>
          r.demandId.trim().toUpperCase() === idUp &&
          (Boolean(r.sapObdNo?.trim()) ||
            (r.status || '').trim().toUpperCase().startsWith('SAP PUNCHED'))
      );
    },
    [getDemandDayCloseLock]
  );

  const checkLockedDemandGuard = useCallback(
    (demandId: string | undefined | null): boolean => {
      const dayLock = getDemandDayCloseLock(demandId);
      if (dayLock) {
        pushToast(
          'warning',
          `Day ${dayLock.dateIso} Closed & Locked`,
          'Evening Day-Close lock active hai. Edit/Delete karne ke liye "Unlock Day (PIN)" use karein.'
        );
        return true;
      }
      if (!isDemandIdLocked(demandId)) return false;
      pushToast(
        'warning',
        'Demand Edit-Locked',
        'SAP Punched / Dispatched gaadi locked hai. Edit karne ke liye Demand View mein "Unlock to Edit" click karein.'
      );
      return true;
    },
    [getDemandDayCloseLock, isDemandIdLocked, pushToast]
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

  const handleDownloadOfflineHtmlApp = useCallback(
    async (includeCurrentData: boolean) => {
      setOfflineExportBusy('html');
      try {
        const res = await exportExactOfflineHtmlApp({ includeCurrentData });
        const sizeMb = (res.sizeBytes / (1024 * 1024)).toFixed(2);
        pushToast(
          'success',
          includeCurrentData ? 'Offline HTML (+ Data) Downloaded' : 'Blank Offline HTML Downloaded',
          includeCurrentData
            ? `${res.filename} (${sizeMb} MB) saved — ${res.recordSummary.pending} pending, ${res.recordSummary.archive} archive rows & masters embedded. Double-click to open offline.`
            : `${res.filename} (${sizeMb} MB) saved. Kisi bhi PC browser me double-click karke bina internet chalayein.`
        );
      } catch (err) {
        pushToast(
          'error',
          'Offline HTML Export Failed',
          err instanceof Error ? err.message : 'Unable to export standalone offline HTML file.'
        );
      } finally {
        setOfflineExportBusy(null);
      }
    },
    [pushToast]
  );

  const handleDownloadWindowsPortableKit = useCallback(
    async (includeCurrentData: boolean) => {
      setOfflineExportBusy('portable');
      try {
        const res = await exportWindowsPortableLauncherKit({ includeCurrentData });
        const sizeMb = (res.sizeBytes / (1024 * 1024)).toFixed(2);
        pushToast(
          'success',
          'Windows Portable Launcher Kit Downloaded',
          `${res.filename} (${sizeMb} MB) — Unzip karke Start_GaadiDispatch_Portable.cmd chalayein (local data GaadiDispatch_Data folder me safe rahega).`
        );
      } catch (err) {
        pushToast(
          'error',
          'Windows Portable Kit Failed',
          err instanceof Error ? err.message : 'Unable to build Windows Portable ZIP kit.'
        );
      } finally {
        setOfflineExportBusy(null);
      }
    },
    [pushToast]
  );

  const handleDownloadExeBuilderKit = useCallback(
    async (includeCurrentData: boolean) => {
      setOfflineExportBusy('exe');
      try {
        const res = await exportPortableExeBuilderKit({ includeCurrentData });
        const sizeMb = (res.sizeBytes / (1024 * 1024)).toFixed(2);
        pushToast(
          'success',
          'Portable .exe Builder Kit Downloaded',
          `${res.filename} (${sizeMb} MB) — Unzip karke BUILD_PORTABLE_EXE.cmd chalayein; GaadiDispatch_Portable_1.0.0.exe ready ho jayegi.`
        );
      } catch (err) {
        pushToast(
          'error',
          '.exe Builder Kit Failed',
          err instanceof Error ? err.message : 'Unable to build Portable .exe Builder kit.'
        );
      } finally {
        setOfflineExportBusy(null);
      }
    },
    [pushToast]
  );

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
      const enrichedRestoredCleaned = assignSalesOrderLineItems(parsed.cleanedData);
      setCleanedData(enrichedRestoredCleaned);
      setArchive(parsed.archive);
      setColorCounter(parsed.colorCounter);
      setDefaultBagWeightKg(parsed.defaultBagWeightKg);
      setFgDeductionMode(parsed.fgDeductionMode);
      setFgStock(parsed.fgStock);
      setDemandMeta(parsed.demandMeta);
      if (parsed.opsConfig.branding) {
        saveBrandingLocalMirror(resolveBrandingConfig(null, parsed.opsConfig.branding));
      }
      setOpsConfig({ ...createEmptyWorkspaceOpsConfig(), ...parsed.opsConfig });
      const summaries = getDistinctDemandSummaries(parsed.archive);
      const restoredMat =
        summaries.length > 0
          ? buildDemandMatrixFromArchiveIds(parsed.archive, [summaries[summaries.length - 1].demandId])
          : null;
      setCurrentMatrix(
        restoredMat
          ? enrichMatrixOrderMetadata(restoredMat, enrichedRestoredCleaned, parsed.archive)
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

  // Handle Demand QR scan (?qrd=...) -> open standalone QR card (without loading portal behind it) & auto-download Demand Excel
  useEffect(() => {
    if (typeof window === 'undefined') return;
    const searchParams = new URLSearchParams(window.location.search);
    let qrdToken = searchParams.get('qrd') || '';
    if (!qrdToken && window.location.hash.includes('qrd=')) {
      const hashPart = window.location.hash.replace(/^#/, '');
      qrdToken = new URLSearchParams(hashPart).get('qrd') || '';
    }
    qrdToken = qrdToken.trim().replace(/\s+/g, '');
    if (!qrdToken) {
      setIsCheckingQrUrl(false);
      return;
    }

    let cancelled = false;
    void decodeQrDemandToken(qrdToken).then(async (decoded) => {
      if (cancelled) return;
      if (!decoded) {
        setQrStandaloneMode(true);
        setQrUrlError(
          'Scanned Demand QR link could not be decoded or was truncated. Please scan again or regenerate the Demand QR card.'
        );
        setIsCheckingQrUrl(false);
        return;
      }
      setQrUrlError(null);
      setQrStandaloneMode(true);
      setQrScannedDemand(decoded);
      setIsCheckingQrUrl(false);
      let triggeredAny = false;
      try {
        const qrDataUrl = await generateQrImageDataUrlSafe(window.location.href);
        downloadDemandPdf(decoded.matrix, {
          obdNo: decoded.obdNo,
          meta: decoded.logisticsMeta,
          defaultBagWeightKg: bagWeightRef.current || 50,
          qrDataUrl,
        });
        triggeredAny = true;
      } catch {
        // Embedded PDF preview inside standalone card remains available immediately
      }
      try {
        await new Promise((res) => setTimeout(res, 250));
        await exportSingleMatrixExcel(
          decoded.matrix,
          [],
          'demand_view',
          [],
          decoded.logisticsMeta,
          bagWeightRef.current || 50
        );
        triggeredAny = true;
      } catch {
        // Mobile browsers blocking automatic download still show the one-tap Download button inside standalone card
      }
      if (!cancelled && triggeredAny) setQrAutoDownloaded(true);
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
    ) => {
      const opsStable = {
        ...opsCfg,
        activityLog: [],
      };
      return JSON.stringify({
        p: computePendingOrdersDigest(cRows),
        a: aRows.length,
        cc: cCounter,
        bw: bagKg,
        m: metaMap,
        fg: fgRows.map((f) => `${f.materialCode}:${f.stockQty}`),
        ops: opsStable,
        aLast: aRows[aRows.length - 1]?.id || '',
        aQty: aRows.reduce((s, r) => s + (Number(r.qty) || 0), 0),
        cQty: cRows.reduce((s, r) => s + (Number(r.openQuantity) || 0), 0),
      });
    },
    []
  );

  // Fetch global Firestore Startup Login Policy (/appSettings/authPolicy) so all PCs & mobile browsers stay in sync
  useEffect(() => {
    if (isCheckingQrUrl || qrStandaloneMode || qrUrlError) {
      return;
    }
    if (typeof window !== 'undefined' && window.location.protocol === 'file:') {
      setAuthPolicyLoaded(true);
      return;
    }
    if (typeof navigator !== 'undefined' && navigator.onLine === false) {
      setAuthPolicyLoaded(true);
      return;
    }
    let cancelled = false;
    const timeoutId = setTimeout(() => {
      if (!cancelled) setAuthPolicyLoaded(true);
    }, 4500);

    void fetchGlobalAuthPolicy()
      .then((remoteValue) => {
        if (cancelled) return;
        globalAuthPolicyRef.current = remoteValue;
        if (typeof remoteValue === 'boolean') {
          setRequireLoginOnStartup(remoteValue);
          try {
            if (remoteValue) localStorage.setItem(STORAGE_KEYS.requireLoginOnStartup, '1');
            else localStorage.removeItem(STORAGE_KEYS.requireLoginOnStartup);
          } catch {
            // Ignore storage error
          }
        }
      })
      .finally(() => {
        clearTimeout(timeoutId);
        if (!cancelled) setAuthPolicyLoaded(true);
      });

    return () => {
      cancelled = true;
      clearTimeout(timeoutId);
    };
  }, [isCheckingQrUrl, qrStandaloneMode, qrUrlError]);

  // Firebase Auth listener & automatic workspace bootstrap (blocked during standalone ?qrd= download session)
  useEffect(() => {
    if (isCheckingQrUrl || qrStandaloneMode || qrUrlError) {
      return;
    }
    if (typeof window !== 'undefined' && window.location.protocol === 'file:') {
      setAuthInitialized(true);
    }

    let cancelled = false;
    let pendingOfflineRetryUser: User | null = null;

    const runBootstrap = (user: User) => {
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
        .then(({ workspace, profile, isBrandNew }) => {
          if (cancelled) return;
          pendingOfflineRetryUser = null;
          setUserProfile(profile);
          setCloudWorkspace(workspace);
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
            lastPushedPendingDigestRef.current = computePendingOrdersDigest(cleanedRef.current);
            lastPendingSyncPushAtRef.current = Date.now();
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
          if (cancelled) return;
          if (isQuotaExceededFirestoreError(err)) {
            setCloudQuotaPausedUntilMs(getCloudWritePausedUntilMs());
            if (!quotaToastShownRef.current) {
              quotaToastShownRef.current = true;
              pushToast(
                'warning',
                'Cloud Daily Write Quota Full',
                'Free daily Firestore write limit poori ho gayi hai. Local browser desk me aapka sara kaam 100% safe save ho raha hai; quota daily midnight Pacific time par reset hota hai.'
              );
            }
            return;
          }
          if (isTransientOfflineFirestoreError(err)) {
            pendingOfflineRetryUser = user;
            pushToast(
              'info',
              'Offline Mode (Auto-Sync Standby)',
              'Cloud server abhi reachable nahi hai — local browser desk me kaam continue hai, net aate hi sync resume hoga.'
            );
            return;
          }
          const msg = err instanceof Error ? err.message : 'Unable to connect to cloud workspace.';
          if (msg.includes('disabled by Admin')) {
            void signOutUser();
          }
          pushToast('error', 'Cloud Sync Setup Failed', msg);
        })
        .finally(() => {
          if (!cancelled) setSyncBusy(false);
        });
    };

    const handleOnlineRecover = () => {
      if (pendingOfflineRetryUser && pendingOfflineRetryUser.emailVerified) {
        const retryUser = pendingOfflineRetryUser;
        pendingOfflineRetryUser = null;
        runBootstrap(retryUser);
      }
    };

    if (typeof window !== 'undefined') {
      window.addEventListener('online', handleOnlineRecover);
    }

    const unsub = onAuthStateChanged(auth, (user) => {
      setAuthInitialized(true);
      setFirebaseUser(user);
      if (!user) {
        pendingOfflineRetryUser = null;
        setUserProfile(null);
        setCloudWorkspace(null);
        cloudReadyRef.current = false;
        lastCloudDigestRef.current = '';
        lastPushedCoreDigestRef.current = '';
        lastPushedPendingDigestRef.current = '';
        return;
      }
      if (!user.emailVerified) {
        pendingOfflineRetryUser = null;
        setCloudWorkspace(null);
        cloudReadyRef.current = false;
        lastCloudDigestRef.current = '';
        lastPushedCoreDigestRef.current = '';
        lastPushedPendingDigestRef.current = '';
        setSyncBusy(false);
        return;
      }
      runBootstrap(user);
    });

    return () => {
      cancelled = true;
      unsub();
      if (typeof window !== 'undefined') {
        window.removeEventListener('online', handleOnlineRecover);
      }
    };
  }, [isCheckingQrUrl, qrStandaloneMode, qrUrlError, pushToast, computeSyncDigest]);

  // Live Firestore real-time subscription whenever connected to a workspace
  useEffect(() => {
    if (!firebaseUser || !cloudWorkspace?.workspaceId) return;
    const unsub = subscribeToCloudWorkspace(cloudWorkspace.workspaceId, {
      onWorkspaceInfo: (info, meta) => {
        setCloudWorkspace(info);
        lastWorkspaceServerUpdatedMsRef.current = Date.parse(info.updatedAtIso || '') || 0;
        shardCountsRef.current = {
          pending: meta.pendingShardCount,
          archive: meta.archiveShardCount,
        };
        const resetWm = loadLocalResetWatermark();
        const blockRemoteHardMeta =
          Boolean(resetWm?.hardMetaAtMs) &&
          (!lastWorkspaceServerUpdatedMsRef.current ||
            lastWorkspaceServerUpdatedMsRef.current <= resetWm!.hardMetaAtMs!);
        markApplyingRemote(1800);
        const nextCounter = blockRemoteHardMeta
          ? 0
          : meta.colorCounter === 0 &&
            meta.pendingShardCount === 0 &&
            meta.archiveShardCount === 0
          ? 0
          : Math.max(colorCounterRef.current, meta.colorCounter);
        colorCounterRef.current = nextCounter;
        if (!blockRemoteHardMeta) {
          bagWeightRef.current = meta.defaultBagWeightKg;
          setDefaultBagWeightKg(meta.defaultBagWeightKg);
        }
        setColorCounter(nextCounter);
        if (cloudReadyRef.current) {
          lastCloudDigestRef.current = computeSyncDigest(
            cleanedRef.current,
            archiveRef.current,
            nextCounter,
            bagWeightRef.current,
            demandMetaRef.current,
            fgStockRef.current,
            opsConfigRef.current
          );
        }
      },
      onDataLoaded: (data) => {
        markApplyingRemote(1800);
        const resetWm = loadLocalResetWatermark();
        const isRemoteOlderThan = (cutMs?: number) =>
          Boolean(cutMs) &&
          (!lastWorkspaceServerUpdatedMsRef.current ||
            lastWorkspaceServerUpdatedMsRef.current <= cutMs!);
        const blockRemotePending = isRemoteOlderThan(resetWm?.pendingAtMs);
        const blockRemoteArchive = isRemoteOlderThan(resetWm?.archiveAtMs);
        const blockRemoteFg = isRemoteOlderThan(resetWm?.fgAtMs);
        const blockRemoteHardMeta = isRemoteOlderThan(resetWm?.hardMetaAtMs);

        const incomingCleaned =
          !blockRemotePending && data.cleanedData !== undefined ? data.cleanedData : undefined;
        const incomingArchive =
          !blockRemoteArchive && data.archive !== undefined ? data.archive : undefined;
        const incomingMeta =
          !blockRemoteHardMeta && data.demandMeta !== undefined ? data.demandMeta : undefined;
        const incomingFg =
          !blockRemoteFg && data.fgStock !== undefined ? data.fgStock : undefined;
        const incomingOps =
          !blockRemoteHardMeta && data.opsConfig !== undefined ? data.opsConfig : undefined;

        const nextCleaned =
          incomingCleaned !== undefined
            ? assignSalesOrderLineItems(incomingCleaned)
            : cleanedRef.current;
        const nextArchive = incomingArchive !== undefined ? incomingArchive : archiveRef.current;
        const nextMeta = incomingMeta !== undefined ? incomingMeta : demandMetaRef.current;
        const nextFg = incomingFg !== undefined ? incomingFg : fgStockRef.current;
        let nextOps = opsConfigRef.current;
        if (incomingOps !== undefined) {
          const prevOps = opsConfigRef.current;
          const mergedBranding = incomingOps.branding
            ? incomingOps.branding
            : prevOps.branding || loadBrandingLocalMirror() || undefined;
          const remoteRates = incomingOps.billingSkuRates;
          const mergedRates =
            remoteRates && Object.keys(remoteRates).length > 0
              ? remoteRates
              : prevOps.billingSkuRates || {};
          const remoteParties = incomingOps.partyBillingDetails;
          const mergedParties =
            remoteParties && Object.keys(remoteParties).length > 0
              ? remoteParties
              : prevOps.partyBillingDetails || {};

          nextOps = {
            ...createEmptyWorkspaceOpsConfig(),
            ...incomingOps,
            ...(mergedBranding ? { branding: mergedBranding } : {}),
            billingSkuRates: mergedRates,
            partyBillingDetails: mergedParties,
            customBuilder: normalizeCustomBuilderConfig(
              incomingOps.customBuilder ?? prevOps.customBuilder
            ),
          };
          if (mergedBranding) {
            saveBrandingLocalMirror(mergedBranding);
          }
          try {
            localStorage.setItem(STORAGE_KEYS.opsConfig, JSON.stringify(nextOps));
          } catch {
            // ignore storage quota errors
          }
        }

        if (incomingCleaned !== undefined) {
          cleanedRef.current = nextCleaned;
          setCleanedData(nextCleaned);
        }
        if (incomingArchive !== undefined) {
          archiveRef.current = incomingArchive;
          setArchive(incomingArchive);
          if (!hasUnsavedEditsRef.current) {
            if (incomingArchive.length === 0) {
              setCurrentMatrix(null);
            } else {
              const summaries = getDistinctDemandSummaries(incomingArchive);
              if (summaries.length > 0) {
                const latestId = summaries[summaries.length - 1].demandId;
                setCurrentMatrix((prev) => {
                  if (prev && prev.isMultiDemand) return prev;
                  const prevIdUp = prev?.demandId.trim().toUpperCase() || '';
                  const matchedSummary = prevIdUp
                    ? summaries.find((s) => s.demandId.trim().toUpperCase() === prevIdUp)
                    : undefined;
                  const targetId = matchedSummary ? matchedSummary.demandId : latestId;
                  const rebuilt = buildDemandMatrixFromArchiveIds(incomingArchive, [targetId]);
                  return rebuilt
                    ? enrichMatrixOrderMetadata(rebuilt, nextCleaned, incomingArchive)
                    : null;
                });
              } else {
                setCurrentMatrix(null);
              }
            }
          }
        }
        if (incomingMeta !== undefined) {
          demandMetaRef.current = incomingMeta;
          setDemandMeta(incomingMeta);
        }
        if (incomingFg !== undefined) {
          fgStockRef.current = incomingFg;
          setFgStock(incomingFg);
        }
        if (incomingOps !== undefined) {
          opsConfigRef.current = nextOps;
          setOpsConfig(nextOps);
        }

        const wasHydrated = cloudReadyRef.current;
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
          lastPushedPendingDigestRef.current = computePendingOrdersDigest(nextCleaned);
        }

        if (
          wasHydrated &&
          (incomingCleaned !== undefined ||
            incomingArchive !== undefined ||
            incomingMeta !== undefined ||
            incomingFg !== undefined ||
            incomingOps !== undefined)
        ) {
          playSoundFx('cloud_sync');
        }
      },
      onError: (err) => {
        if (isQuotaExceededFirestoreError(err)) {
          setCloudQuotaPausedUntilMs(getCloudWritePausedUntilMs());
          if (!quotaToastShownRef.current) {
            quotaToastShownRef.current = true;
            pushToast(
              'warning',
              'Cloud Daily Write Quota Full',
              'Free daily Firestore write limit poori ho gayi hai. Local browser desk me kaam safe hai; quota daily midnight Pacific time par reset hota hai.'
            );
          }
          return;
        }
        if (isTransientOfflineFirestoreError(err)) {
          return;
        }
        pushToast(
          'error',
          'Live Sync Interrupted',
          err instanceof Error ? err.message : 'Could not read cloud workspace.'
        );
      },
    });
    return () => unsub();
  }, [firebaseUser, cloudWorkspace?.workspaceId, pushToast, computeSyncDigest, markApplyingRemote]);

  // Debounced auto-push local edits to Cloud Firestore when signed in
  useEffect(() => {
    if (!firebaseUser || !cloudWorkspace?.workspaceId || !cloudReadyRef.current) return;
    if (isApplyingRemoteRef.current) return;
    if (cloudSyncMode === 'MANUAL') return;
    if (isCloudWritePaused()) return;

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

    const isFullLiveMode = cloudSyncMode === 'FULL';
    const pendingDigest = computePendingOrdersDigest(cleanedData);
    const coreDigest = computeSyncDigest(
      [],
      archive,
      colorCounter,
      defaultBagWeightKg,
      demandMeta,
      fgStock,
      opsConfig
    );
    const coreChanged = coreDigest !== lastPushedCoreDigestRef.current;
    const pendingChanged = pendingDigest !== lastPushedPendingDigestRef.current;
    const pendingInCooldown =
      !isFullLiveMode &&
      !coreChanged &&
      pendingChanged &&
      cleanedData.length > 0 &&
      lastPendingSyncPushAtRef.current > 0 &&
      Date.now() - lastPendingSyncPushAtRef.current < 90_000;
    const debounceMs = isFullLiveMode
      ? 6_000
      : pendingInCooldown
      ? Math.max(25_000, 90_000 - (Date.now() - lastPendingSyncPushAtRef.current))
      : 25_000;

    const timer = setTimeout(() => {
      if (
        isApplyingRemoteRef.current ||
        !cloudReadyRef.current ||
        !firebaseUser ||
        !cloudWorkspace?.workspaceId ||
        isCloudWritePaused()
      ) {
        return;
      }
      const includePendingShards =
        isFullLiveMode || pendingDigest !== lastPushedPendingDigestRef.current || cleanedData.length === 0;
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
        shardCountsRef.current.archive,
        {
          includePendingShards,
          includeActivityLog: isFullLiveMode,
        }
      )
        .then((counts) => {
          shardCountsRef.current = {
            pending: counts.pendingShardCount,
            archive: counts.archiveShardCount,
          };
          if (!counts.skippedDueToQuota) {
            lastCloudDigestRef.current = digest;
            lastPushedCoreDigestRef.current = coreDigest;
            if (includePendingShards) {
              lastPushedPendingDigestRef.current = pendingDigest;
              lastPendingSyncPushAtRef.current = Date.now();
            }
            if (counts.writtenShards > 0) {
              clearLocalResetWatermark();
              setCloudQuotaPausedUntilMs(0);
              quotaToastShownRef.current = false;
            }
          }
        })
        .catch((err) => {
          if (isQuotaExceededFirestoreError(err)) {
            setCloudQuotaPausedUntilMs(getCloudWritePausedUntilMs());
            if (!quotaToastShownRef.current) {
              quotaToastShownRef.current = true;
              pushToast(
                'warning',
                'Cloud Auto-Sync Paused (Daily Quota Full)',
                'Firestore free daily write quota limit reach ho gayi hai. Local browser me sara kaam 100% safe hai; Cloud Sync modal me upgrade link ya daily midnight Pacific reset ke baad sync karein.'
              );
            }
          }
        });
    }, debounceMs);

    return () => clearTimeout(timer);
  }, [
    firebaseUser,
    cloudWorkspace?.workspaceId,
    cloudSyncMode,
    cleanedData,
    archive,
    demandMeta,
    fgStock,
    opsConfig,
    colorCounter,
    defaultBagWeightKg,
    computeSyncDigest,
    pushToast,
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
      throw err;
    } finally {
      setSyncBusy(false);
    }
  };

  const handleSignInEmail = async (email: string, password: string) => {
    setSyncBusy(true);
    try {
      const user = await signInWithEmail(email, password);
      pushToast(
        user.emailVerified ? 'success' : 'info',
        user.emailVerified ? 'Signed In' : 'Verify Your Email',
        user.emailVerified
          ? `Welcome ${user.displayName || user.email}. Connecting to Cloud Workspace...`
          : 'Signed in! Please click the verification link sent to your email to start Cloud Sync.'
      );
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Unable to sign in.';
      pushToast('error', 'Login Failed', msg);
      throw err;
    } finally {
      setSyncBusy(false);
    }
  };

  const handleRegisterNewUser = async (
    displayName: string,
    email: string,
    password: string
  ) => {
    setSyncBusy(true);
    try {
      await registerNewUserWithEmail(displayName, email, password);
      pushToast(
        'success',
        'New User Account Created',
        `Verification email sent to ${email}. Inbox/Spam verify karke Refresh dabayein.`
      );
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Unable to create account.';
      pushToast('error', 'Registration Failed', msg);
      throw err;
    } finally {
      setSyncBusy(false);
    }
  };

  const handleSendForgotPassword = async (email: string) => {
    setSyncBusy(true);
    try {
      await sendForgotPasswordEmail(email);
      pushToast(
        'success',
        'Password Reset Email Sent',
        `Reset link ${email} par bhej diya gaya hai (Inbox / Spam check karein).`
      );
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Unable to send reset email.';
      pushToast('error', 'Reset Email Failed', msg);
      throw err;
    } finally {
      setSyncBusy(false);
    }
  };

  const handleChangePassword = async (currentPassword: string, newPassword: string) => {
    setSyncBusy(true);
    try {
      await changeCurrentUserPassword(currentPassword, newPassword);
      pushToast('success', 'Password Updated', 'Aapka password safely change ho gaya hai.');
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Unable to change password.';
      pushToast('error', 'Password Change Failed', msg);
      throw err;
    } finally {
      setSyncBusy(false);
    }
  };

  const handleUpdateDisplayName = async (nextName: string) => {
    setSyncBusy(true);
    try {
      await updateCurrentUserDisplayName(nextName);
      if (auth.currentUser) {
        setFirebaseUser({ ...auth.currentUser } as User);
        if (auth.currentUser.emailVerified) {
          await syncSelfProfileDisplayName(auth.currentUser, nextName).catch(() => {});
        }
      }
      setUserProfile((prev) => (prev ? { ...prev, displayName: nextName.trim() } : prev));
      pushToast('success', 'Name Updated', `Display name set to "${nextName.trim()}".`);
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Unable to update display name.';
      pushToast('error', 'Name Update Failed', msg);
      throw err;
    } finally {
      setSyncBusy(false);
    }
  };

  const handleResendVerification = async () => {
    setSyncBusy(true);
    try {
      await resendVerificationEmail();
      pushToast('success', 'Verification Email Sent', 'Inbox aur Spam folder check karein.');
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Unable to resend verification email.';
      pushToast('error', 'Resend Failed', msg);
      throw err;
    } finally {
      setSyncBusy(false);
    }
  };

  const handleRefreshVerification = async () => {
    setSyncBusy(true);
    try {
      const refreshed = await refreshCurrentAuthUser();
      if (!refreshed) throw new Error('No signed-in user found.');
      setFirebaseUser(refreshed);
      if (!refreshed.emailVerified) {
        throw new Error('Email abhi verify nahi hua hai. Mail me link click karke dobara check karein.');
      }
      const { workspace, profile, isBrandNew } = await bootstrapUserWorkspace(refreshed, {
        cleanedData: cleanedRef.current,
        archive: archiveRef.current,
        demandMeta: demandMetaRef.current,
        fgStock: fgStockRef.current,
        opsConfig: opsConfigRef.current,
        colorCounter: colorCounterRef.current,
        defaultBagWeightKg: bagWeightRef.current,
      });
      setUserProfile(profile);
      setCloudWorkspace(workspace);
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
      } else {
        cloudReadyRef.current = false;
        lastCloudDigestRef.current = '';
      }
      pushToast('success', 'Email Verified!', 'Cloud Workspace aur Multi-PC sync ab active hai.');
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Unable to refresh verification.';
      pushToast('info', 'Verification Status', msg);
      throw err;
    } finally {
      setSyncBusy(false);
    }
  };

  const handleSignOutCloud = async () => {
    setSyncBusy(true);
    try {
      await signOutUser();
      setUserProfile(null);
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

  const isCurrentUserAdmin = useMemo(() => {
    if (!firebaseUser) return false;
    const email = (firebaseUser.email || '').toLowerCase();
    return email === BOOTSTRAPPED_ADMIN_EMAIL || userProfile?.role === 'admin';
  }, [firebaseUser, userProfile?.role]);

  // One-time migration: if Admin already had Startup Lock ON locally before global policy doc existed, publish it to Firestore
  useEffect(() => {
    if (
      !authPolicyLoaded ||
      !firebaseUser ||
      !firebaseUser.emailVerified ||
      !isCurrentUserAdmin ||
      isCloudWritePaused()
    ) {
      return;
    }
    if (globalAuthPolicyRef.current === null && requireLoginOnStartup) {
      globalAuthPolicyRef.current = true;
      void saveGlobalAuthPolicy(firebaseUser, true)
        .then(() => {
          pushToast(
            'info',
            'Global Login Lock Synced',
            'Required Login ON setting ab Cloud par save ho chuki hai — mobile aur sabhi PCs par login mandatory rahega.'
          );
        })
        .catch(() => {
          globalAuthPolicyRef.current = null;
        });
    }
  }, [authPolicyLoaded, firebaseUser, isCurrentUserAdmin, requireLoginOnStartup, pushToast]);

  const handleToggleRequireLoginOnStartup = async (next: boolean) => {
    setRequireLoginOnStartup(next);
    try {
      if (next) localStorage.setItem(STORAGE_KEYS.requireLoginOnStartup, '1');
      else localStorage.removeItem(STORAGE_KEYS.requireLoginOnStartup);
    } catch {
      // Ignore storage failure
    }

    if (firebaseUser && firebaseUser.emailVerified && isCurrentUserAdmin) {
      setAuthPolicySaving(true);
      try {
        await saveGlobalAuthPolicy(firebaseUser, next);
        globalAuthPolicyRef.current = next;
        pushToast(
          'success',
          next ? 'Global Login Lock ON (All Devices)' : 'Global Login Lock OFF (All Devices)',
          next
            ? 'Ab kisi bhi PC ya mobile browser me app kholne par pehle verified User Login zaroori hoga.'
            : 'Ab sabhi devices par bina forced login ke bhi desk khulega.'
        );
      } catch (err) {
        pushToast(
          'error',
          'Cloud Policy Sync Failed',
          err instanceof Error
            ? err.message
            : 'Sirf local browser update hua — Cloud rules ya network check karein.'
        );
      } finally {
        setAuthPolicySaving(false);
      }
      return;
    }

    pushToast(
      'warning',
      next ? 'Sirf Is Browser Par Lock ON Hua' : 'Sirf Is Browser Par Lock OFF Hua',
      `Mobile aur doosre PCs par apply karne ke liye pehle Admin (${BOOTSTRAPPED_ADMIN_EMAIL}) se Sign In karke ye toggle dabayein.`
    );
  };

  const isFileProtocolApp =
    typeof window !== 'undefined' && window.location.protocol === 'file:';

  const showStartupAuthGate = Boolean(
    requireLoginOnStartup &&
      !isFileProtocolApp &&
      authInitialized &&
      authPolicyLoaded &&
      !isCheckingQrUrl &&
      !qrStandaloneMode &&
      !qrUrlError &&
      (!firebaseUser || !firebaseUser.emailVerified)
  );

  const handleManualPushCloud = async () => {
    if (!firebaseUser || !cloudWorkspace?.workspaceId) return;
    setSyncBusy(true);
    clearCloudWriteQuotaPause();
    await resumeFirestoreNetwork();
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
        shardCountsRef.current.archive,
        { bypassQuotaPause: true, includePendingShards: true, includeActivityLog: true }
      );
      shardCountsRef.current = {
        pending: counts.pendingShardCount,
        archive: counts.archiveShardCount,
      };
      lastPushedPendingDigestRef.current = computePendingOrdersDigest(cleanedData);
      lastPendingSyncPushAtRef.current = Date.now();
      clearLocalResetWatermark();
      setCloudQuotaPausedUntilMs(0);
      quotaToastShownRef.current = false;
      pushToast(
        'success',
        'Synced to Cloud',
        counts.writtenShards === 0
          ? 'Cloud is already up to date — zero redundant writes needed.'
          : 'All connected PCs now have your latest dispatch data.'
      );
    } catch (err) {
      if (isQuotaExceededFirestoreError(err)) {
        setCloudQuotaPausedUntilMs(getCloudWritePausedUntilMs());
        pushToast(
          'warning',
          'Cloud Daily Write Quota Full',
          'Firestore free daily write quota abhi full hai. Local browser desk me kaam safe hai — midnight Pacific reset ke baad ya Firebase Console se upgrade karke Sync Now karein.'
        );
      } else {
        pushToast(
          'error',
          'Sync Failed',
          err instanceof Error ? err.message : 'Unable to sync to cloud.'
        );
      }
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
      lastCloudDigestRef.current = '';
      shardCountsRef.current = { pending: 0, archive: 0 };
      setUserProfile((prev) =>
        prev ? { ...prev, activeWorkspaceId: joined.workspaceId } : prev
      );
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

  const seedDemandMetaFromVehicle = useCallback(
    (demandId: string, vehNo: string, seededRecords?: ArchiveRecord[]) => {
      const cleanVehNoSpace = vehNo.trim().toUpperCase().replace(/\s+/g, '');
      const canonicalKey = normalizeDemandMetaKey(demandId) || demandId.trim();
      if (!canonicalKey || !cleanVehNoSpace) return;
      const hit = opsConfigRef.current.vehicleDirectory.find(
        (v) => v.vehicleNo.trim().toUpperCase().replace(/\s+/g, '') === cleanVehNoSpace
      );
      if (!hit) return;

      let computedMt = hit.defaultCapacityMt || 0;
      if (seededRecords && seededRecords.length > 0) {
        const kg = seededRecords.reduce(
          (sum, r) =>
            sum +
            (Number(r.qty) || 0) * parseUnitWeightKg(r.productDescription, defaultBagWeightKg || 50).kg,
          0
        );
        if (kg > 0) computedMt = kg / 1000;
      }

      const freightAmount =
        hit.freightRate > 0
          ? hit.freightMode === 'PER_MT'
            ? Math.round(hit.freightRate * computedMt)
            : hit.freightMode === 'PER_BAG'
            ? Math.round(hit.freightRate * 20 * computedMt)
            : hit.freightRate
          : 0;

      setDemandMeta((prev) => {
        if (getDemandMetaEntry(prev, canonicalKey)) return prev;
        return {
          ...prev,
          [canonicalKey]: {
            driverName: hit.driverName || '',
            driverMobile: hit.driverMobile || '',
            transporterName: hit.transporterName || '',
            lrChallanNo: '',
            truckCapacityMt: hit.defaultCapacityMt || 0,
            maxBags: hit.maxBags || 0,
            freightMode: hit.freightMode || 'FIXED',
            freightRate: hit.freightRate || 0,
            freightAmount,
          },
        };
      });
    },
    [defaultBagWeightKg]
  );

  const recordVehicleNoInDirectory = useCallback(
    (
      vehNo: string,
      _preferredRoute?: string,
      freightOverride?: { freightMode: 'FIXED' | 'PER_MT' | 'PER_BAG'; freightRate: number }
    ) => {
      void _preferredRoute;
      const cleanVeh = (vehNo || '').trim().toUpperCase().replace(/\s+/g, '');
      if (!cleanVeh || cleanVeh.length < 4) return;
      setOpsConfig((prev) => {
        const idx = prev.vehicleDirectory.findIndex(
          (v) => v.vehicleNo.trim().toUpperCase().replace(/\s+/g, '') === cleanVeh
        );
        if (idx >= 0) {
          const cur = prev.vehicleDirectory[idx];
          if (
            freightOverride &&
            freightOverride.freightRate > 0 &&
            ((cur.freightRate || 0) !== freightOverride.freightRate ||
              cur.freightMode !== freightOverride.freightMode)
          ) {
            const nextDir = [...prev.vehicleDirectory];
            nextDir[idx] = {
              ...cur,
              freightMode: freightOverride.freightMode,
              freightRate: freightOverride.freightRate,
            };
            return { ...prev, vehicleDirectory: nextDir };
          }
          return prev;
        }
        const newEntry: VehicleDirectoryEntry = {
          id: `veh_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
          vehicleNo: cleanVeh,
          transporterName: '',
          driverName: '',
          driverMobile: '',
          defaultCapacityMt: 0,
          maxBags: 0,
          freightMode: freightOverride?.freightMode || 'FIXED',
          freightRate: freightOverride?.freightRate || 0,
        };
        return {
          ...prev,
          vehicleDirectory: [...prev.vehicleDirectory, newEntry],
        };
      });
    },
    []
  );

  const runWithSupervisorPin = useCallback(
    (actionTitle: string, actionDescription: string, onVerified: () => void) => {
      const activePin = (opsConfigRef.current.supervisorPin || '').trim();
      if (!/^\d{4,6}$/.test(activePin)) {
        onVerified();
        return;
      }
      setPinVerifyRequest({
        actionTitle,
        actionDescription,
        onVerified,
      });
      setSupervisorPinModalMode('verify');
    },
    []
  );

  const applyLogisticsMetaUpdate = useCallback(
    (demandId: string, patch: Partial<DemandLogisticsMeta>) => {
      const cleanId = (demandId || '').trim();
      if (!cleanId) return;
      const canonicalKey = normalizeDemandMetaKey(cleanId) || cleanId;
      const prevMeta = getDemandMetaEntry(demandMetaRef.current, cleanId) || {
        driverName: '',
        driverMobile: '',
        transporterName: '',
        lrChallanNo: '',
        truckCapacityMt: 0,
      };
      const mergedMeta: DemandLogisticsMeta = {
        ...prevMeta,
        ...patch,
        ...(patch.customValues
          ? { customValues: { ...(prevMeta.customValues || {}), ...patch.customValues } }
          : {}),
      };

      setDemandMeta((prev) => {
        const existing = getDemandMetaEntry(prev, cleanId) || {
          driverName: '',
          driverMobile: '',
          transporterName: '',
          lrChallanNo: '',
          truckCapacityMt: 0,
        };
        const nextMap: Record<string, DemandLogisticsMeta> = {};
        for (const [k, v] of Object.entries(prev)) {
          if (normalizeDemandMetaKey(k) !== canonicalKey) {
            nextMap[k] = v;
          }
        }
        nextMap[canonicalKey] = {
          ...existing,
          ...patch,
          ...(patch.customValues
            ? { customValues: { ...(existing.customValues || {}), ...patch.customValues } }
            : {}),
        };
        return nextMap;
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
            (r) => r.demandId.trim().toUpperCase() === canonicalKey
          )?.vehicleNo || ''
        )
          .trim()
          .toUpperCase();
        const resolvedVehNoSpace = resolvedVeh.replace(/\s+/g, '');

        if (
          resolvedVehNoSpace &&
          (mergedMeta.driverName.trim() ||
            mergedMeta.driverMobile.trim() ||
            mergedMeta.transporterName.trim() ||
            (Number(mergedMeta.truckCapacityMt) || 0) > 0)
        ) {
          setOpsConfig((prev) => {
            const idx = prev.vehicleDirectory.findIndex(
              (v) => v.vehicleNo.trim().toUpperCase().replace(/\s+/g, '') === resolvedVehNoSpace
            );
            const existingEntry = idx >= 0 ? prev.vehicleDirectory[idx] : null;
            const nextEntry = {
              id:
                existingEntry?.id ||
                `veh_${resolvedVehNoSpace.replace(/[^A-Z0-9]/g, '')}_${Date.now().toString(36).slice(-4)}`,
              vehicleNo: existingEntry?.vehicleNo || resolvedVehNoSpace,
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
        const STAGE_LABELS: Record<DockStageId, string> = {
          PLANNED: '1. Planned',
          GATE_IN: '2. Gate In',
          LOADING: '3. Loading',
          KANTA: '4. At Kanta',
          OUT: '5. Dispatched OUT',
        };
        const stageLabel = STAGE_LABELS[patch.dockStage] || patch.dockStage;
        appendActivityLog(
          'STAGE_UPDATED',
          `Dock Stage → ${stageLabel}`,
          `Demand ${cleanId} moved to stage ${stageLabel}`
        );
        pushToastRef.current(
          'success',
          `Stage → ${stageLabel}`,
          `Demand ${cleanId} updated to ${stageLabel}.`
        );
      }
    },
    [appendActivityLog]
  );

  const handleUpdateLogisticsMeta = useCallback(
    (demandId: string, patch: Partial<DemandLogisticsMeta>) => {
      if (!demandId) return;
      if (patch.isLocked === false && isDemandIdLocked(demandId)) {
        runWithSupervisorPin(
          `Unlock Demand ${demandId}`,
          'SAP Punched / Locked demand ko edit karne ke liye 4-digit Supervisor PIN darj karein.',
          () => applyLogisticsMetaUpdate(demandId, patch)
        );
        return;
      }
      applyLogisticsMetaUpdate(demandId, patch);
    },
    [isDemandIdLocked, runWithSupervisorPin, applyLogisticsMetaUpdate]
  );

  // #5 1-Click Global Action Undo (last 5 workspace changes)
  const recordActionUndoSnapshot = useCallback((label: string, detail: string) => {
    setUndoSnapshots((prev) =>
      pushUndoSnapshotToList(prev, {
        label,
        detail,
        archive: archiveRef.current,
        demandMeta: demandMetaRef.current,
        colorCounter: colorCounterRef.current,
      })
    );
  }, []);

  const handleRestoreUndoSnapshot = useCallback(
    (snapId: string) => {
      const target = undoSnapshots.find((s) => s.id === snapId);
      if (!target) return;
      archiveRef.current = target.archive;
      demandMetaRef.current = target.demandMeta;
      colorCounterRef.current = target.colorCounter;
      setArchive(target.archive);
      setDemandMeta(target.demandMeta);
      setColorCounter(target.colorCounter);
      setUndoSnapshots((prev) => removeUndoSnapshotFromList(prev, snapId));
      setShowUndoPopover(false);
      if (currentMatrix && !currentMatrix.isMultiDemand) {
        const refreshed = buildDemandMatrixFromArchiveIds(target.archive, [currentMatrix.demandId]);
        if (refreshed) {
          const enriched = enrichMatrixOrderMetadata(refreshed, cleanedRef.current, target.archive);
          setCurrentMatrix(enriched);
          setBaselineMatrix(enriched);
        } else {
          setCurrentMatrix(null);
          setBaselineMatrix(null);
        }
        setUndoStack([]);
        setHasUnsavedEdits(false);
      }
      appendActivityLog('UNDO_ACTION', `Undid: ${target.label}`, target.detail);
      pushToast('success', `Undo Restored: ${target.label}`, target.detail);
    },
    [undoSnapshots, currentMatrix, appendActivityLog, pushToast]
  );

  // #2 Short-Name / Nickname & Vehicle Warnings Handlers (with Auto Easy & Unique Generation)
  useEffect(() => {
    setShortNameAliases((prev) => {
      const res = ensureAutoShortNameAliases({
        cleanedData,
        archive,
        partyRouteMaster: opsConfig.partyRouteMaster || [],
        currentAliases: prev,
        dismissed: dismissedShortNamesRef.current,
      });
      if (res.addedMaterials === 0 && res.addedParties === 0) return prev;
      return saveShortNameAliases(res.nextAliases);
    });
  }, [cleanedData, archive, opsConfig.partyRouteMaster]);

  const handleSaveShortNameAliases = useCallback((next: ShortNameAliases) => {
    const curDismissed = dismissedShortNamesRef.current;
    const savedMatKeys = new Set(Object.keys(next.materials || {}).map((k) => normalizeAliasCode(k)));
    const savedPartyKeys = new Set(Object.keys(next.parties || {}).map((k) => normalizeAliasCode(k)));
    const filteredDismissed = {
      materials: curDismissed.materials.filter((k) => !savedMatKeys.has(k)),
      parties: curDismissed.parties.filter((k) => !savedPartyKeys.has(k)),
    };
    dismissedShortNamesRef.current = saveDismissedShortNameKeys(filteredDismissed);
    const clean = saveShortNameAliases(next);
    setShortNameAliases(clean);
  }, []);

  const handleDeleteShortNameAlias = useCallback(
    (kind: 'materials' | 'parties', rawKey: string) => {
      const normKey = normalizeAliasCode(rawKey);
      if (!normKey) return;
      const curDismissed = dismissedShortNamesRef.current;
      const nextDismissed = {
        materials:
          kind === 'materials'
            ? [...curDismissed.materials, normKey]
            : curDismissed.materials,
        parties:
          kind === 'parties' ? [...curDismissed.parties, normKey] : curDismissed.parties,
      };
      dismissedShortNamesRef.current = saveDismissedShortNameKeys(nextDismissed);
      setShortNameAliases((prev) => {
        const nextMap = { ...(prev[kind] || {}) };
        delete nextMap[normKey];
        delete nextMap[rawKey];
        return saveShortNameAliases({ ...prev, [kind]: nextMap });
      });
    },
    []
  );

  const handleAutoGenerateAliases = useCallback(
    (scope: 'missing' | 'all' | 'materials_all' | 'parties_all') => {
      const forceMats = scope === 'all' || scope === 'materials_all';
      const forceParties = scope === 'all' || scope === 'parties_all';
      const curDismissed = dismissedShortNamesRef.current;
      const nextDismissed = {
        materials: scope === 'all' || scope === 'materials_all' || scope === 'missing' ? [] : curDismissed.materials,
        parties: scope === 'all' || scope === 'parties_all' || scope === 'missing' ? [] : curDismissed.parties,
      };
      dismissedShortNamesRef.current = saveDismissedShortNameKeys(nextDismissed);
      const res = ensureAutoShortNameAliases({
        cleanedData,
        archive,
        partyRouteMaster: opsConfig.partyRouteMaster || [],
        currentAliases: shortNameAliases,
        dismissed: nextDismissed,
        forceRegenerateMaterials: forceMats,
        forceRegenerateParties: forceParties,
      });
      const clean = saveShortNameAliases(res.nextAliases);
      setShortNameAliases(clean);
      const matTotal = Object.keys(clean.materials).length;
      const partyTotal = Object.keys(clean.parties).length;
      pushToast(
        'success',
        'Auto Unique Short Names Updated',
        `${matTotal} Material short tags aur ${partyTotal} Party nicknames 100% unique & ready hain.`
      );
    },
    [cleanedData, archive, opsConfig.partyRouteMaster, shortNameAliases, pushToast]
  );

  const handleSaveVehicleWarnings = useCallback(
    (next: Record<string, VehicleWarningEntry>) => {
      const clean = saveVehicleWarnings(next);
      setVehicleWarnings(clean);
    },
    []
  );

  // Carry-Forward Queue list for Quick Input Priority Banner
  const yesterdayCarryForwardItems = useMemo(() => {
    const todayIso = localDateIso();
    const summaries = getDistinctDemandSummaries(archive);
    const items: Array<{
      demandId: string;
      vehicleNo: string;
      colorCode: string;
      dateIso: string;
      bags: number;
      kind: 'POSTPONED' | 'SHORT_CUT';
      drTokens: string[];
      reason?: string;
    }> = [];
    for (const s of summaries) {
      const isPunched =
        Boolean(s.sapObdNo?.trim()) ||
        (s.status || '').trim().toUpperCase().startsWith('SAP PUNCHED');
      if (isPunched) continue;
      const meta = getDemandMetaEntry(demandMeta, s.demandId);
      if (meta?.carryForwardStatus === 'CLEARED_NEXT_DAY') continue;
      const dIso = normalizeDateIso(s.dateTime) || todayIso;
      const isPostponed =
        meta?.carryForwardStatus === 'POSTPONED_HOLD' || isHoldPlaceholderVehicle(s.vehicleNo);
      const isEarlierPending = dIso < todayIso;
      if (!isPostponed && !isEarlierPending) continue;
      const lines = archive.filter((r) => r.demandId === s.demandId);
      const drTokens = uniqueNonEmpty(
        lines.map((r) => (r.drCode || r.agNo || r.salesOrder || '').trim().toUpperCase())
      );
      items.push({
        demandId: s.demandId,
        vehicleNo: s.vehicleNo,
        colorCode: s.colorCode,
        dateIso: meta?.postponedFromDate || dIso,
        bags: s.totalQty,
        kind: isPostponed ? 'POSTPONED' : 'SHORT_CUT',
        drTokens,
        reason: meta?.carryForwardReason || (isHoldPlaceholderVehicle(s.vehicleNo) ? 'Truck Pending (Hold)' : undefined),
      });
    }
    return items.sort((a, b) => b.dateIso.localeCompare(a.dateIso));
  }, [archive, demandMeta]);

  const markDemandsClearedIfCarryForward = useCallback((demandIds: string[]) => {
    const todayIso = localDateIso();
    const idSet = new Set(demandIds.map((id) => id.trim().toUpperCase()).filter(Boolean));
    if (idSet.size === 0) return;
    const archList = archiveRef.current;
    setDemandMeta((prev) => {
      let changed = false;
      const next = { ...prev };
      for (const idUp of idSet) {
        const existing = getDemandMetaEntry(next, idUp);
        const lines = archList.filter((r) => r.demandId.trim().toUpperCase() === idUp);
        const origDate = normalizeDateIso(lines[0]?.dateTime);
        const wasHoldOrEarlier =
          existing?.carryForwardStatus === 'POSTPONED_HOLD' ||
          isHoldPlaceholderVehicle(lines[0]?.vehicleNo) ||
          (Boolean(origDate) && origDate < todayIso);
        if (wasHoldOrEarlier && existing?.carryForwardStatus !== 'CLEARED_NEXT_DAY') {
          const canonicalKey = normalizeDemandMetaKey(idUp) || idUp;
          next[canonicalKey] = {
            driverName: existing?.driverName || '',
            driverMobile: existing?.driverMobile || '',
            transporterName: existing?.transporterName || '',
            lrChallanNo: existing?.lrChallanNo || '',
            truckCapacityMt: existing?.truckCapacityMt || 0,
            ...(existing || {}),
            postponedFromDate: existing?.postponedFromDate || origDate || todayIso,
            carryForwardStatus: 'CLEARED_NEXT_DAY',
            clearedDateIso: todayIso,
          };
          changed = true;
        }
      }
      if (!changed) return prev;
      demandMetaRef.current = next;
      return next;
    });
  }, []);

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
      const stage = getDemandMetaEntry(demandMeta, did)?.dockStage || 'PLANNED';
      if (stage !== 'OUT') activeYardCount += 1;
    });

    const waitingGateCount = (opsConfig.gateQueue || []).filter(
      (g) => g.status === 'WAITING'
    ).length;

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
      waitingGateCount,
    };
  }, [
    cleanedData,
    archive,
    currentMatrix,
    opsConfig.millPipeline,
    opsConfig.productionReceipts,
    opsConfig.gateQueue,
    demandMeta,
  ]);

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
    () =>
      activeTab === 'sap_punch'
        ? buildSapPunchList(
            currentMatrix ? enrichMatrixOrderMetadata(currentMatrix, cleanedData, archive) : null
          )
        : [],
    [activeTab, currentMatrix, cleanedData, archive]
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

  const executeResetPendingOrdersOnly = useCallback(
    (_clearAllPendingSignatures = false) => {
      const removedCount = cleanedRef.current.length;
      markDemoDismissedLocally();
      saveLocalResetWatermark('pending');
      cleanedRef.current = [];
      setCleanedData([]);
      writeStorageSafe(STORAGE_KEYS.cleaned, JSON.stringify([]));
      try {
        localStorage.removeItem(STORAGE_KEYS.pendingBaseline);
        localStorage.removeItem(STORAGE_KEYS.pendingDiff);
        localStorage.removeItem(STORAGE_KEYS.activePendingBatchId);
      } catch {
        // Ignore storage removal errors
      }
      activePendingBatchIdRef.current = '';
      setActivePendingBatchId('');
      setPendingBatches((prev) => {
        const usedBatchIds = new Set(
          archiveRef.current.map((r) => (r.pendingBatchId || '').trim()).filter(Boolean)
        );
        const kept = prev.filter((b) => usedBatchIds.has(b.batchId));
        pendingBatchesRef.current = kept;
        return kept;
      });
      setPendingDiff(null);
      setShowPendingDiffModal(false);
      setPendingReuploadState(null);
      setLastPendingCleanStats(null);
      setLastPendingImportFileName('');
      setLastUnmatchedTokens([]);
      watchEpochRef.current += 1;
      const seenMap = loadProcessedWatchSignatures();
      let changed = false;
      for (const [sig, rec] of Object.entries(seenMap)) {
        if (getWatchProcessedKind(rec) === 'error') {
          delete seenMap[sig];
          changed = true;
        }
      }
      if (changed) saveProcessedWatchSignatures(seenMap);
      watchSessionSkipRef.current.clear();
      watchErrorRetryRef.current.clear();
      watchFirstSeenRef.current.clear();
      saveWatchResetCutoff({ pending: true });
      void markCurrentFolderFilesSeenRef.current().then((seenCount) => {
        if (seenCount > 0) clearWatchResetCutoff('pending');
      });
      appendActivityLog(
        'PENDING_RESET',
        'All Pending Orders Reset',
        `Cleared ${removedCount} pending order row(s). Demand Archive, Colour Counter & FG Stock preserved.`
      );
      pushToast(
        'success',
        'Pending Orders Reset',
        `Saare Pending Orders (${removedCount} rows) reset ho gaye hain. Demand Archive & FG Stock bilkul safe hai — nayi SAP file drop ya Import karne par sync hogi.`
      );
    },
    [appendActivityLog, pushToast, writeStorageSafe]
  );

  const executeClearPendingAndArchive = useCallback(() => {
    const demoLabel = isDemoData;
    markDemoDismissedLocally();
    saveLocalResetWatermark('pending_archive');
    cleanedRef.current = [];
    setCleanedData([]);
    writeStorageSafe(STORAGE_KEYS.cleaned, JSON.stringify([]));
    archiveRef.current = [];
    setArchive([]);
    writeStorageSafe(STORAGE_KEYS.archive, JSON.stringify([]));
    pendingBatchesRef.current = [];
    setPendingBatches([]);
    activePendingBatchIdRef.current = '';
    setActivePendingBatchId('');
    setDemandMeta({});
    setCurrentMatrix(null);
    setUndoStack([]);
    setHasUnsavedEdits(false);
    setPendingDiff(null);
    setShowPendingDiffModal(false);
    setPendingReuploadState(null);
    setLastPendingCleanStats(null);
    setLastPendingImportFileName('');
    try {
      localStorage.removeItem(STORAGE_KEYS.pendingBaseline);
      localStorage.removeItem(STORAGE_KEYS.pendingDiff);
      localStorage.removeItem(STORAGE_KEYS.pendingBatches);
      localStorage.removeItem(STORAGE_KEYS.activePendingBatchId);
    } catch {
      // Ignore storage removal errors
    }
    setVehicleNo('');
    setRawParties('');
    setRouteFilter('');
    setPlanMode('ALL');
    setQuickPosCode('');
    setLastUnmatchedTokens([]);
    watchEpochRef.current += 1;
    watchSessionSkipRef.current.clear();
    watchErrorRetryRef.current.clear();
    watchFirstSeenRef.current.clear();
    saveWatchResetCutoff({ pending: true });
    setWatchScanHint('Workspace cleared — nayi/updated SAP file save hone par auto-sync hogi.');
    void markCurrentFolderFilesSeenRef.current().then((seenCount) => {
      if (seenCount > 0) clearWatchResetCutoff('pending');
    });
    pushToast(
      'success',
      demoLabel ? 'Demo Data Removed' : 'Workspace Cleared',
      'Pending Orders & Demand Archive cleared. Nayi SAP file import karein ya folder me nayi file save karein.'
    );
  }, [isDemoData, pushToast, writeStorageSafe]);

  // REMOVE DEMO DATA / RESET & CLEAR DATA OPTIONS
  const handleRemoveDemoOrResetData = () => {
    const hasArchive = archive.length > 0;
    runWithSupervisorPin(
      isDemoData ? 'Remove Demo Data' : 'Reset / Clear Data',
      'Pending Orders ya Demand Archive reset/clear karne ke liye Supervisor PIN verify karein.',
      () => {
        if (isDemoData && !hasArchive) {
          setConfirmPrompt({
            title: 'Remove Demo Data',
            message: `Saara demo sample pending orders data (${cleanedData.length} rows) remove ho jayega aur workspace bilkul clean ho jayega. Refresh karne par bhi demo data wapas nahi aayega. Continue?`,
            confirmLabel: 'Remove Demo Data',
            tone: 'danger',
            onConfirm: () => {
              setConfirmPrompt(null);
              executeClearPendingAndArchive();
            },
          });
          return;
        }
        setShowResetDataModal(true);
      }
    );
  };

  const handleClearCleanedData = () => {
    if (cleanedData.length === 0) return;
    runWithSupervisorPin(
      isDemoData ? 'Remove Demo Pending Orders' : 'Clear Pending Orders',
      'Pending Orders list clear karne ke liye Supervisor PIN darj karein.',
      () => {
        setConfirmPrompt({
          title: isDemoData ? 'Remove Demo Pending Orders' : 'Clear Pending Orders',
          message: `Pending Orders (Cleaned_Data) se saari ${cleanedData.length} rows hata di jayengi.${
            archive.length > 0 ? '\nAapka Demand Archive safe rahega.' : ''
          } Continue?`,
          confirmLabel: isDemoData ? 'Remove Demo Data' : 'Clear Pending Orders',
          tone: 'danger',
          onConfirm: () => {
            setConfirmPrompt(null);
            executeResetPendingOrdersOnly(isDemoData);
          },
        });
      }
    );
  };

  // HARD RESET EVERYTHING (ALL DATA + COLOUR CODE CLR-001 + FG STOCK + BACKUPS + CLOUD)
  const handleHardResetEverything = () => {
    const cloudHint =
      firebaseUser && cloudWorkspace
        ? `\n• Connected Cloud Workspace (${cloudWorkspace.joinCode}) bhi poori tarah reset hoga.`
        : '';
    runWithSupervisorPin(
      'Hard Reset Everything',
      'Saara workspace data, Archive, FG Stock, Backups aur Colour Counter reset karne ke liye Supervisor PIN darj karein.',
      () => {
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
        markDemoDismissedLocally();
        saveLocalResetWatermark('hard');
        const emptyOps = createEmptyWorkspaceOpsConfig();
        const emptyDigest = computeSyncDigest([], [], 0, 50, {}, [], emptyOps);
        lastCloudDigestRef.current = emptyDigest;
        lastPushedCoreDigestRef.current = emptyDigest;
        lastPushedPendingDigestRef.current = '0';
        colorCounterRef.current = 0;
        bagWeightRef.current = 50;
        markApplyingRemote(1200);

        writeStorageSafe(STORAGE_KEYS.cleaned, JSON.stringify([]));
        writeStorageSafe(STORAGE_KEYS.archive, JSON.stringify([]));
        writeStorageSafe(STORAGE_KEYS.colorCounter, JSON.stringify(0));
        writeStorageSafe(STORAGE_KEYS.backups, JSON.stringify([]));
        writeStorageSafe(STORAGE_KEYS.autoSave, JSON.stringify(true));
        writeStorageSafe(STORAGE_KEYS.demandMeta, JSON.stringify({}));
        writeStorageSafe(STORAGE_KEYS.bagWeightKg, JSON.stringify(50));
        writeStorageSafe(STORAGE_KEYS.fgStock, JSON.stringify([]));
        writeStorageSafe(STORAGE_KEYS.fgDeductionMode, JSON.stringify('UNPUNCHED'));
        writeStorageSafe(STORAGE_KEYS.opsConfig, JSON.stringify(emptyOps));
        try {
          localStorage.removeItem(STORAGE_KEYS.pendingBaseline);
          localStorage.removeItem(STORAGE_KEYS.pendingDiff);
          localStorage.removeItem(STORAGE_KEYS.fgDiff);
          localStorage.removeItem(STORAGE_KEYS.pendingBatches);
          localStorage.removeItem(STORAGE_KEYS.activePendingBatchId);
        } catch {
          // Ignore storage removal errors
        }

        watchHardResetInProgressRef.current = true;
        watchEpochRef.current += 1;
        cleanedRef.current = [];
        setCleanedData([]);
        archiveRef.current = [];
        setArchive([]);
        pendingBatchesRef.current = [];
        setPendingBatches([]);
        activePendingBatchIdRef.current = '';
        setActivePendingBatchId('');
        setColorCounter(0);
        setBackups([]);
        demandMetaRef.current = {};
        setDemandMeta({});
        setDefaultBagWeightKg(50);
        fgStockRef.current = [];
        setFgStock([]);
        setFgDeductionMode('UNPUNCHED');
        opsConfigRef.current = emptyOps;
        setOpsConfig(emptyOps);
        setPendingDiff(null);
        setFgDiff(null);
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

        // Mark existing watch folder files as seen (or guard via reset cutoff if folder is offline)
        // so Hard Reset keeps Pending Orders & FG Stock cleanly at 0; newly saved SAP files will sync.
        saveWatchResetCutoff({ pending: true, fg: true });
        watchSessionSkipRef.current.clear();
        watchErrorRetryRef.current.clear();
        watchFirstSeenRef.current.clear();
        setWatchScanHint('Hard Reset complete — purani folder files ignored; nayi/updated file aane par sync hogi.');
        setWatchLogs([]);
        saveWatchSyncLogs([]);

        const releasePostResetWatchLock = () => {
          void markCurrentFolderFilesSeenRef.current()
            .then((seenCount) => {
              if (seenCount > 0) clearWatchResetCutoff('all');
            })
            .finally(() => {
              watchHardResetInProgressRef.current = false;
              watchEpochRef.current += 1;
            });
        };

        const activeCloudUser = firebaseUser;
        const activeWorkspaceId = cloudWorkspace?.workspaceId;
        const prevPendingCount = shardCountsRef.current.pending;
        const prevArchiveCount = shardCountsRef.current.archive;
        shardCountsRef.current = { pending: 0, archive: 0 };

        if (activeCloudUser && activeWorkspaceId) {
          void hardResetCloudWorkspace(
            activeCloudUser,
            activeWorkspaceId,
            prevPendingCount,
            prevArchiveCount
          )
            .then(() => {
              clearLocalResetWatermark();
              pushToast(
                'success',
                'Hard Reset Complete (Local + Cloud)',
                'Sabhi orders, archive, FG stock, backups aur Colour Code (CLR-001) reset ho chuke hain.'
              );
            })
            .catch((err) => {
              if (isQuotaExceededFirestoreError(err)) {
                setCloudQuotaPausedUntilMs(getCloudWritePausedUntilMs());
                pushToast(
                  'warning',
                  'Local Hard Reset Complete (Cloud Quota Paused)',
                  'Aapke browser me sab kuch zero ho gaya hai. Cloud quota full hone ke kaaran server wipe midnight Pacific reset ke baad ya "Sync Now" se update hoga.'
                );
                return;
              }
              pushToast(
                'error',
                'Cloud Hard Reset Warning',
                err instanceof Error ? err.message : 'Local reset complete, cloud wipe retry needed.'
              );
            })
            .finally(() => {
              releasePostResetWatchLock();
            });
        } else {
          pushToast(
            'success',
            'Hard Reset Complete',
            'Sabhi data, FG stock, backups aur Colour Code (ab CLR-001 se start hoga) poori tarah reset ho gaya hai.'
          );
          releasePostResetWatchLock();
        }
      },
    });
      }
    );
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

    const enteredQuickRate = Math.max(0, Number(quickFreightRate) || 0);
    if (enteredQuickRate > 0 && !quickFreightMode) {
      pushToast(
        'warning',
        'Select Freight Rate Unit',
        'Rate darj kiya hai — kripya ₹/Bag, ₹/MT ya Fixed ₹ select karein.'
      );
      window.dispatchEvent(
        new CustomEvent('gd-quickinput-action', { detail: { action: 'focus-rate' } })
      );
      return;
    }

    const expandedRawParties = expandAliasTokensInInput(rawParties, shortNameAliases);
    const effectiveExpandedInput = expandedRawParties.trim() || quickPosCode.trim();

    if (cleanedData.length === 0) {
      const tokens = tokenizeInSequence(effectiveExpandedInput);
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
      rawParties: expandedRawParties,
      routeFilter,
      cleanedData,
      archive,
      colorCounter,
      planMode,
      posCodeInput: quickPosCode,
      orderDateFilter: selectedOrderDates,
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
            matchesPartyTokenForPlanMode(row, kRaw, kClean, kDigits, planMode)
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
            }${selectedOrderDates.length > 0 ? ' for selected Order Date(s)' : ''}. Matching orders may already be planned in Archive.`
      );
      return;
    }

    recordActionUndoSnapshot(
      `Create ${result.matrix.vehicleNo} (${result.matrix.colorCode})`,
      `${result.matrix.demandId} · ${result.matrix.rows.length} stops`
    );

    const taggedRecords = tagArchiveRecordsWithBatch(result.archiveRecords);
    const enteredRate = Math.max(0, Number(quickFreightRate) || 0);
    const activeFreightMode = quickFreightMode || '';
    setLastUnmatchedTokens(result.unmatchedTokens);
    setArchive((prev) => [...prev, ...taggedRecords]);
    setColorCounter(result.nextColorCounter);
    seedDemandMetaFromVehicle(result.matrix.demandId, result.matrix.vehicleNo, taggedRecords);
    if (enteredRate > 0 && activeFreightMode) {
      const canonicalKey =
        normalizeDemandMetaKey(result.matrix.demandId) || result.matrix.demandId.trim();
      const totalKg = taggedRecords.reduce(
        (sum, r) =>
          sum +
          (Number(r.qty) || 0) *
            parseUnitWeightKg(r.productDescription, defaultBagWeightKg || 50).kg,
        0
      );
      const totalMt = totalKg / 1000;
      const computedFreightAmount =
        activeFreightMode === 'PER_MT'
          ? Math.round(enteredRate * totalMt)
          : activeFreightMode === 'PER_BAG'
          ? Math.round(enteredRate * 20 * totalMt)
          : Math.round(enteredRate);
      const cleanVehNoSpace = result.matrix.vehicleNo.trim().toUpperCase().replace(/\s+/g, '');
      const dirHit = opsConfigRef.current.vehicleDirectory.find(
        (v) => v.vehicleNo.trim().toUpperCase().replace(/\s+/g, '') === cleanVehNoSpace
      );
      setDemandMeta((prev) => {
        const existing = getDemandMetaEntry(prev, canonicalKey);
        return {
          ...prev,
          [canonicalKey]: {
            driverName: existing?.driverName || dirHit?.driverName || '',
            driverMobile: existing?.driverMobile || dirHit?.driverMobile || '',
            transporterName: existing?.transporterName || dirHit?.transporterName || '',
            lrChallanNo: existing?.lrChallanNo || '',
            truckCapacityMt: existing?.truckCapacityMt || dirHit?.defaultCapacityMt || 0,
            maxBags: existing?.maxBags || dirHit?.maxBags || 0,
            ...(existing || {}),
            freightMode: activeFreightMode,
            freightRate: enteredRate,
            freightAmount: computedFreightAmount,
          },
        };
      });
      setRecentQuickFreightPresets((prev) =>
        saveRecentQuickFreightPreset(prev, activeFreightMode, enteredRate)
      );
    }
    if (isHoldPlaceholderVehicle(result.matrix.vehicleNo)) {
      const canonicalKey =
        normalizeDemandMetaKey(result.matrix.demandId) || result.matrix.demandId.trim();
      setDemandMeta((prev) => {
        const existing = getDemandMetaEntry(prev, canonicalKey);
        return {
          ...prev,
          [canonicalKey]: {
            driverName: existing?.driverName || '',
            driverMobile: existing?.driverMobile || '',
            transporterName: existing?.transporterName || '',
            lrChallanNo: existing?.lrChallanNo || '',
            truckCapacityMt: existing?.truckCapacityMt || 0,
            ...(existing || {}),
            carryForwardReason: existing?.carryForwardReason || 'Truck Pending (Hold)',
          },
        };
      });
    } else {
      recordVehicleNoInDirectory(
        result.matrix.vehicleNo,
        result.matrix.route,
        enteredRate > 0 && activeFreightMode
          ? { freightMode: activeFreightMode, freightRate: enteredRate }
          : undefined
      );
    }
    clearQuickInputAutoDraft();
    setRestoredAutoDraftAt(null);
    setCurrentMatrix(result.matrix);
    setBaselineMatrix(result.matrix);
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
      recordVehicleNoInDirectory(currentMatrix.vehicleNo, payload.route || currentMatrix.route);

      let pendingSyncNote = '';
      if (payload.syncToPendingList !== false) {
        const targetIdUp = currentMatrix.demandId.trim().toUpperCase();
        const isDeductedTarget = archive.some(
          (r) => r.demandId.trim().toUpperCase() === targetIdUp && isArchiveDeducted(r)
        );
        const drVal = payload.drCode.trim().toUpperCase();
        const soVal = payload.salesOrder.trim().toUpperCase() || 'MANUAL';
        const posVal = payload.channel === 'POS' ? payload.posCode.trim().toUpperCase() : '';
        const partyVal =
          payload.partyName.trim() ||
          (posVal ? `POS ${posVal}` : drVal || (payload.agNo ? `Agency ${payload.agNo}` : 'Manual Party'));
        const syntheticAppended: ArchiveRecord[] = payload.items
          .filter((it) => (it.productCode || '').trim() && (Number(it.qty) || 0) > 0)
          .map((it, idx) => ({
            id: `syn_${Date.now()}_${idx}`,
            demandId: currentMatrix.demandId,
            dateTime: currentMatrix.dateTime,
            vehicleNo: currentMatrix.vehicleNo,
            route: payload.route.trim().toUpperCase(),
            agNo: payload.agNo.trim().toUpperCase(),
            drCode: drVal,
            salesOrder: soVal,
            partyName: partyVal,
            materialCode: it.productCode.trim().toUpperCase(),
            productDescription: (it.productDescription || it.productCode).trim(),
            qty: Math.max(0, Number(it.qty) || 0),
            status: isDeductedTarget ? 'DEDUCTED' : 'Planned',
            sapObdNo: '',
            colorCode: currentMatrix.colorCode,
            deducted: isDeductedTarget,
            channel: payload.channel,
            posCode: posVal,
            isManual: true,
            lineItemNo: it.lineItemNo?.trim() || undefined,
            distributionChannel: payload.distributionChannel?.trim().toUpperCase() || undefined,
            plantCode: normalizePlantCode(it.plantCode || payload.plantCode) || undefined,
          }));
        const syncRes = syncManualEntryIntoPendingList({
          cleanedData,
          payload,
          projectedArchive: [...archive, ...syntheticAppended],
          isDeductedTarget,
        });
        setCleanedData(syncRes.nextCleanedData);
        if (syncRes.addedLines > 0 || syncRes.updatedLines > 0) {
          pendingSyncNote = ` Synced to Pending Orders List (+${syncRes.addedLines} new / ${syncRes.updatedLines} updated).`;
        }
      }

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
        `Added ${appended.addedQty} qty (${appended.addedProducts} item(s)) to ${currentMatrix.demandId}.${pendingSyncNote}`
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

    const taggedCreatedRecords = tagArchiveRecordsWithBatch(created.archiveRecords);
    const nextArchiveWithCreated = [...archive, ...taggedCreatedRecords];
    setArchive(nextArchiveWithCreated);
    setColorCounter(created.nextColorCounter);
    seedDemandMetaFromVehicle(created.matrix.demandId, created.matrix.vehicleNo, taggedCreatedRecords);
    recordVehicleNoInDirectory(created.matrix.vehicleNo, created.matrix.route);

    let pendingSyncNote = '';
    if (payload.syncToPendingList !== false) {
      const syncRes = syncManualEntryIntoPendingList({
        cleanedData,
        payload,
        projectedArchive: nextArchiveWithCreated,
        isDeductedTarget: false,
      });
      setCleanedData(syncRes.nextCleanedData);
      if (syncRes.addedLines > 0 || syncRes.updatedLines > 0) {
        pendingSyncNote = ` Pending Orders List synced (+${syncRes.addedLines} new / ${syncRes.updatedLines} updated).`;
      }
    }

    setCurrentMatrix(created.matrix);
    setBaselineMatrix(created.matrix);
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
      `Created ${created.matrix.demandId} for ${created.matrix.vehicleNo}. All sheets synced.${pendingSyncNote}`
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

    const taggedManualExcelRecords = tagArchiveRecordsWithBatch(created.archiveRecords);
    setArchive((prev) => [...prev, ...taggedManualExcelRecords]);
    setColorCounter(created.nextColorCounter);
    seedDemandMetaFromVehicle(created.matrix.demandId, created.matrix.vehicleNo, taggedManualExcelRecords);
    recordVehicleNoInDirectory(created.matrix.vehicleNo, created.matrix.route);
    setCurrentMatrix(created.matrix);
    setBaselineMatrix(created.matrix);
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

  const handleBatchQuantityUpdates = (
    updates: Array<{ rowIndex: number; prodKey: string; newQty: number }>
  ) => {
    if (!currentMatrix || currentMatrix.isMultiDemand || updates.length === 0) return;
    if (checkLockedDemandGuard(currentMatrix.demandId)) return;
    pushUndoSnapshot(currentMatrix);
    setCurrentMatrix((prev) => {
      if (!prev || prev.isMultiDemand) return prev;
      const byRow = new Map<number, Array<{ prodKey: string; newQty: number }>>();
      for (const u of updates) {
        if (u.rowIndex < 0 || u.rowIndex >= prev.rows.length) continue;
        const list = byRow.get(u.rowIndex) || [];
        list.push({ prodKey: u.prodKey, newQty: Math.max(0, Math.round(Number(u.newQty) || 0)) });
        byRow.set(u.rowIndex, list);
      }
      if (byRow.size === 0) return prev;
      const nextRows = prev.rows.map((r, idx) => {
        const rowUpdates = byRow.get(idx);
        if (!rowUpdates) return r;
        const nextQuantities = { ...r.quantities };
        for (const item of rowUpdates) {
          nextQuantities[item.prodKey] = item.newQty;
        }
        return { ...r, quantities: nextQuantities };
      });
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

  const handleMatrixInlineRowFieldChange = (rowIndex: number, patch: InlineMatrixRowPatch) => {
    if (!currentMatrix || currentMatrix.isMultiDemand) return;
    if (checkLockedDemandGuard(currentMatrix.demandId)) return;
    pushUndoSnapshot(currentMatrix);

    const hasVeh = patch.vehicleNo !== undefined;
    const cleanVeh = hasVeh ? (patch.vehicleNo || '').trim().toUpperCase() : '';
    const hasRoute = patch.route !== undefined;
    const cleanRoute = hasRoute ? (patch.route || '').trim().toUpperCase() : '';

    setCurrentMatrix((prev) => {
      if (!prev || prev.isMultiDemand) return prev;
      const nextRows = prev.rows.map((r, idx) => {
        if (idx !== rowIndex) {
          return cleanVeh ? { ...r, vehicleNo: cleanVeh } : r;
        }
        const nextChannel = patch.channel !== undefined ? patch.channel : r.channel;
        const nextPosCode =
          patch.posCode !== undefined
            ? nextChannel === 'POS'
              ? patch.posCode.trim().toUpperCase()
              : ''
            : nextChannel === 'POS'
            ? r.posCode || ''
            : '';
        return {
          ...r,
          vehicleNo: hasVeh ? cleanVeh : r.vehicleNo,
          route: hasRoute ? cleanRoute : r.route,
          agNo: patch.agNo !== undefined ? patch.agNo.trim().toUpperCase() : r.agNo,
          drCode: patch.drCode !== undefined ? patch.drCode.trim().toUpperCase() : r.drCode,
          salesOrder:
            patch.salesOrder !== undefined ? patch.salesOrder.trim().toUpperCase() : r.salesOrder,
          orderDate:
            patch.orderDate !== undefined
              ? normalizeDateIso(patch.orderDate) || patch.orderDate.trim() || undefined
              : r.orderDate,
          partyName:
            patch.partyName !== undefined ? patch.partyName.trim() : r.partyName,
          channel: nextChannel,
          posCode: nextPosCode,
          distributionChannel:
            patch.distributionChannel !== undefined
              ? patch.distributionChannel.trim().toUpperCase()
              : r.distributionChannel,
          ...(patch.plantCode !== undefined
            ? (() => {
                const cleanPlant = normalizePlantCode(patch.plantCode);
                if (!cleanPlant) {
                  return { plantCode: undefined, plantCodes: undefined };
                }
                const nextPlants: Record<string, string> = {};
                prev.products.forEach((prod) => {
                  if ((Number(r.quantities[prod.key]) || 0) > 0) {
                    nextPlants[prod.key] = cleanPlant;
                  }
                });
                return {
                  plantCode: cleanPlant,
                  plantCodes: Object.keys(nextPlants).length > 0 ? nextPlants : undefined,
                };
              })()
            : {}),
        };
      });

      const uniqueRoutes = Array.from(
        new Set(nextRows.map((r) => (r.route || '').trim().toUpperCase()).filter(Boolean))
      );
      const nextMatrixRoute =
        hasRoute && uniqueRoutes.length === 1
          ? uniqueRoutes[0]
          : hasRoute && uniqueRoutes.length > 1
          ? 'MULTI'
          : prev.route;

      const { rows: annotated } = annotateMultiSalesOrders(nextRows);
      return {
        ...prev,
        vehicleNo: cleanVeh || prev.vehicleNo,
        route: nextMatrixRoute,
        rows: annotated,
      };
    });

    if (cleanVeh) {
      recordVehicleNoInDirectory(cleanVeh, cleanRoute || currentMatrix.route);
    }

    setHasUnsavedEdits(true);
    const editedLabel = hasVeh
      ? `Vehicle No -> ${cleanVeh || 'Cleared'}`
      : hasRoute
      ? `Route -> ${cleanRoute || '—'}`
      : patch.salesOrder !== undefined
      ? `Sales Order -> ${patch.salesOrder.trim().toUpperCase() || '—'}`
      : patch.orderDate !== undefined
      ? `SO Date -> ${normalizeDateIso(patch.orderDate) || patch.orderDate || '—'}`
      : patch.agNo !== undefined
      ? `Agency No -> ${patch.agNo.trim().toUpperCase() || '—'}`
      : patch.drCode !== undefined
      ? `DR Code -> ${patch.drCode.trim().toUpperCase() || '—'}`
      : patch.distributionChannel !== undefined
      ? `Dist. Channel -> ${patch.distributionChannel.trim().toUpperCase() || '—'}`
      : patch.plantCode !== undefined
      ? `Plant Code -> ${normalizePlantCode(patch.plantCode) || '—'}`
      : patch.partyName !== undefined
      ? `Party Name -> ${patch.partyName.trim() || 'Cleared'}`
      : 'Channel / POS';

    pushToast(
      'success',
      `Line #${rowIndex + 1} Updated`,
      autoSaveEnabled
        ? `${editedLabel} — auto-saving under ${currentMatrix.colorCode}.`
        : `${editedLabel} updated. Click "2. Save Edited Demand" to persist.`
    );
  };

  const handleFillRowFieldDown = (startRowIndex: number, patch: InlineMatrixRowPatch) => {
    if (!currentMatrix || currentMatrix.isMultiDemand) return;
    if (checkLockedDemandGuard(currentMatrix.demandId)) return;
    if (startRowIndex < 0 || startRowIndex >= currentMatrix.rows.length) return;
    pushUndoSnapshot(currentMatrix);

    const hasVeh = patch.vehicleNo !== undefined;
    const cleanVeh = hasVeh ? (patch.vehicleNo || '').trim().toUpperCase() : '';
    const hasRoute = patch.route !== undefined;
    const cleanRoute = hasRoute ? (patch.route || '').trim().toUpperCase() : '';

    setCurrentMatrix((prev) => {
      if (!prev || prev.isMultiDemand) return prev;
      const nextRows = prev.rows.map((r, idx) => {
        if (idx < startRowIndex) {
          return hasVeh && cleanVeh ? { ...r, vehicleNo: cleanVeh } : r;
        }
        return {
          ...r,
          ...(hasVeh ? { vehicleNo: cleanVeh } : {}),
          ...(hasRoute ? { route: cleanRoute } : {}),
          ...(patch.orderDate !== undefined
            ? {
                orderDate:
                  normalizeDateIso(patch.orderDate) || patch.orderDate.trim() || undefined,
              }
            : {}),
          ...(patch.distributionChannel !== undefined
            ? { distributionChannel: patch.distributionChannel.trim().toUpperCase() }
            : {}),
          ...(patch.plantCode !== undefined
            ? (() => {
                const cleanPlant = normalizePlantCode(patch.plantCode);
                if (!cleanPlant) {
                  return { plantCode: undefined, plantCodes: undefined };
                }
                const nextPlants: Record<string, string> = {};
                prev.products.forEach((prod) => {
                  if ((Number(r.quantities[prod.key]) || 0) > 0) {
                    nextPlants[prod.key] = cleanPlant;
                  }
                });
                return {
                  plantCode: cleanPlant,
                  plantCodes: Object.keys(nextPlants).length > 0 ? nextPlants : undefined,
                };
              })()
            : {}),
        };
      });

      const uniqueRoutes = Array.from(
        new Set(nextRows.map((r) => (r.route || '').trim().toUpperCase()).filter(Boolean))
      );
      const nextMatrixRoute =
        hasRoute && uniqueRoutes.length === 1
          ? uniqueRoutes[0]
          : hasRoute && uniqueRoutes.length > 1
          ? 'MULTI'
          : prev.route;

      return {
        ...prev,
        vehicleNo: cleanVeh || prev.vehicleNo,
        route: nextMatrixRoute,
        rows: nextRows,
      };
    });
    if (cleanVeh) {
      recordVehicleNoInDirectory(cleanVeh, cleanRoute || currentMatrix.route);
    }
    setHasUnsavedEdits(true);
    pushToast(
      'success',
      'Ctrl+D Filled Down',
      `Applied value from Row #${startRowIndex + 1} to Row #${currentMatrix.rows.length}.`
    );
  };

  const handleEditMatrixRow = (rowIndex: number, payload: MatrixRowEditPayload) => {
    if (!currentMatrix || currentMatrix.isMultiDemand) return;
    if (checkLockedDemandGuard(currentMatrix.demandId)) return;
    pushUndoSnapshot(currentMatrix);
    setCurrentMatrix((prev) => {
      if (!prev || prev.isMultiDemand) return prev;
      const nextRows = prev.rows.map((r, idx) => {
        if (idx !== rowIndex) return r;
        const cleanQuantities: Record<string, number> = {};
        const cleanLineItemNos: Record<string, string> = {};
        const cleanPlantCodes: Record<string, string> = {};
        const fallbackPlant = normalizePlantCode(payload.plantCode);
        for (const prod of prev.products) {
          cleanQuantities[prod.key] = Math.max(0, Number(payload.quantities[prod.key]) || 0);
          const li = (payload.lineItemNos?.[prod.key] || '').trim();
          if (li) cleanLineItemNos[prod.key] = li;
          const pc = normalizePlantCode(payload.plantCodes?.[prod.key]) || fallbackPlant;
          if (pc) cleanPlantCodes[prod.key] = pc;
        }
        return {
          ...r,
          partyName: payload.partyName.trim() || r.partyName,
          agNo: payload.agNo.trim().toUpperCase(),
          drCode: payload.drCode.trim().toUpperCase(),
          route: payload.route.trim().toUpperCase(),
          salesOrder: payload.salesOrder.trim().toUpperCase(),
          orderDate:
            normalizeDateIso(payload.orderDate) || payload.orderDate.trim() || undefined,
          channel: payload.channel,
          posCode: payload.channel === 'POS' ? payload.posCode.trim().toUpperCase() : '',
          distributionChannel: payload.distributionChannel.trim().toUpperCase() || undefined,
          plantCode: fallbackPlant || undefined,
          quantities: cleanQuantities,
          lineItemNos: Object.keys(cleanLineItemNos).length > 0 ? cleanLineItemNos : undefined,
          plantCodes: Object.keys(cleanPlantCodes).length > 0 ? cleanPlantCodes : undefined,
        };
      });
      const uniqueRoutes = Array.from(
        new Set(nextRows.map((r) => (r.route || '').trim().toUpperCase()).filter(Boolean))
      );
      const nextMatrixRoute =
        uniqueRoutes.length === 1
          ? uniqueRoutes[0]
          : uniqueRoutes.length > 1
          ? 'MULTI'
          : prev.route;
      const { rows: annotated } = annotateMultiSalesOrders(nextRows);
      return { ...prev, route: nextMatrixRoute, rows: annotated };
    });
    setHasUnsavedEdits(true);
    pushToast(
      'success',
      `Line #${rowIndex + 1} Updated`,
      autoSaveEnabled
        ? 'Line changes auto-saving to Archive & syncing all views.'
        : 'Line updated in Demand View. Click "2. Save Edited Demand" to persist.'
    );
  };

  const handleEditRowWiseLine = (
    originalLine: RowWiseDemandLine,
    payload: RowWiseLineEditPayload
  ) => {
    if (checkLockedDemandGuard(originalLine.demandId)) return;

    const targetDemandUp = originalLine.demandId.trim().toUpperCase();
    const targetMatNorm = normalizeSkuKey(originalLine.materialCode);
    const targetSoUp = (originalLine.salesOrder || '').trim().toUpperCase();
    const targetDrUp = (originalLine.drCode || '').trim().toUpperCase();

    const matchedOld: ArchiveRecord[] = [];
    const matchedIndices: number[] = [];
    archive.forEach((rec, idx) => {
      if (
        rec.demandId.trim().toUpperCase() === targetDemandUp &&
        normalizeSkuKey(rec.materialCode) === targetMatNorm &&
        (rec.salesOrder || '').trim().toUpperCase() === targetSoUp &&
        (rec.drCode || '').trim().toUpperCase() === targetDrUp
      ) {
        matchedOld.push(rec);
        matchedIndices.push(idx);
      }
    });

    if (matchedOld.length === 0) {
      pushToast('warning', 'Line Not Found', 'Could not locate matching archive record to edit.');
      return;
    }

    const firstMatchedIdx = matchedIndices[0];
    const matchedIdxSet = new Set(matchedIndices);
    const prevQtySum = matchedOld.reduce((s, r) => s + (Number(r.qty) || 0), 0);
    const prevMaxOrig = matchedOld.reduce(
      (mx, r) => Math.max(mx, Number(r.originalPendingQty) || 0, Number(r.qty) || 0),
      0
    );
    const nextQty = Math.max(0, Number(payload.qty) || 0);
    const prevDeducted = matchedOld.some(isArchiveDeducted);
    const nextObd = payload.sapObdNo.trim().toUpperCase();
    const firstOld = matchedOld[0];

    const updatedRec: ArchiveRecord | null =
      nextQty > 0
        ? {
            ...firstOld,
            salesOrder: payload.salesOrder.trim().toUpperCase(),
            orderDate:
              normalizeDateIso(payload.orderDate) || payload.orderDate.trim() || firstOld.orderDate,
            partyName: payload.partyName.trim() || firstOld.partyName,
            agNo: payload.agNo.trim().toUpperCase(),
            drCode: payload.drCode.trim().toUpperCase(),
            route: payload.route.trim().toUpperCase(),
            qty: nextQty,
            channel: payload.channel,
            posCode: payload.channel === 'POS' ? payload.posCode.trim().toUpperCase() : '',
            distributionChannel: payload.distributionChannel.trim().toUpperCase() || undefined,
            plantCode: normalizePlantCode(payload.plantCode) || undefined,
            lineItemNo: payload.lineItemNo.trim() || undefined,
            sapObdNo: nextObd,
            deducted: prevDeducted,
            status: nextObd
              ? prevDeducted
                ? 'SAP Punched (Deducted)'
                : 'SAP Punched'
              : firstOld.status,
            originalPendingQty: prevMaxOrig > nextQty ? prevMaxOrig : undefined,
            shortageReason:
              prevMaxOrig > nextQty
                ? firstOld.shortageReason ||
                  (nextQty < prevQtySum ? 'Manual Qty Reduction' : 'Partial Allocation')
                : undefined,
          }
        : null;

    const nextArchive: ArchiveRecord[] = [];
    archive.forEach((rec, idx) => {
      if (!matchedIdxSet.has(idx)) {
        nextArchive.push(rec);
      } else if (idx === firstMatchedIdx && updatedRec) {
        nextArchive.push(updatedRec);
      }
    });

    archiveRef.current = nextArchive;
    setArchive(nextArchive);

    let nextCleaned = cleanedRef.current;
    if (prevDeducted) {
      nextCleaned = reconcileCleanedDataForDeductedChange(
        nextCleaned,
        matchedOld,
        updatedRec ? [updatedRec] : []
      );
      cleanedRef.current = nextCleaned;
      setCleanedData(nextCleaned);
    }

    if (
      currentMatrix &&
      !currentMatrix.isMultiDemand &&
      currentMatrix.demandId.trim().toUpperCase() === targetDemandUp
    ) {
      const rebuilt = buildDemandMatrixFromArchiveIds(nextArchive, [currentMatrix.demandId]);
      const enriched = rebuilt ? enrichMatrixOrderMetadata(rebuilt, nextCleaned, nextArchive) : null;
      setCurrentMatrix(enriched);
      setBaselineMatrix(enriched);
      setUndoStack([]);
      setHasUnsavedEdits(false);
    }

    pushToast(
      'success',
      nextQty > 0 ? 'Row-Wise Line Updated' : 'Row-Wise Line Removed',
      nextQty > 0
        ? `Updated ${originalLine.materialCode} (${payload.salesOrder || originalLine.drCode}) → Qty ${nextQty}. All views synced.`
        : `Removed 0-qty line ${originalLine.materialCode} from ${originalLine.demandId}.`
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

  const handleReorderMatrixRow = (fromIndex: number, toIndex: number) => {
    if (!currentMatrix || currentMatrix.isMultiDemand) return;
    if (checkLockedDemandGuard(currentMatrix.demandId)) return;
    if (
      fromIndex === toIndex ||
      fromIndex < 0 ||
      toIndex < 0 ||
      fromIndex >= currentMatrix.rows.length ||
      toIndex >= currentMatrix.rows.length
    ) {
      return;
    }
    pushUndoSnapshot(currentMatrix);
    setCurrentMatrix((prev) => {
      if (!prev || prev.isMultiDemand) return prev;
      const nextRows = [...prev.rows];
      const [moved] = nextRows.splice(fromIndex, 1);
      nextRows.splice(toIndex, 0, moved);
      const { rows: annotated } = annotateMultiSalesOrders(nextRows);
      return { ...prev, rows: annotated };
    });
    setHasUnsavedEdits(true);
  };

  const handleMoveRowBetweenDemands = (
    sourceDemandId: string,
    targetDemandId: string,
    rowIndex: number
  ): boolean => {
    const srcUp = sourceDemandId.trim().toUpperCase();
    const tgtUp = targetDemandId.trim().toUpperCase();
    if (!srcUp || !tgtUp || srcUp === tgtUp) return false;
    if (checkLockedDemandGuard(sourceDemandId) || checkLockedDemandGuard(targetDemandId)) {
      return false;
    }

    const srcMatrix = buildDemandMatrixFromArchiveIds(archive, [sourceDemandId]);
    const tgtMatrix = buildDemandMatrixFromArchiveIds(archive, [targetDemandId]);
    if (!srcMatrix || !tgtMatrix) return false;
    if (rowIndex < 0 || rowIndex >= srcMatrix.rows.length) return false;
    if (srcMatrix.rows.length <= 1) {
      pushToast(
        'warning',
        'Cannot Empty Source Truck',
        `${srcMatrix.vehicleNo} (${srcMatrix.colorCode}) mein sirf 1 party bachi hai.`
      );
      return false;
    }

    const movedRow = srcMatrix.rows[rowIndex];
    const remainingSrcRows = srcMatrix.rows.filter((_, idx) => idx !== rowIndex);

    // Union target products + any positive products present on movedRow
    const prodMap = new Map(tgtMatrix.products.map((p) => [p.key, p]));
    for (const p of srcMatrix.products) {
      if ((Number(movedRow.quantities[p.key]) || 0) > 0 && !prodMap.has(p.key)) {
        prodMap.set(p.key, p);
      }
    }
    const nextTgtProducts = Array.from(prodMap.values());
    const nextTgtRows = [
      ...tgtMatrix.rows,
      {
        ...movedRow,
        vehicleNo: tgtMatrix.vehicleNo,
      },
    ];

    const buildArchiveFromMatrixSpec = (
      spec: DemandMatrixData,
      existingLines: ArchiveRecord[],
      reasonLookupSource: ArchiveRecord[]
    ): ArchiveRecord[] => {
      const prevStatus = existingLines.reduce(
        (best, r) => pickHigherDemandStatus(best, r.status),
        'Planned'
      );
      const prevObd = existingLines.find((r) => r.sapObdNo?.trim())?.sapObdNo || '';
      const preservedColor = existingLines.find((r) => r.colorCode)?.colorCode || spec.colorCode;
      const prevDeducted = existingLines.some(isArchiveDeducted);
      const reasonByDrMat = new Map<string, string>();
      for (const r of reasonLookupSource) {
        if (r.shortageReason) {
          const k = `${(r.drCode || '').trim().toUpperCase()}||${(r.materialCode || '').trim().toUpperCase()}`;
          if (!reasonByDrMat.has(k)) reasonByDrMat.set(k, r.shortageReason);
        }
      }
      const out: ArchiveRecord[] = [];
      let seq = 0;
      for (const row of spec.rows) {
        for (const prod of spec.products) {
          const q = Number(row.quantities[prod.key]) || 0;
          if (q > 0) {
            seq += 1;
            const origQty = Number(row.originalQuantities?.[prod.key]) || 0;
            const drMatKey = `${(row.drCode || '').trim().toUpperCase()}||${prod.materialCode.trim().toUpperCase()}`;
            out.push({
              id: `${spec.demandId}_bal_${seq}_${Math.random().toString(36).slice(2, 6)}`,
              demandId: spec.demandId,
              dateTime: spec.dateTime,
              vehicleNo: spec.vehicleNo,
              route: row.route,
              agNo: row.agNo,
              drCode: row.drCode,
              salesOrder: row.salesOrder,
              partyName: row.partyName,
              materialCode: prod.materialCode,
              productDescription: prod.productDescription,
              qty: q,
              status: prevStatus,
              sapObdNo: prevObd,
              colorCode: preservedColor,
              deducted: prevDeducted,
              channel: row.channel || spec.planChannel,
              posCode: row.posCode || spec.posCode,
              isManual: row.isManual,
              orderDate: row.orderDate,
              lineItemNo: row.lineItemNos?.[prod.key],
              distributionChannel: row.distributionChannel,
              plantCode: normalizePlantCode(row.plantCodes?.[prod.key] || row.plantCode) || undefined,
              unitRate:
                row.unitRates?.[prod.key] && row.unitRates[prod.key] > 0
                  ? row.unitRates[prod.key]
                  : undefined,
              rateUnit:
                row.unitRates?.[prod.key] && row.unitRates[prod.key] > 0
                  ? row.rateUnits?.[prod.key] || 'BAG'
                  : undefined,
              originalPendingQty: origQty > q ? origQty : undefined,
              shortageReason:
                origQty > q ? reasonByDrMat.get(drMatKey) || 'Partial Allocation' : undefined,
              pendingBatchId: existingLines[0]?.pendingBatchId,
              pendingBatchSeq: existingLines[0]?.pendingBatchSeq,
              pendingBatchLabel: existingLines[0]?.pendingBatchLabel,
            });
          }
        }
      }
      return out;
    };

    const oldSrcLines = archive.filter((r) => r.demandId.trim().toUpperCase() === srcUp);
    const oldTgtLines = archive.filter((r) => r.demandId.trim().toUpperCase() === tgtUp);
    const nextSrcMatrix: DemandMatrixData = {
      ...srcMatrix,
      products: srcMatrix.products.filter((p) =>
        remainingSrcRows.some((r) => (Number(r.quantities[p.key]) || 0) > 0)
      ),
      rows: annotateMultiSalesOrders(remainingSrcRows).rows,
    };
    const nextTgtMatrix: DemandMatrixData = {
      ...tgtMatrix,
      products: nextTgtProducts,
      rows: annotateMultiSalesOrders(nextTgtRows).rows,
    };

    const newSrcLines = buildArchiveFromMatrixSpec(nextSrcMatrix, oldSrcLines, oldSrcLines);
    const newTgtLines = buildArchiveFromMatrixSpec(nextTgtMatrix, oldTgtLines, [
      ...oldTgtLines,
      ...oldSrcLines,
    ]);

    const nextArchive = [
      ...archive.filter(
        (r) => r.demandId.trim().toUpperCase() !== srcUp && r.demandId.trim().toUpperCase() !== tgtUp
      ),
      ...newSrcLines,
      ...newTgtLines,
    ];
    archiveRef.current = nextArchive;
    setArchive(nextArchive);

    let nextCleaned = cleanedRef.current;
    if (oldSrcLines.some(isArchiveDeducted) || oldTgtLines.some(isArchiveDeducted)) {
      if (oldSrcLines.some(isArchiveDeducted)) {
        nextCleaned = reconcileCleanedDataForDeductedChange(nextCleaned, oldSrcLines, newSrcLines);
      }
      if (oldTgtLines.some(isArchiveDeducted)) {
        nextCleaned = reconcileCleanedDataForDeductedChange(nextCleaned, oldTgtLines, newTgtLines);
      }
      cleanedRef.current = nextCleaned;
      setCleanedData(nextCleaned);
    }

    if (currentMatrix && !currentMatrix.isMultiDemand) {
      const curUp = currentMatrix.demandId.trim().toUpperCase();
      if (curUp === srcUp || curUp === tgtUp) {
        const rebuilt = buildDemandMatrixFromArchiveIds(nextArchive, [currentMatrix.demandId]);
        if (rebuilt) {
          const enriched = enrichMatrixOrderMetadata(rebuilt, nextCleaned, nextArchive);
          setCurrentMatrix(enriched);
          setBaselineMatrix(enriched);
          setUndoStack([]);
          setHasUnsavedEdits(false);
        } else {
          setCurrentMatrix(null);
          setBaselineMatrix(null);
          setUndoStack([]);
          setHasUnsavedEdits(false);
        }
      }
    }

    pushToast(
      'success',
      `Moved ${movedRow.partyName}`,
      `${srcMatrix.vehicleNo} → ${tgtMatrix.vehicleNo} (${tgtMatrix.colorCode}). All sheets synced.`
    );
    return true;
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
        const nextLineItemNos = r.lineItemNos ? { ...r.lineItemNos } : undefined;
        if (nextLineItemNos) delete nextLineItemNos[prodKey];
        const nextPlantCodes = r.plantCodes ? { ...r.plantCodes } : undefined;
        if (nextPlantCodes) delete nextPlantCodes[prodKey];
        return {
          ...r,
          quantities: nextQty,
          lineItemNos: nextLineItemNos,
          plantCodes: nextPlantCodes,
        };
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

  const handleEditMatrixColumn = (
    prodKey: string,
    nextMaterialCode: string,
    nextProductDescription: string
  ) => {
    if (!currentMatrix || currentMatrix.isMultiDemand) return;
    if (checkLockedDemandGuard(currentMatrix.demandId)) return;
    const previewRes = editMatrixProductColumn(
      currentMatrix,
      prodKey,
      nextMaterialCode,
      nextProductDescription
    );
    if (!previewRes.updated) return;
    pushUndoSnapshot(currentMatrix);
    setCurrentMatrix((prev) => {
      if (!prev || prev.isMultiDemand) return prev;
      return editMatrixProductColumn(prev, prodKey, nextMaterialCode, nextProductDescription).matrix;
    });
    setHasUnsavedEdits(true);
    pushToast(
      'success',
      previewRes.merged ? 'Material Columns Merged' : 'Material Column Updated',
      previewRes.merged
        ? `Merged into ${previewRes.materialCode} (${previewRes.productDescription}).`
        : `${previewRes.materialCode} — ${previewRes.productDescription}`
    );
  };

  const handleClearZeroQtyRows = () => {
    if (!currentMatrix || currentMatrix.isMultiDemand) return;
    if (checkLockedDemandGuard(currentMatrix.demandId)) return;
    const positiveRows = currentMatrix.rows.filter((r) =>
      currentMatrix.products.some((p) => (Number(r.quantities[p.key]) || 0) > 0)
    );
    const removedCount = currentMatrix.rows.length - positiveRows.length;
    if (removedCount <= 0 || positiveRows.length === 0) return;
    pushUndoSnapshot(currentMatrix);
    setCurrentMatrix((prev) => {
      if (!prev || prev.isMultiDemand) return prev;
      const kept = prev.rows.filter((r) =>
        prev.products.some((p) => (Number(r.quantities[p.key]) || 0) > 0)
      );
      if (kept.length === 0) return prev;
      const { rows: annotated } = annotateMultiSalesOrders(kept);
      return { ...prev, rows: annotated };
    });
    setHasUnsavedEdits(true);
    pushToast(
      'info',
      `Removed ${removedCount} Empty Row${removedCount === 1 ? '' : 's'}`,
      '0-qty rows cleared from Demand View. Use Undo if needed.'
    );
  };

  const handleRenameVehicleNo = (newVehNo: string) => {
    const cleanVeh = newVehNo.trim().toUpperCase();
    if (!cleanVeh || !currentMatrix || currentMatrix.isMultiDemand) return;
    if (checkLockedDemandGuard(currentMatrix.demandId)) return;
    recordActionUndoSnapshot(
      `Rename Gaadi (${currentMatrix.vehicleNo} -> ${cleanVeh})`,
      currentMatrix.demandId
    );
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
    if (!isHoldPlaceholderVehicle(cleanVeh)) {
      recordVehicleNoInDirectory(cleanVeh, currentMatrix.route);
    }
    pushToast(
      'success',
      'Vehicle Number Updated',
      `Gaadi No changed to ${cleanVeh} across Demand View, Archive, Row-Wise & Daily Summary.`
    );
  };

  // Easy 1: Batch Multi-Truck Hard-Copy Entry Generator
  const handleBatchMultiTruckGenerate = (
    lines: MultiTruckBatchLine[]
  ): { createdCount: number; failedTokens: string[] } => {
    if (lines.length === 0) return { createdCount: 0, failedTokens: [] };
    recordActionUndoSnapshot(
      `Multi-Truck Batch (${lines.length} trucks)`,
      lines.map((l) => l.vehicleNo).join(', ')
    );

    let runningArchive = [...archiveRef.current];
    let runningColorCounter = colorCounterRef.current;
    let lastMatrix: DemandMatrixData | null = null;
    const allFailed: string[] = [];
    let createdCount = 0;

    for (const ln of lines) {
      const targetVeh = ln.isHoldPlaceholder
        ? ln.vehicleNo && ln.vehicleNo !== 'HOLD'
          ? ln.vehicleNo
          : nextHoldPlaceholderVehicle(runningArchive)
        : ln.vehicleNo.trim().toUpperCase();
      const expandedParties = expandAliasTokensInInput(ln.partiesText, shortNameAliases);
      const res = generateDemandInTypedSequence({
        vehicleNo: targetVeh,
        rawParties: expandedParties,
        routeFilter: ln.routeFilter || routeFilter,
        cleanedData: cleanedRef.current,
        archive: runningArchive,
        colorCounter: runningColorCounter,
        planMode,
        posCodeInput: quickPosCode,
        orderDateFilter: selectedOrderDates,
      });

      if (!res) {
        allFailed.push(`${targetVeh} (${ln.partiesText})`);
        continue;
      }

      const tagged = tagArchiveRecordsWithBatch(res.archiveRecords);
      runningArchive = [...runningArchive, ...tagged];
      runningColorCounter = res.nextColorCounter;
      lastMatrix = res.matrix;
      createdCount += 1;
      if (res.unmatchedTokens.length > 0) {
        allFailed.push(...res.unmatchedTokens);
      }

      seedDemandMetaFromVehicle(res.matrix.demandId, res.matrix.vehicleNo, tagged);
      if (ln.freightRate > 0 && ln.freightMode) {
        const canonicalKey = normalizeDemandMetaKey(res.matrix.demandId) || res.matrix.demandId;
        const totalBags = tagged.reduce((sum, r) => sum + (Number(r.qty) || 0), 0);
        const totalKg = tagged.reduce(
          (sum, r) =>
            sum +
            (Number(r.qty) || 0) *
              parseUnitWeightKg(r.productDescription, defaultBagWeightKg || 50).kg,
          0
        );
        const totalMt = totalKg / 1000;
        const computedFreightAmount =
          ln.freightMode === 'PER_MT'
            ? Math.round(ln.freightRate * totalMt)
            : ln.freightMode === 'PER_BAG'
            ? Math.round(ln.freightRate * totalBags)
            : Math.round(ln.freightRate);
        setDemandMeta((prev) => {
          const existing = getDemandMetaEntry(prev, canonicalKey);
          return {
            ...prev,
            [canonicalKey]: {
              driverName: existing?.driverName || '',
              driverMobile: existing?.driverMobile || '',
              transporterName: existing?.transporterName || '',
              lrChallanNo: existing?.lrChallanNo || '',
              truckCapacityMt: existing?.truckCapacityMt || 0,
              ...(existing || {}),
              freightMode: ln.freightMode as 'FIXED' | 'PER_BAG' | 'PER_MT',
              freightRate: ln.freightRate,
              freightAmount: computedFreightAmount,
              ...(ln.isHoldPlaceholder ? { carryForwardReason: 'Truck Pending (Hold)' } : {}),
            },
          };
        });
      } else if (ln.isHoldPlaceholder) {
        const canonicalKey = normalizeDemandMetaKey(res.matrix.demandId) || res.matrix.demandId;
        setDemandMeta((prev) => {
          const existing = getDemandMetaEntry(prev, canonicalKey);
          return {
            ...prev,
            [canonicalKey]: {
              driverName: existing?.driverName || '',
              driverMobile: existing?.driverMobile || '',
              transporterName: existing?.transporterName || '',
              lrChallanNo: existing?.lrChallanNo || '',
              truckCapacityMt: existing?.truckCapacityMt || 0,
              ...(existing || {}),
              carryForwardReason: existing?.carryForwardReason || 'Truck Pending (Hold)',
            },
          };
        });
      }

      if (!ln.isHoldPlaceholder) {
        recordVehicleNoInDirectory(
          res.matrix.vehicleNo,
          res.matrix.route,
          ln.freightRate > 0 && ln.freightMode
            ? { freightMode: ln.freightMode as 'FIXED' | 'PER_MT' | 'PER_BAG', freightRate: ln.freightRate }
            : undefined
        );
      }
    }

    if (createdCount > 0 && lastMatrix) {
      archiveRef.current = runningArchive;
      colorCounterRef.current = runningColorCounter;
      setArchive(runningArchive);
      setColorCounter(runningColorCounter);
      setCurrentMatrix(lastMatrix);
      setBaselineMatrix(lastMatrix);
      setUndoStack([]);
      setHasUnsavedEdits(false);
      clearQuickInputAutoDraft();
      setRestoredAutoDraftAt(null);
      appendActivityLog(
        'BATCH_MULTI_TRUCK',
        `Multi-Truck Batch: ${createdCount} demands`,
        lines.map((l) => l.vehicleNo).join(', ')
      );
      pushToast(
        'success',
        `${createdCount} Truck Demand(s) Generated`,
        `Archive me sabhi ${createdCount} demands save ho gayin.${
          allFailed.length > 0 ? ` Unmatched: ${allFailed.slice(0, 4).join(', ')}` : ''
        }`
      );
    }

    return { createdCount, failedTokens: allFailed };
  };

  // Easy 2 & 3: Reassign Real Gaadi No on Hold/Archived Demand + Toggle Postpone Carry-Forward
  const handleReassignHoldVehicle = (demandId: string, newVehicleNo: string) => {
    const cleanVeh = newVehicleNo.trim().toUpperCase().replace(/\s+/g, '');
    if (!cleanVeh || !demandId) return;
    if (checkLockedDemandGuard(demandId)) return;
    recordActionUndoSnapshot(`Assign Gaadi -> ${cleanVeh}`, demandId);
    const idUp = demandId.trim().toUpperCase();
    const nextArchive = archiveRef.current.map((rec) =>
      rec.demandId.trim().toUpperCase() === idUp ? { ...rec, vehicleNo: cleanVeh } : rec
    );
    archiveRef.current = nextArchive;
    setArchive(nextArchive);

    if (currentMatrix && !currentMatrix.isMultiDemand && currentMatrix.demandId.trim().toUpperCase() === idUp) {
      setCurrentMatrix((prev) =>
        prev
          ? {
              ...prev,
              vehicleNo: cleanVeh,
              rows: prev.rows.map((r) => ({ ...r, vehicleNo: cleanVeh })),
            }
          : prev
      );
      setHasUnsavedEdits(false);
    }

    const cleanVehNoSpace = cleanVeh.replace(/\s+/g, '');
    const dirHit = opsConfigRef.current.vehicleDirectory.find(
      (v) => v.vehicleNo.trim().toUpperCase().replace(/\s+/g, '') === cleanVehNoSpace
    );
    const canonicalKey = normalizeDemandMetaKey(demandId) || demandId.trim();
    setDemandMeta((prev) => {
      const existing = getDemandMetaEntry(prev, canonicalKey);
      return {
        ...prev,
        [canonicalKey]: {
          driverName: existing?.driverName || dirHit?.driverName || '',
          driverMobile: existing?.driverMobile || dirHit?.driverMobile || '',
          transporterName: existing?.transporterName || dirHit?.transporterName || '',
          lrChallanNo: existing?.lrChallanNo || '',
          truckCapacityMt: existing?.truckCapacityMt || dirHit?.defaultCapacityMt || 0,
          maxBags: existing?.maxBags || dirHit?.maxBags || 0,
          ...(existing || {}),
          ...(existing?.carryForwardStatus === 'POSTPONED_HOLD'
            ? { carryForwardStatus: 'ACTIVE' as const }
            : {}),
        },
      };
    });

    if (!isHoldPlaceholderVehicle(cleanVeh)) {
      recordVehicleNoInDirectory(cleanVeh);
    }
    pushToast(
      'success',
      `Gaadi No Assigned: ${cleanVeh}`,
      `${demandId} par real Gaadi No ${cleanVeh} update ho gaya.`
    );
  };

  const handleTogglePostponeDemand = (
    demandId: string,
    nextStatus: 'POSTPONED_HOLD' | 'ACTIVE',
    reason?: string
  ) => {
    if (!demandId) return;
    if (getDemandDayCloseLock(demandId)) {
      checkLockedDemandGuard(demandId);
      return;
    }
    const lines = archiveRef.current.filter(
      (r) => r.demandId.trim().toUpperCase() === demandId.trim().toUpperCase()
    );
    const origDate = normalizeDateIso(lines[0]?.dateTime) || localDateIso();
    recordActionUndoSnapshot(
      nextStatus === 'POSTPONED_HOLD' ? `Postpone ${demandId}` : `Resume ${demandId}`,
      reason || origDate
    );
    const canonicalKey = normalizeDemandMetaKey(demandId) || demandId.trim();
    setDemandMeta((prev) => {
      const existing = getDemandMetaEntry(prev, canonicalKey);
      return {
        ...prev,
        [canonicalKey]: {
          driverName: existing?.driverName || '',
          driverMobile: existing?.driverMobile || '',
          transporterName: existing?.transporterName || '',
          lrChallanNo: existing?.lrChallanNo || '',
          truckCapacityMt: existing?.truckCapacityMt || 0,
          ...(existing || {}),
          carryForwardStatus: nextStatus,
          postponedFromDate: existing?.postponedFromDate || origDate,
          carryForwardReason:
            nextStatus === 'POSTPONED_HOLD'
              ? reason || existing?.carryForwardReason || 'Postponed / Carry-Forward to Next Day'
              : existing?.carryForwardReason,
        },
      };
    });
    pushToast(
      nextStatus === 'POSTPONED_HOLD' ? 'warning' : 'success',
      nextStatus === 'POSTPONED_HOLD' ? 'Marked Carry-Forward / Hold' : 'Resumed Active Demand',
      nextStatus === 'POSTPONED_HOLD'
        ? `${demandId} ko Next-Day Carry-Forward queue me move kiya gaya.`
        : `${demandId} ab active dispatch ke liye ready hai.`
    );
  };

  // E. Multi-Demand Alag-Alag OBD Bulk Paste Handler
  const handleBulkApplyObdPairs = (pairs: BulkObdPairMatch[]) => {
    const valid = pairs.filter((p) => p.status === 'MATCHED' && p.matchedDemandId && p.obdNo.trim());
    if (valid.length === 0) return;
    recordActionUndoSnapshot(
      `Bulk OBD Paste (${valid.length} demands)`,
      valid.slice(0, 4).map((p) => `${p.matchedVehicleNo || p.matchedDemandId}:${p.obdNo}`).join(', ')
    );
    const obdByDemand = new Map<string, string>();
    for (const p of valid) {
      if (p.matchedDemandId) {
        obdByDemand.set(p.matchedDemandId.trim().toUpperCase(), p.obdNo.trim());
      }
    }
    let hitLines = 0;
    setArchive((prev) =>
      prev.map((rec) => {
        const obd = obdByDemand.get(rec.demandId.trim().toUpperCase());
        if (!obd) return rec;
        hitLines += 1;
        return {
          ...rec,
          status: isArchiveDeducted(rec) ? 'SAP Punched (Deducted)' : 'SAP Punched',
          sapObdNo: obd,
        };
      })
    );
    markDemandsClearedIfCarryForward(Array.from(obdByDemand.keys()));
    pushToast(
      'success',
      `${obdByDemand.size} Demands SAP Punched`,
      `${hitLines} lines par alag-alag OBD Number update ho gaye (Undo available).`
    );
  };

  // Day Close Target Save, Close & Lock Rollover, PIN Unlock
  const handleSaveDayCloseTarget = (dateIso: string, targetBags: number, targetTrucks: number) => {
    if (!dateIso) return;
    setDayCloseRecords((prev) => {
      const existing = prev[dateIso];
      const next: Record<string, DayCloseRecord> = {
        ...prev,
        [dateIso]: {
          dateIso,
          locked: Boolean(existing?.locked),
          hardCopyTargetBags: Math.max(0, targetBags),
          hardCopyTargetTrucks: Math.max(0, targetTrucks),
          enteredPlanBags: existing?.enteredPlanBags || 0,
          actualBilledBags: existing?.actualBilledBags || 0,
          postponedHoldBags: existing?.postponedHoldBags || 0,
          billingCutBags: existing?.billingCutBags || 0,
          totalCarryForwardBags: existing?.totalCarryForwardBags || 0,
          carriedDemandIds: existing?.carriedDemandIds || [],
          note: existing?.note || '',
          closedAtIso: existing?.closedAtIso || '',
        },
      };
      return saveDayCloseRecords(next);
    });
    pushToast(
      'success',
      `Target Saved (${dateIso})`,
      `Hard-copy target set: ${targetBags.toLocaleString()} bags · ${targetTrucks} trucks.`
    );
  };

  const handleCloseDayAndRollover = (payload: {
    dateIso: string;
    targetBags: number;
    targetTrucks: number;
    autoPostponeIds: string[];
    notes: string;
  }) => {
    recordActionUndoSnapshot(
      `Day Close & Rollover (${payload.dateIso})`,
      `${payload.autoPostponeIds.length} hold/unpunched carry-forward`
    );
    if (payload.autoPostponeIds.length > 0) {
      setDemandMeta((prev) => {
        const next = { ...prev };
        for (const id of payload.autoPostponeIds) {
          const canonicalKey = normalizeDemandMetaKey(id) || id.trim();
          const existing = getDemandMetaEntry(next, canonicalKey);
          next[canonicalKey] = {
            driverName: existing?.driverName || '',
            driverMobile: existing?.driverMobile || '',
            transporterName: existing?.transporterName || '',
            lrChallanNo: existing?.lrChallanNo || '',
            truckCapacityMt: existing?.truckCapacityMt || 0,
            ...(existing || {}),
            carryForwardStatus: 'POSTPONED_HOLD',
            postponedFromDate: existing?.postponedFromDate || payload.dateIso,
            carryForwardReason:
              existing?.carryForwardReason || 'Evening Day Close Auto Carry-Forward',
          };
        }
        demandMetaRef.current = next;
        return next;
      });
    }

    const dayRows = archiveRef.current.filter(
      (r) => (normalizeDateIso(r.dateTime) || localDateIso()) === payload.dateIso
    );
    const enteredPlanBags = dayRows.reduce((s, r) => s + (Number(r.qty) || 0), 0);
    const actualBilledBags = dayRows
      .filter(
        (r) =>
          Boolean(r.sapObdNo?.trim()) ||
          (r.status || '').trim().toUpperCase().startsWith('SAP PUNCHED')
      )
      .reduce((s, r) => s + (Number(r.qty) || 0), 0);
    const postponedHoldBags = dayRows
      .filter(
        (r) =>
          !Boolean(r.sapObdNo?.trim()) &&
          !(r.status || '').trim().toUpperCase().startsWith('SAP PUNCHED')
      )
      .reduce((s, r) => s + (Number(r.qty) || 0), 0);
    const targetB = Math.max(0, payload.targetBags);
    const billingCutBags = Math.max(0, enteredPlanBags - actualBilledBags);
    const totalCarryForwardBags =
      targetB > 0 ? Math.max(0, targetB - actualBilledBags) : billingCutBags;

    setDayCloseRecords((prev) => {
      const next: Record<string, DayCloseRecord> = {
        ...prev,
        [payload.dateIso]: {
          dateIso: payload.dateIso,
          locked: true,
          hardCopyTargetBags: targetB,
          hardCopyTargetTrucks: Math.max(0, payload.targetTrucks),
          enteredPlanBags,
          actualBilledBags,
          postponedHoldBags,
          billingCutBags,
          totalCarryForwardBags,
          carriedDemandIds: payload.autoPostponeIds,
          note: payload.notes || '',
          closedAtIso: new Date().toISOString(),
        },
      };
      return saveDayCloseRecords(next);
    });
    appendActivityLog(
      'DAY_CLOSE_LOCKED',
      `Closed Day ${payload.dateIso}`,
      `Billed ${actualBilledBags}b · Carry-Forward ${payload.autoPostponeIds.length} demands`
    );
    pushToast(
      'success',
      `Day Closed & Locked (${payload.dateIso})`,
      `${payload.autoPostponeIds.length} unpunched demand(s) Next-Day Carry-Forward me rollover ho gayin.`
    );
  };

  const handleUnlockDayClose = (dateIso: string) => {
    runWithSupervisorPin(
      `Unlock Closed Day ${dateIso}`,
      `${dateIso} ka Day-Close Lock hatane ke liye Supervisor PIN darj karein.`,
      () => {
        setDayCloseRecords((prev) => {
          const existing = prev[dateIso];
          if (!existing) return prev;
          const next = {
            ...prev,
            [dateIso]: {
              ...existing,
              locked: false,
            },
          };
          return saveDayCloseRecords(next);
        });
        pushToast('info', `Unlocked Day ${dateIso}`, 'Ab is date ke demands edit kiye ja sakte hain.');
      }
    );
  };

  const handleUpdateDemandHeader = (payload: DemandHeaderEditPayload) => {
    if (!currentMatrix || currentMatrix.isMultiDemand) return;
    if (checkLockedDemandGuard(currentMatrix.demandId)) return;
    pushUndoSnapshot(currentMatrix);
    const cleanVeh = payload.vehicleNo.trim().toUpperCase() || currentMatrix.vehicleNo;
    const cleanRoute = payload.route.trim().toUpperCase();
    const cleanPos = payload.planChannel === 'POS' ? payload.posCode.trim().toUpperCase() : '';
    setCurrentMatrix((prev) => {
      if (!prev || prev.isMultiDemand) return prev;
      return {
        ...prev,
        vehicleNo: cleanVeh,
        route: cleanRoute || 'ALL',
        dateTime: payload.dateTime || prev.dateTime,
        planChannel: payload.planChannel,
        posCode: cleanPos,
        rows: prev.rows.map((r) => ({
          ...r,
          vehicleNo: cleanVeh,
          route: payload.applyRouteToRows ? cleanRoute : r.route,
          channel: payload.planChannel,
          posCode: cleanPos,
        })),
      };
    });
    setHasUnsavedEdits(true);
    recordVehicleNoInDirectory(cleanVeh, cleanRoute || currentMatrix.route);
    pushToast(
      'success',
      'Demand Header Updated',
      autoSaveEnabled
        ? `Updated ${cleanVeh} header details — auto-saving to Archive & syncing all views.`
        : `Header updated for ${cleanVeh}. Click "2. Save Edited Demand" to persist.`
    );
  };

  const handleAssignGateQueueVehicle = (entry: GateQueueEntry) => {
    const cleanVeh = entry.vehicleNo.trim().toUpperCase();
    if (!cleanVeh) return;
    setVehicleNo(cleanVeh);
    setSelectedOrderDates([]);
    const cleanVehNoSpace = cleanVeh.replace(/\s+/g, '');
    const dirHit = opsConfigRef.current.vehicleDirectory.find(
      (v) => v.vehicleNo.trim().toUpperCase().replace(/\s+/g, '') === cleanVehNoSpace
    );
    if (dirHit && (dirHit.freightRate || 0) > 0) {
      setQuickFreightMode(dirHit.freightMode || defaultQuickFreightMode);
      setQuickFreightRate(String(dirHit.freightRate));
    } else {
      setQuickFreightMode(defaultQuickFreightMode);
      setQuickFreightRate('');
    }
    if (entry.preferredRoute?.trim()) {
      setRouteFilter(entry.preferredRoute.trim().toUpperCase());
    }
    setOpsConfig((prev) => ({
      ...prev,
      gateQueue: (prev.gateQueue || []).map((g) =>
        g.id === entry.id
          ? {
              ...g,
              status: 'ASSIGNED' as const,
            }
          : g
      ),
    }));
    setActiveTab('quick_input');
    pushToast(
      'success',
      `Gate Token #${entry.tokenNo} Assigned`,
      `Loaded ${cleanVeh}${entry.capacityMt ? ` (${entry.capacityMt} MT)` : ''} into Quick Input. Enter parties & generate demand.`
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
    const prevStatus = existingForId.reduce(
      (best, r) => pickHigherDemandStatus(best, r.status),
      'Planned'
    );
    const prevObdNo = existingForId.find((r) => r.sapObdNo?.trim())?.sapObdNo || '';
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
          const stayRateVal =
            row.unitRates?.[prod.key] && row.unitRates[prod.key] > 0
              ? row.unitRates[prod.key]
              : prevRec?.unitRate;
          const stayRateUnitVal =
            row.unitRates?.[prod.key] && row.unitRates[prod.key] > 0
              ? row.rateUnits?.[prod.key] || prevRec?.rateUnit || 'BAG'
              : prevRec?.rateUnit;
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
            lineItemNo: row.lineItemNos?.[prod.key] || prevRec?.lineItemNo,
            distributionChannel: row.distributionChannel || prevRec?.distributionChannel,
            plantCode:
              normalizePlantCode(row.plantCodes?.[prod.key] || row.plantCode || prevRec?.plantCode) ||
              undefined,
            unitRate: stayRateVal && stayRateVal > 0 ? stayRateVal : undefined,
            rateUnit: stayRateVal && stayRateVal > 0 ? stayRateUnitVal || 'BAG' : undefined,
            originalPendingQty: origQty > q ? origQty : undefined,
            shortageReason: origQty > q ? prevRec?.shortageReason || 'Partial Allocation' : undefined,
            pendingBatchId: prevRec?.pendingBatchId || existingForId[0]?.pendingBatchId,
            pendingBatchSeq: prevRec?.pendingBatchSeq ?? existingForId[0]?.pendingBatchSeq,
            pendingBatchLabel: prevRec?.pendingBatchLabel || existingForId[0]?.pendingBatchLabel,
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
          const movedRateVal =
            row.unitRates?.[prod.key] && row.unitRates[prod.key] > 0
              ? row.unitRates[prod.key]
              : prevRec?.unitRate;
          const movedRateUnitVal =
            row.unitRates?.[prod.key] && row.unitRates[prod.key] > 0
              ? row.rateUnits?.[prod.key] || prevRec?.rateUnit || 'BAG'
              : prevRec?.rateUnit;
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
            lineItemNo: row.lineItemNos?.[prod.key] || prevRec?.lineItemNo,
            distributionChannel: row.distributionChannel || prevRec?.distributionChannel,
            plantCode:
              normalizePlantCode(row.plantCodes?.[prod.key] || row.plantCode || prevRec?.plantCode) ||
              undefined,
            unitRate: movedRateVal && movedRateVal > 0 ? movedRateVal : undefined,
            rateUnit: movedRateVal && movedRateVal > 0 ? movedRateUnitVal || 'BAG' : undefined,
            originalPendingQty: origQty > q ? origQty : undefined,
            shortageReason: origQty > q ? prevRec?.shortageReason || 'Partial Allocation' : undefined,
            pendingBatchId: prevRec?.pendingBatchId || existingForId[0]?.pendingBatchId,
            pendingBatchSeq: prevRec?.pendingBatchSeq ?? existingForId[0]?.pendingBatchSeq,
            pendingBatchLabel: prevRec?.pendingBatchLabel || existingForId[0]?.pendingBatchLabel,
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

    const prevArch = archiveRef.current;
    const firstIdx = prevArch.findIndex((r) => r.demandId.trim().toUpperCase() === targetIdUp);
    const withoutTarget = prevArch.filter((r) => r.demandId.trim().toUpperCase() !== targetIdUp);
    const updatedExisting =
      firstIdx === -1
        ? [...withoutTarget, ...stayArchiveLines]
        : (() => {
            const beforeCount = prevArch
              .slice(0, firstIdx)
              .filter((r) => r.demandId.trim().toUpperCase() !== targetIdUp).length;
            return [
              ...withoutTarget.slice(0, beforeCount),
              ...stayArchiveLines,
              ...withoutTarget.slice(beforeCount),
            ];
          })();
    const nextArchive = [...updatedExisting, ...movedArchiveLines];
    archiveRef.current = nextArchive;
    setArchive(nextArchive);
    setColorCounter(nextCounter);

    const activeStayProducts = currentMatrix.products.filter((prod) =>
      stayRows.some((r) => (Number(r.quantities[prod.key]) || 0) > 0)
    );
    const { rows: annotatedStay } = annotateMultiSalesOrders(stayRows);
    const nextStayMatrix: DemandMatrixData = {
      ...currentMatrix,
      products: activeStayProducts.length > 0 ? activeStayProducts : currentMatrix.products,
      rows: annotatedStay,
    };
    setCurrentMatrix(nextStayMatrix);
    setBaselineMatrix(nextStayMatrix);
    recordVehicleNoInDirectory(cleanVeh, currentMatrix.route);
    seedDemandMetaFromVehicle(newDemandId, cleanVeh, movedArchiveLines);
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

  const handleDownloadAllBatchThermalSlips = async () => {
    const matrices = buildAllIndividualMatrices(archiveRef.current);
    if (matrices.length === 0) {
      pushToast(
        'warning',
        'No Demands in Archive',
        'Pehle Quick Input me demand banayein tabhi 80mm Batch Slips download hongi.'
      );
      return;
    }
    if (allIndBatchPdfBusy) return;
    setAllIndBatchPdfBusy(true);
    try {
      await exportBatchThermalSlipsPdf({
        matrices,
        archive: archiveRef.current,
        demandMeta,
        defaultBagWeightKg,
        branding: activeBranding,
        shortNameAliases,
      });
      pushToast(
        'success',
        'Batch 80mm Slips Downloaded',
        `${matrices.length} truck gate slips PDF ready.`
      );
    } catch (err) {
      pushToast(
        'error',
        'Batch 80mm Export Failed',
        err instanceof Error ? err.message : 'PDF error'
      );
    } finally {
      setAllIndBatchPdfBusy(false);
    }
  };

  const handleImportFgStockFile = async (
    file: File,
    options?: { fromWatch?: boolean; silentResetReceipts?: boolean }
  ) => {
    try {
      const wCfg = watchConfigRef.current;
      const allowedPlants = parseWhitelistCsv(wCfg.allowedPlantsCsv);
      const allowedSlocs = parseWhitelistCsv(wCfg.allowedSlocsCsv);
      const prevItems = fgStockRef.current;
      const {
        items,
        fileName,
        fileTimestampIso,
        skippedOtherPlantCount,
        skippedOtherSlocCount,
        uomConvertedCount,
      } = await parseFgStockFile(file, {
        allowedPlants,
        allowedSlocs,
        autoConvertMtToBags: wCfg.autoConvertMtToBags,
      });
      clearLocalResetWatermark('fg');
      clearWatchResetCutoff('fg');
      const snapshotIso = fileTimestampIso || items[0]?.updatedAt || new Date().toISOString();
      const openingTotalBags = items.reduce((s, it) => s + (Number(it.stockQty) || 0), 0);
      const nextFgDiff = buildFgDiffSummary({
        prevItems,
        nextItems: items,
        fileName,
        fileTimestampIso: snapshotIso,
        skippedOtherPlantCount,
        skippedOtherSlocCount,
      });
      if (nextFgDiff) {
        setFgDiff(nextFgDiff);
        writeStorageSafe(STORAGE_KEYS.fgDiff, JSON.stringify(nextFgDiff));
      }

      const prevReceipts = opsConfigRef.current.productionReceipts;
      const fileDayIso = localDateIso(new Date(snapshotIso));
      const snapshotMs = Date.parse(snapshotIso);
      let watchReceiptsNext = prevReceipts;
      if (options?.fromWatch) {
        if (options.silentResetReceipts) {
          watchReceiptsNext = [];
        } else {
          const prevSnapAt = opsConfigRef.current.openingFgSnapshotAt || opsConfigRef.current.fgBaselineAt;
          const prevDayIso = prevSnapAt ? localDateIso(new Date(prevSnapAt)) : '';
          const isNewMorningFirstFg =
            Boolean(wCfg.autoResetReceiptsOnMorningFirstFg) &&
            Boolean(prevDayIso) &&
            prevDayIso < fileDayIso;
          watchReceiptsNext = prevReceipts.filter((rec) => {
            if (wCfg.autoResetReceiptsOnMorningFirstFg && (isNewMorningFirstFg || rec.dateIso < fileDayIso)) {
              return false;
            }
            if (wCfg.smartTimestampFgReceiptSync && Number.isFinite(snapshotMs)) {
              const recMs = Date.parse(rec.createdAt);
              if (Number.isFinite(recMs) && recMs <= snapshotMs) {
                return false;
              }
            }
            return true;
          });
        }
      }
      const clearedWatchReceipts = options?.fromWatch ? prevReceipts.length - watchReceiptsNext.length : 0;
      const keptNewerWatchReceipts = options?.fromWatch ? watchReceiptsNext.length : prevReceipts.length;

      fgStockRef.current = items;
      setFgStock(items);
      setOpsConfig((prev) => ({
        ...prev,
        fgBaselineAt: snapshotIso,
        openingFgSnapshotBags: openingTotalBags,
        openingFgSnapshotAt: snapshotIso,
        ...(options?.fromWatch ? { productionReceipts: watchReceiptsNext } : {}),
      }));
      const receiptsCount = prevReceipts.length;
      const filterNotes: string[] = [];
      if (skippedOtherPlantCount > 0) filterNotes.push(`-${skippedOtherPlantCount} other plant`);
      if (skippedOtherSlocCount > 0) filterNotes.push(`-${skippedOtherSlocCount} other SLoc`);
      if (uomConvertedCount > 0) filterNotes.push(`${uomConvertedCount} MT/QTL→Bags`);
      const filterSuffix = filterNotes.length > 0 ? ` (${filterNotes.join(', ')})` : '';

      if (options?.fromWatch) {
        const receiptNote =
          clearedWatchReceipts > 0
            ? keptNewerWatchReceipts > 0
              ? ` · cleared ${clearedWatchReceipts} older receipt(s), kept ${keptNewerWatchReceipts} newer receipt(s)`
              : ` · cleared ${clearedWatchReceipts} older daytime receipt(s)`
            : '';
        appendActivityLog(
          'PRODUCTION_ADDED',
          clearedWatchReceipts > 0 ? 'FG Stock Auto-Synced (Smart Receipts)' : 'FG Stock Auto-Synced (Watch Folder)',
          `Auto-synced ${items.length} SKUs (${openingTotalBags.toLocaleString()} bags) from ${fileName}${filterSuffix}${receiptNote}`
        );
        pushToast(
          'success',
          'FG Stock Auto-Synced',
          `Loaded ${items.length} SKUs (${openingTotalBags.toLocaleString()} bags) from watched "${fileName}"${filterSuffix}${receiptNote}.`
        );
        return items.length;
      }

      if (receiptsCount > 0) {
        setConfirmPrompt({
          title: 'Fresh Morning Opening FG Imported',
          message: `Imported ${items.length} SKUs (${openingTotalBags.toLocaleString()} bags) into Opening FG Stock from "${fileName}"${filterSuffix}.\n\nAbhi ${receiptsCount} Daytime Mill Production receipt(s) recorded hain. Kya aap purane daytime mill receipts ko clear karke bilkul fresh morning stock start karna chahte hain?`,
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
              `Loaded ${items.length} SKUs from ${fileName}${filterSuffix} & cleared old daytime mill receipts`
            );
            pushToast(
              'success',
              'Fresh FG Stock Ready',
              `Imported ${items.length} SKUs from ${fileName}${filterSuffix} (daytime mill receipts cleared; earlier pre-upload demands will not double-deduct).`
            );
          },
          onCancel: () => {
            appendActivityLog(
              'PRODUCTION_ADDED',
              'Opening FG Updated (Mill Kept)',
              `Loaded ${items.length} SKUs from ${fileName}${filterSuffix}; kept ${receiptsCount} daytime receipt(s)`
            );
            pushToast(
              'success',
              'Fresh FG Updated + Mill Kept',
              `Loaded ${items.length} SKUs from ${fileName}${filterSuffix}; kept daytime mill production & cleared pre-upload demand double-deduction.`
            );
          },
        });
      } else {
        appendActivityLog(
          'PRODUCTION_ADDED',
          'Morning Opening FG Imported',
          `Loaded ${items.length} SKUs from ${fileName}${filterSuffix}`
        );
        pushToast(
          'success',
          'Fresh FG Stock Loaded',
          `Imported ${items.length} SKUs from ${fileName}${filterSuffix}. Earlier bills/demands before this upload will not double-deduct.`
        );
      }
      return items.length;
    } catch (err) {
      if (options?.fromWatch) {
        throw err;
      }
      pushToast(
        'error',
        'FG Stock Import Failed',
        err instanceof Error ? err.message : 'Unable to parse FG Stock file.'
      );
      return 0;
    }
  };

  const handleUpdateFgStockFromPlanner = useCallback((nextStock: FgStockItem[]) => {
    const prevStock = fgStockRef.current;
    fgStockRef.current = nextStock;
    setFgStock(nextStock);
    if (nextStock.length === 0) {
      saveLocalResetWatermark('fg');
      saveWatchResetCutoff({ fg: true });
      watchSessionSkipRef.current.clear();
      watchErrorRetryRef.current.clear();
      void markCurrentFolderFilesSeenRef.current().then((seenCount) => {
        if (seenCount > 0) clearWatchResetCutoff('fg');
      });
      setFgDiff(null);
      try {
        localStorage.removeItem(STORAGE_KEYS.fgDiff);
      } catch {
        // Ignore storage removal errors
      }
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
    const taggedRouteRecords = tagArchiveRecordsWithBatch(res.archiveRecords);
    setArchive((prev) => [...prev, ...taggedRouteRecords]);
    setColorCounter(res.nextColorCounter);
    seedDemandMetaFromVehicle(res.matrix.demandId, res.matrix.vehicleNo, taggedRouteRecords);
    recordVehicleNoInDirectory(res.matrix.vehicleNo, res.matrix.route);
    setCurrentMatrix(res.matrix);
    setBaselineMatrix(res.matrix);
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
        getDemandMetaEntry(demandMeta, target.demandId),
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
      archiveRef.current = normalized;
      setArchive(normalized);
      setColorCounter(nextColorCounter);
      const summaries = getDistinctDemandSummaries(normalized);
      const restoredIds = new Set(summaries.map((s) => normalizeDemandMetaKey(s.demandId)));
      setDemandMeta((prev) => {
        const pruned: Record<string, DemandLogisticsMeta> = {};
        for (const [k, v] of Object.entries(prev)) {
          if (restoredIds.has(normalizeDemandMetaKey(k))) pruned[k] = v;
        }
        demandMetaRef.current = pruned;
        return pruned;
      });
      if (summaries.length > 0) {
        const rawMat = buildDemandMatrixFromArchiveIds(normalized, [
          summaries[summaries.length - 1].demandId,
        ]);
        const enriched = rawMat ? enrichMatrixOrderMetadata(rawMat, cleanedRef.current, normalized) : null;
        setCurrentMatrix(enriched);
        setBaselineMatrix(enriched);
      } else {
        setCurrentMatrix(null);
        setBaselineMatrix(null);
      }
      setUndoStack([]);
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

            const resolvedEditRate =
              row.unitRates?.[prod.key] && row.unitRates[prod.key] > 0
                ? row.unitRates[prod.key]
                : prevRec?.unitRate && prevRec.unitRate > 0
                ? prevRec.unitRate
                : cleanRec?.unitRate;
            const resolvedEditRateUnit =
              row.unitRates?.[prod.key] && row.unitRates[prod.key] > 0
                ? row.rateUnits?.[prod.key] || prevRec?.rateUnit || cleanRec?.rateUnit || 'BAG'
                : prevRec?.unitRate && prevRec.unitRate > 0
                ? prevRec.rateUnit || cleanRec?.rateUnit || 'BAG'
                : cleanRec?.rateUnit;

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
              lineItemNo: row.lineItemNos?.[prod.key] || prevRec?.lineItemNo || cleanRec?.lineItemNo,
              distributionChannel:
                row.distributionChannel ||
                prevRec?.distributionChannel ||
                cleanRec?.distributionChannel,
              plantCode:
                normalizePlantCode(
                  row.plantCodes?.[prod.key] ||
                    row.plantCode ||
                    prevRec?.plantCode ||
                    cleanRec?.plantCode
                ) || undefined,
              unitRate:
                resolvedEditRate && resolvedEditRate > 0 ? resolvedEditRate : undefined,
              rateUnit:
                resolvedEditRate && resolvedEditRate > 0
                  ? resolvedEditRateUnit || 'BAG'
                  : undefined,
              originalPendingQty: isShort ? baselineOrig : undefined,
              shortageReason,
              pendingBatchId: prevRec?.pendingBatchId || existingForId[0]?.pendingBatchId,
              pendingBatchSeq: prevRec?.pendingBatchSeq ?? existingForId[0]?.pendingBatchSeq,
              pendingBatchLabel: prevRec?.pendingBatchLabel || existingForId[0]?.pendingBatchLabel,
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
      const firstIdx = currentArchive.findIndex(
        (r) => r.demandId.trim().toUpperCase() === targetIdUp
      );
      const withoutTarget = currentArchive.filter(
        (r) => r.demandId.trim().toUpperCase() !== targetIdUp
      );
      const nextArchive =
        firstIdx === -1
          ? [...withoutTarget, ...newLines]
          : (() => {
              const beforeCount = currentArchive
                .slice(0, firstIdx)
                .filter((r) => r.demandId.trim().toUpperCase() !== targetIdUp).length;
              return [
                ...withoutTarget.slice(0, beforeCount),
                ...newLines,
                ...withoutTarget.slice(beforeCount),
              ];
            })();
      if (!options?.silent) {
        recordActionUndoSnapshot(
          `Save Edit ${matrix.demandId} (${preservedColor})`,
          `${newLines.length} lines`
        );
      }

      archiveRef.current = nextArchive;
      setArchive(nextArchive);

      // If this demand was previously deducted from Cleaned_Data, reconcile the exact qty delta
      if (prevDeducted) {
        const nextCleaned = reconcileCleanedDataForDeductedChange(
          cleanedRef.current,
          existingForId,
          newLines
        );
        cleanedRef.current = nextCleaned;
        setCleanedData(nextCleaned);
      }

      setHasUnsavedEdits(false);
      if (!options?.silent) {
        setBaselineMatrix(matrix);
        pushToast(
          'success',
          'Demand Updated & Synced',
          `Saved ${matrix.demandId} (${preservedColor}) and refreshed Merged + Individual sheets.`
        );
      }
      return true;
    },
    [pushToast, recordActionUndoSnapshot]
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

  // 3. PREVIEW SAVED DEMAND HANDLERS
  const handleLoadSingleDemand = (demandId: string) => {
    const rawMat = buildDemandMatrixFromArchiveIds(archive, [demandId]);
    if (!rawMat) {
      pushToast('error', 'Not Found', `Demand ID "${demandId}" was not found in archive.`);
      return;
    }
    const mat = enrichMatrixOrderMetadata(rawMat, cleanedData, archive);
    setCurrentMatrix(mat);
    setBaselineMatrix(mat);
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
    const vehKey = vehNo.trim().toUpperCase().replace(/\s+/g, '');
    const ids = getDistinctDemandSummaries(archive)
      .filter((d) => d.vehicleNo.trim().toUpperCase().replace(/\s+/g, '') === vehKey)
      .map((d) => d.demandId);
    if (ids.length === 0) return;
    const rawMat = buildDemandMatrixFromArchiveIds(archive, ids, {
      vehicleNo: vehNo.trim().toUpperCase(),
      demandId: `${vehNo.trim().toUpperCase()}_${ids.length}_DEMANDS`,
      colorCode: ids.length === 1 ? undefined : 'CLR-ALL',
    });
    if (!rawMat) return;
    const mat = enrichMatrixOrderMetadata(rawMat, cleanedData, archive);
    setCurrentMatrix(mat);
    setBaselineMatrix(mat.isMultiDemand ? null : mat);
    setUndoStack([]);
    setHasUnsavedEdits(false);
    setActiveTab('demand_view');
    pushToast(
      'info',
      `Vehicle ${vehNo.trim().toUpperCase()} Loaded`,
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
    archiveRef.current = snapshot.records;
    setArchive(snapshot.records);
    const summaries = getDistinctDemandSummaries(snapshot.records);
    const restoredIds = new Set(summaries.map((s) => normalizeDemandMetaKey(s.demandId)));
    setDemandMeta((prev) => {
      const pruned: Record<string, DemandLogisticsMeta> = {};
      for (const [k, v] of Object.entries(prev)) {
        if (restoredIds.has(normalizeDemandMetaKey(k))) pruned[k] = v;
      }
      demandMetaRef.current = pruned;
      return pruned;
    });
    if (summaries.length > 0) {
      const rawMat = buildDemandMatrixFromArchiveIds(snapshot.records, [
        summaries[summaries.length - 1].demandId,
      ]);
      const enriched = rawMat
        ? enrichMatrixOrderMetadata(rawMat, cleanedRef.current, snapshot.records)
        : null;
      setCurrentMatrix(enriched);
      setBaselineMatrix(enriched);
    } else {
      setCurrentMatrix(null);
      setBaselineMatrix(null);
    }
    setUndoStack([]);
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
    runWithSupervisorPin(
      '18. Start New Dispatch Day',
      `Archive (${distinctDemandCount} demands) backup & clear karne ke liye Supervisor PIN verify karein.`,
      () => {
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
              archiveRef.current = [];
              setArchive([]);
              setPendingBatches((prev) => {
                const actId = activePendingBatchIdRef.current;
                const kept = actId ? prev.filter((b) => b.batchId === actId) : [];
                pendingBatchesRef.current = kept;
                return kept;
              });
              demandMetaRef.current = {};
              setDemandMeta({});
              setCurrentMatrix(null);
              setBaselineMatrix(null);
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
      }
    );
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
        const res = deductArchivedFromCleaned(cleanedRef.current, archiveRef.current);
        if (!res.hadNewToDeduct) {
          pushToast(
            'info',
            'Already Deducted',
            'All archived rows are already marked DEDUCTED. No new quantities to subtract.'
          );
          return;
        }
        cleanedRef.current = res.updatedCleaned;
        archiveRef.current = res.updatedArchive;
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
  const executeDeleteDemand = (targetId: string) => {
    const targetUp = targetId.trim().toUpperCase();
    const curArchive = archiveRef.current;
    const removedRows = curArchive.filter(
      (r) => r.demandId.trim().toUpperCase() === targetUp
    );
    recordActionUndoSnapshot(
      `Delete Demand ${targetId}`,
      `${removedRows[0]?.vehicleNo || targetId} (${removedRows.length} lines)`
    );
    const nextArchive = curArchive.filter(
      (r) => r.demandId.trim().toUpperCase() !== targetUp
    );
    archiveRef.current = nextArchive;
    setArchive(nextArchive);
    setDemandMeta((prev) => {
      const hasAnyMatch = Object.keys(prev).some((k) => normalizeDemandMetaKey(k) === targetUp);
      if (!hasAnyMatch) return prev;
      const copy: Record<string, DemandLogisticsMeta> = {};
      for (const [k, v] of Object.entries(prev)) {
        if (normalizeDemandMetaKey(k) !== targetUp) {
          copy[k] = v;
        }
      }
      demandMetaRef.current = copy;
      return copy;
    });

    if (removedRows.some(isArchiveDeducted)) {
      const nextCleaned = reconcileCleanedDataForDeductedChange(cleanedRef.current, removedRows, []);
      cleanedRef.current = nextCleaned;
      setCleanedData(nextCleaned);
    }

    if (
      currentMatrix &&
      currentMatrix.demandId.trim().toUpperCase() === targetUp
    ) {
      setCurrentMatrix(null);
      setBaselineMatrix(null);
      setUndoStack([]);
      setHasUnsavedEdits(false);
    }

    pushToast(
      'success',
      'Demand Deleted & Synced',
      `Removed ${targetId} from Archive, restored pending balance, and synced all sheets.`
    );
  };

  const handleConfirmDeleteDemand = (targetId: string) => {
    runWithSupervisorPin(
      `Delete Demand ${targetId}`,
      'Saved Demand ko Archive se permanently remove karne ke liye Supervisor PIN darj karein.',
      () => executeDeleteDemand(targetId)
    );
  };

  // 8. DAILY SUMMARY & OPTIONAL CLEAR QUICK_INPUT
  const handleChangeDefaultQuickFreightMode = (mode: '' | 'FIXED' | 'PER_BAG' | 'PER_MT') => {
    setDefaultQuickFreightMode(mode);
    saveDefaultQuickFreightMode(mode);
    setQuickFreightMode(mode);
    const lbl =
      mode === 'PER_BAG'
        ? '₹/Bag'
        : mode === 'PER_MT'
        ? '₹/MT'
        : mode === 'FIXED'
        ? 'Fixed ₹'
        : 'Ask Every Time';
    pushToast(
      'info',
      `Default Freight Unit: ${lbl}`,
      mode
        ? `Clear dabane par bhi ${lbl} default set rahega.`
        : 'Har gadi par freight unit manually select hoga.'
    );
  };

  const handleClearQuickInput = () => {
    clearQuickInputAutoDraft();
    setRestoredAutoDraftAt(null);
    setVehicleNo('');
    setRawParties('');
    setRouteFilter('');
    setPlanMode('ALL');
    setQuickPosCode('');
    setSelectedOrderDates([]);
    setQuickFreightMode(defaultQuickFreightMode);
    setQuickFreightRate('');
    setLastUnmatchedTokens([]);
    pushToast('info', 'Quick Input Cleared', 'Ready for the next vehicle sequence.');
    if (typeof window !== 'undefined') {
      requestAnimationFrame(() => {
        window.dispatchEvent(
          new CustomEvent('gd-quickinput-action', { detail: { action: 'focus-vehicle' } })
        );
      });
      window.setTimeout(() => {
        window.dispatchEvent(
          new CustomEvent('gd-quickinput-action', { detail: { action: 'focus-vehicle' } })
        );
      }, 60);
    }
  };

  // 9. MARK SAP OBD / PUNCHED
  const handleConfirmMarkObd = (targetId: string, obdNo: string) => {
    const matchedExists = archiveRef.current.some(
      (r) => r.demandId.trim().toUpperCase() === targetId.trim().toUpperCase()
    );
    if (matchedExists) {
      recordActionUndoSnapshot(`SAP OBD Punch ${targetId}`, `OBD ${obdNo || '—'}`);
    }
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
      markDemandsClearedIfCarryForward([targetId]);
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
    recordActionUndoSnapshot(
      `Bulk OBD Punch (${idSet.size} demands)`,
      `OBD ${obdNo || '—'}`
    );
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
    markDemandsClearedIfCarryForward(demandIds);
    pushToast(
      'success',
      `Batch Marked ${idSet.size} Demand(s)`,
      `Updated ${hits} archive line(s) to SAP Punched${obdNo ? ` · OBD ${obdNo}` : ''}.`
    );
  };

  // Theme, Density, Scheduler & Display Size handlers
  const handleSelectTheme = (nextThemeId: AppThemeId) => {
    setAppThemeId(nextThemeId);
    saveActiveThemeId(nextThemeId);
  };

  const handleChangeThemeSchedule = (nextSchedule: ThemeScheduleSettings) => {
    setThemeSchedule(nextSchedule);
    saveThemeSchedule(nextSchedule);
    if (nextSchedule.enabled) {
      const resolved = resolveScheduledThemeId(nextSchedule, new Date());
      setAppThemeId(resolved);
      saveActiveThemeId(resolved);
    }
  };

  const handleTogglePinTab = (tabId: SheetTabId) => {
    setPinnedTabs((prev) => {
      if (prev.includes(tabId)) {
        if (prev.length <= 1) {
          pushToast('info', 'Pin Bar', 'Kam se kam 1 sheet pinned rehna zaroori hai.');
          return prev;
        }
        return prev.filter((t) => t !== tabId);
      }
      if (prev.length >= 8) {
        pushToast('warning', 'Max 8 Pins', 'Quick-Pin bar mein maximum 8 sheets pin kar sakte hain.');
        return prev;
      }
      return [...prev, tabId];
    });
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

  const handleChangeDisplaySize = (next: DisplaySizeSettings) => {
    const norm = normalizeDisplaySizeSettings(next);
    setDisplaySize(norm);
    saveDisplaySize(norm);
  };

  const handleSaveDefaultDisplaySize = (target: DisplaySizeSettings) => {
    const norm = normalizeDisplaySizeSettings(target);
    setDefaultDisplaySize(norm);
    saveDefaultDisplaySize(norm);
    pushToast(
      'success',
      'Default Size Saved',
      `UI ${norm.uiScalePct}% · Sidebar ${
        norm.sidebarCollapsed ? 'Mini' : `${norm.sidebarWidthPx}px`
      } · Modals ${norm.subWindowSize.toUpperCase()} · Page ${norm.workspaceWidth.toUpperCase()} default ban gaya hai.`
    );
  };

  const handleApplyDefaultDisplaySize = () => {
    const norm = normalizeDisplaySizeSettings(defaultDisplaySize);
    setDisplaySize(norm);
    saveDisplaySize(norm);
    pushToast(
      'info',
      'Applied Saved Default Size',
      `Restored your saved default display fit (${norm.uiScalePct}% zoom).`
    );
  };

  const handleResetActualSize = () => {
    const native = { ...ACTUAL_NATIVE_DISPLAY_SIZE };
    setDisplaySize(native);
    saveDisplaySize(native);
    setTableDensity('comfortable');
    saveTableDensity('comfortable');
    pushToast(
      'success',
      'Reset to Actual Size (100%)',
      'UI 100%, Sidebar 248px, Standard Sub-Windows aur 1600px Page Width restore ho gaya.'
    );
  };

  const startSidebarResizeDrag = (e: React.MouseEvent<HTMLDivElement>) => {
    e.preventDefault();
    const startX = e.clientX;
    const baseDisplaySize = displaySize;
    const startW = baseDisplaySize.sidebarCollapsed ? 248 : baseDisplaySize.sidebarWidthPx;
    let latestW = startW;
    let rafId = 0;

    const applyWidthUi = (w: number) => {
      setDisplaySize((prev) =>
        normalizeDisplaySizeSettings({
          ...prev,
          sidebarCollapsed: false,
          sidebarWidthPx: w,
        })
      );
    };

    const onMove = (ev: MouseEvent) => {
      latestW = Math.min(340, Math.max(190, Math.round(startW + (ev.clientX - startX))));
      if (!rafId) {
        rafId = window.requestAnimationFrame(() => {
          rafId = 0;
          applyWidthUi(latestW);
        });
      }
    };
    const onUp = () => {
      if (rafId) {
        window.cancelAnimationFrame(rafId);
        rafId = 0;
      }
      const finalSettings = normalizeDisplaySizeSettings({
        ...baseDisplaySize,
        sidebarCollapsed: false,
        sidebarWidthPx: latestW,
      });
      setDisplaySize(finalSettings);
      saveDisplaySize(finalSettings);
      window.removeEventListener('mousemove', onMove);
      window.removeEventListener('mouseup', onUp);
      window.removeEventListener('blur', onUp);
      document.body.style.cursor = '';
    };
    document.body.style.cursor = 'col-resize';
    window.addEventListener('mousemove', onMove);
    window.addEventListener('mouseup', onUp);
    window.addEventListener('blur', onUp);
  };

  const isActualNativeDisplaySize =
    displaySize.uiScalePct === ACTUAL_NATIVE_DISPLAY_SIZE.uiScalePct &&
    displaySize.sidebarWidthPx === ACTUAL_NATIVE_DISPLAY_SIZE.sidebarWidthPx &&
    displaySize.sidebarCollapsed === ACTUAL_NATIVE_DISPLAY_SIZE.sidebarCollapsed &&
    displaySize.subWindowSize === ACTUAL_NATIVE_DISPLAY_SIZE.subWindowSize &&
    displaySize.workspaceWidth === ACTUAL_NATIVE_DISPLAY_SIZE.workspaceWidth &&
    tableDensity === 'comfortable';

  const isDefaultDisplaySizeMatch =
    displaySize.uiScalePct === defaultDisplaySize.uiScalePct &&
    displaySize.sidebarWidthPx === defaultDisplaySize.sidebarWidthPx &&
    displaySize.sidebarCollapsed === defaultDisplaySize.sidebarCollapsed &&
    displaySize.subWindowSize === defaultDisplaySize.subWindowSize &&
    displaySize.workspaceWidth === defaultDisplaySize.workspaceWidth;

  const handleManualCleanSalesOrders = () => {
    const currentRows = cleanedRef.current;
    if (currentRows.length === 0) {
      pushToast('info', 'Pending Orders Khali Hain', 'Clean karne ke liye pehle SAP Pending Orders import karein.');
      return;
    }
    const wCfg = watchConfigRef.current;
    const result = cleanPendingOrdersManual(currentRows, {
      archive: archiveRef.current,
      partyRouteMaster: opsConfig.partyRouteMaster || [],
      dedupePartialSo,
      allowedPlants: parseWhitelistCsv(wCfg.allowedPlantsCsv),
      excludeBlockedOrders: wCfg.excludeBlockedPendingOrders,
    });
    cleanedRef.current = result.rows;
    setCleanedData(result.rows);
    setLastPendingCleanStats(result.pendingCleanStats);
    const changes: string[] = [];
    if (result.removedZeroOrJunkCount > 0) changes.push(`-${result.removedZeroOrJunkCount} junk/0-qty`);
    if (result.partialDedupedCount > 0) changes.push(`-${result.partialDedupedCount} duplicate partial SO`);
    if ((result.pendingCleanStats.blockedExcludedCount || 0) > 0) {
      changes.push(`-${result.pendingCleanStats.blockedExcludedCount} blocked`);
    }
    if ((result.pendingCleanStats.excludedPlantRowCount || 0) > 0) {
      changes.push(`-${result.pendingCleanStats.excludedPlantRowCount} other plant`);
    }
    if (result.routesFixedCount > 0) changes.push(`${result.routesFixedCount} route fixed`);
    if (result.datesNormalizedCount > 0) changes.push(`${result.datesNormalizedCount} date normalized`);
    const summaryText =
      changes.length > 0
        ? `${result.rawCount} -> ${result.keptCount} active rows (${changes.join(', ')}).`
        : `${result.keptCount} active rows checked — Line Items, SO Dates & Routes verified clean.`;
    appendActivityLog('MANUAL_SO_CLEAN', 'Sale Order Cleaned Manually', summaryText);
    pushToast('success', 'Sale Order Clean Complete', summaryText);
  };

  // 11. IMPORT PENDING ORDER FILE (.xlsx / .xls / .xlsm / .csv)
  // Morning Opening FG Stock, Daytime Production Receipts, and Mill Pipeline are ALWAYS preserved!
  const processImportedPendingFile = async (
    file: File,
    options?: { fromWatch?: boolean; autoAdjustUndeducted?: boolean; watchSig?: string }
  ): Promise<{ rowCount: number; awaitingReconcile: boolean }> => {
    lastPendingFileRef.current = file;
    try {
      const wCfg = watchConfigRef.current;
      const { rows, fileName, detectedColumns, cleanStats } = await parsePendingOrderFile(file, {
        allowedPlants: parseWhitelistCsv(wCfg.allowedPlantsCsv),
        excludeBlockedOrders: wCfg.excludeBlockedPendingOrders,
        autoConvertMtToBags: wCfg.autoConvertMtToBags,
      });
      markDemoDismissedLocally();
      clearLocalResetWatermark('pending');
      clearWatchResetCutoff('pending');
      setSapMappingPrompt(null);
      setLastPendingCleanStats(cleanStats);
      setLastPendingImportFileName(fileName);
      const accuracyBits: string[] = [];
      if ((cleanStats.rejectedRowCount || 0) > 0) accuracyBits.push(`-${cleanStats.rejectedRowCount} rejected`);
      if ((cleanStats.blockedExcludedCount || 0) > 0) accuracyBits.push(`-${cleanStats.blockedExcludedCount} blocked`);
      if ((cleanStats.excludedPlantRowCount || 0) > 0) accuracyBits.push(`-${cleanStats.excludedPlantRowCount} other plant`);
      if ((cleanStats.uomConvertedCount || 0) > 0) accuracyBits.push(`${cleanStats.uomConvertedCount} MT/QTL→Bags`);
      const accuracySuffix = accuracyBits.length > 0 ? ` [${accuracyBits.join(', ')}]` : '';
      const colSummary =
        (detectedColumns.length > 0 ? ` · Columns: ${detectedColumns.join(', ')}` : '') + accuracySuffix;
      const hasUnresolvedNestle = cleanStats.unresolvedNestleRoutes.length > 0;
      const prevBaseline = readStorage<PendingOrderBaselineItem[]>(
        STORAGE_KEYS.pendingBaseline,
        []
      );
      const previewDiff =
        prevBaseline.length > 0 ? computePendingDiff(prevBaseline, rows, fileName) : null;
      const newTotalBags = rows.reduce((s, r) => s + (Number(r.openQuantity) || 0), 0);
      const diffToastSuffix =
        previewDiff && (previewDiff.addedCount > 0 || previewDiff.removedCount > 0)
          ? ` (+${previewDiff.addedCount} new / -${previewDiff.removedCount} closed)`
          : '';

      const finalizeUploadDiff = () => {
        const diff = previewDiff;
        const nextBaseline = buildPendingBaseline(rows);
        writeStorageSafe(STORAGE_KEYS.pendingBaseline, JSON.stringify(nextBaseline));
        if (diff) {
          writeStorageSafe(STORAGE_KEYS.pendingDiff, JSON.stringify(diff));
        }

        // Register or keep pending upload batch so every demand archived from this upload carries its batch tag
        const currentBatches = pendingBatchesRef.current;
        const currentActiveBatch = currentBatches.find(
          (b) => b.batchId === activePendingBatchIdRef.current
        );
        const isExactUnchangedReimport =
          Boolean(currentActiveBatch) &&
          diff !== null &&
          diff.addedCount === 0 &&
          diff.removedCount === 0 &&
          diff.changedCount === 0 &&
          currentActiveBatch!.fileName === fileName &&
          currentActiveBatch!.pendingRowsCount === rows.length &&
          currentActiveBatch!.pendingTotalBags === newTotalBags;

        if (!isExactUnchangedReimport) {
          const maxSeq = currentBatches.reduce((m, b) => Math.max(m, b.batchSeq || 0), 0);
          const nextSeq = maxSeq + 1;
          const nextBatch: PendingUploadBatch = {
            batchId: `pb_${Date.now().toString(36)}_${nextSeq}`,
            batchSeq: nextSeq,
            fileName,
            uploadedAtIso: new Date().toISOString(),
            source: options?.fromWatch ? 'WATCH' : 'MANUAL',
            pendingRowsCount: rows.length,
            pendingTotalBags: newTotalBags,
          };
          const nextBatchesList = [...currentBatches, nextBatch];
          pendingBatchesRef.current = nextBatchesList;
          setPendingBatches(nextBatchesList);
          activePendingBatchIdRef.current = nextBatch.batchId;
          setActivePendingBatchId(nextBatch.batchId);
        }

        if (diff && !options?.fromWatch && !hasUnresolvedNestle) {
          setPendingDiff(diff);
          setShowPendingDiffModal(true);
        } else if (diff) {
          setPendingDiff(diff);
        }
        if (hasUnresolvedNestle) {
          setSapSummaryModalTab('routes');
        }
        appendActivityLog(
          'PENDING_UPLOADED',
          options?.fromWatch ? 'Pending Orders Auto-Synced (Watch)' : 'SAP Pending Orders Uploaded',
          `${fileName} (${newTotalBags.toLocaleString()} bags · ${rows.length} rows${diffToastSuffix}${
            cleanStats.vbaCleaningApplied ? `, auto-cleaned -${cleanStats.deletedRowCount} rows` : ''
          }). Opening FG & Mill Production preserved.`
        );
      };

      const currentArchive = archiveRef.current;
      const hasUndeductedArchive = currentArchive.some((r) => !isArchiveDeducted(r));

      if (hasUndeductedArchive) {
        const summaries = getDistinctDemandSummaries(currentArchive);
        const smartPlan = analyzeSmartPendingReconcile({
          newRows: rows,
          archive: currentArchive,
          prevBaseline,
        });
        const shouldAutoReconcile =
          (options?.fromWatch && options?.autoAdjustUndeducted) ||
          smartPlan.autoDeductDemandIds.length === 0;

        if (shouldAutoReconcile) {
          const { updatedCleaned, updatedArchive, adjustedCount } =
            adjustCleanedAgainstSelectedArchive(
              rows,
              currentArchive,
              smartPlan.autoDeductDemandIds
            );
          cleanedRef.current = updatedCleaned;
          setCleanedData(updatedCleaned);
          archiveRef.current = updatedArchive;
          setArchive(updatedArchive);
          if (!options?.fromWatch) {
            setActiveTab('cleaned_data');
          }
          finalizeUploadDiff();
          const autoDeductDemands = smartPlan.autoDeductDemandIds.length;
          const settledDemands = smartPlan.alreadyBilledDemandIds.length;
          const reconcileMsg =
            autoDeductDemands > 0 && settledDemands > 0
              ? `Loaded ${newTotalBags.toLocaleString()} bags (${rows.length} rows${diffToastSuffix}) from "${fileName}" — ${adjustedCount} line(s) auto-deducted (${autoDeductDemands} open demand), ${settledDemands} SAP-closed demand(s) double-deduct se bachaye.`
              : autoDeductDemands > 0
              ? `Loaded ${newTotalBags.toLocaleString()} bags (${rows.length} rows${diffToastSuffix}) from "${fileName}" — ${adjustedCount} line(s) auto-deducted across ${autoDeductDemands} open demand(s).`
              : `Loaded ${newTotalBags.toLocaleString()} bags (${rows.length} rows${diffToastSuffix}) from "${fileName}" — ${settledDemands} demand(s) SAP me pehle hi minus ho chuki thin (no double-deduct).`;
          pushToast(
            'success',
            options?.fromWatch ? 'Pending Orders Smart Auto-Synced' : 'Pending Orders Imported & Reconciled',
            reconcileMsg
          );
          return { rowCount: rows.length, awaitingReconcile: false };
        }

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
          alreadyReducedDemandIds: smartPlan.alreadyBilledDemandIds,
          finalizeUploadDiff,
          watchPendingSig: options?.watchSig,
          diffPreview: previewDiff
            ? {
                addedCount: previewDiff.addedCount,
                removedCount: previewDiff.removedCount,
                addedQty: previewDiff.addedQty,
                removedQty: previewDiff.removedQty,
                netDeltaQty: previewDiff.netDeltaQty,
              }
            : null,
        });
        if (options?.fromWatch) {
          pushToast(
            'info',
            'Watch Found Pending Orders',
            `"${fileName}" ready (${newTotalBags.toLocaleString()} bags · ${rows.length} rows${diffToastSuffix}) — confirm Smart Reconcile for un-deducted demands.`
          );
        }
        return { rowCount: rows.length, awaitingReconcile: true };
      } else {
        cleanedRef.current = rows;
        setCleanedData(rows);
        if (!options?.fromWatch) {
          setActiveTab('cleaned_data');
        }
        finalizeUploadDiff();
        pushToast(
          'success',
          options?.fromWatch ? 'Pending Orders Auto-Synced' : 'Pending Orders Imported',
          `Loaded ${newTotalBags.toLocaleString()} bags (${rows.length} rows${diffToastSuffix}) from ${fileName}${colSummary}. Live FG Stock safe.`
        );
        return { rowCount: rows.length, awaitingReconcile: false };
      }
    } catch (err) {
      if (err instanceof SapHeaderMappingError) {
        setLastPendingImportFileName(file.name);
        setSapMappingPrompt({
          message: err.message,
          headers: err.headers,
          sampleRow: err.sampleRow,
        });
        setSapSummaryModalTab('mapping');
        if (options?.fromWatch) {
          throw err;
        }
        pushToast(
          'info',
          'Header Change Detected',
          'Please match the changed SAP column header once and click "Save & Re-Import File Now".'
        );
        return { rowCount: 0, awaitingReconcile: false };
      }
      if (options?.fromWatch) {
        throw err;
      }
      pushToast(
        'error',
        'Import Failed',
        err instanceof Error ? err.message : 'Unable to read the selected file.'
      );
      return { rowCount: 0, awaitingReconcile: false };
    }
  };

  const handleFileChange = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    await processImportedPendingFile(file);
  };

  // Watch Folder Sync Handlers (Dual Electron + Browser File System Access API)
  const appendWatchLogEntry = useCallback(
    (entry: Omit<WatchSyncLogEntry, 'id' | 'atIso'>) => {
      const full: WatchSyncLogEntry = {
        ...entry,
        id: `wlog_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
        atIso: new Date().toISOString(),
      };
      setWatchLogs((prev) => {
        const next = [full, ...prev].slice(0, 30);
        saveWatchSyncLogs(next);
        return next;
      });
    },
    []
  );

  const updateWatchConfigSafe = useCallback((patch: Partial<WatchFolderConfig>) => {
    const next = {
      ...watchConfigRef.current,
      ...patch,
      configVersion: CURRENT_WATCH_CONFIG_VERSION,
    };
    watchConfigRef.current = next;
    saveWatchFolderConfig(next);
    setWatchConfig(next);
    if (patch.skipExistingOnStart === false) {
      watchEpochRef.current += 1;
      clearProcessedWatchSignatures();
      watchFirstSeenRef.current.clear();
      setWatchScanHint('');
    }
    if (
      patch.mode !== undefined ||
      patch.fgKeywords !== undefined ||
      patch.pendingKeywords !== undefined ||
      patch.billingKeywords !== undefined ||
      patch.autoSyncBillingObd !== undefined ||
      patch.skipExistingOnStart !== undefined
    ) {
      watchSessionSkipRef.current.clear();
      watchErrorRetryRef.current.clear();
      if (watchActiveRef.current) {
        window.setTimeout(() => {
          void runWatchFolderScanRef.current(false);
        }, 60);
      }
    }
  }, []);

  const markCurrentFolderFilesAsSeen = useCallback(
    async (overrideCfg?: WatchFolderConfig): Promise<number> => {
      const cfg = overrideCfg || watchConfigRef.current;
      const scanRes = await scanElectronOrBrowserFolder({
        backend: watchBackend,
        electronFolderPath: cfg.electronFolderPath,
        browserHandle: watchBrowserDirHandleRef.current,
      });
      if (!scanRes.ok) return 0;
      const seenMap = loadProcessedWatchSignatures();
      const now = Date.now();
      for (const f of scanRes.files) {
        seenMap[buildWatchFileSignature(f)] = now;
      }
      saveProcessedWatchSignatures(seenMap);
      return scanRes.files.length;
    },
    [watchBackend]
  );
  markCurrentFolderFilesSeenRef.current = () => markCurrentFolderFilesAsSeen();

  const importFgRef = useRef(handleImportFgStockFile);
  importFgRef.current = handleImportFgStockFile;
  const importPendingRef = useRef(processImportedPendingFile);
  importPendingRef.current = processImportedPendingFile;
  const applyBulkObdRef = useRef<
    (pairs: Array<{ demandId: string; obdNo: string }>, opts?: { silent?: boolean }) => void
  >(() => undefined);

  const runWatchFolderScan = useCallback(
    async (isManualTrigger = false) => {
      if (watchScanInFlightRef.current || watchHardResetInProgressRef.current) return;
      const cfg = watchConfigRef.current;
      if (watchBackend === 'electron' && !cfg.electronFolderPath) return;
      if (watchBackend === 'browser_fsa' && !watchBrowserDirHandleRef.current) return;
      if (
        watchBackend === 'unsupported_file_protocol' ||
        watchBackend === 'unsupported_browser'
      ) {
        return;
      }

      const scanEpoch = watchEpochRef.current;
      watchScanInFlightRef.current = true;
      setWatchScanningNow(true);
      try {
        const scanRes = await scanElectronOrBrowserFolder({
          backend: watchBackend,
          electronFolderPath: cfg.electronFolderPath,
          browserHandle: watchBrowserDirHandleRef.current,
        });
        if (scanEpoch !== watchEpochRef.current) return;
        setWatchLastScanIso(new Date().toISOString());

        if (!scanRes.ok) {
          if (scanRes.error === 'PERMISSION_NEEDED') {
            setWatchNeedsPermissionResume(true);
            setWatchActive(false);
            watchActiveRef.current = false;
            try {
              localStorage.setItem('gaadidispatch_watch_enabled_v1', '0');
            } catch {
              // ignore
            }
            pushToastRef.current(
              'warning',
              'Folder Permission Needed',
              'Browser reload ke baad SAP Watch Folder modal me "Resume Folder Permission" dabayein.'
            );
          } else if (isManualTrigger) {
            pushToastRef.current(
              'error',
              'Watch Folder Scan Failed',
              scanRes.error || 'Unable to scan selected watch folder.'
            );
          }
          return;
        }

        const now = Date.now();
        const activeSignatures = new Set(scanRes.files.map((f) => buildWatchFileSignature(f)));
        for (const key of Array.from(watchFirstSeenRef.current.keys())) {
          if (!activeSignatures.has(key)) watchFirstSeenRef.current.delete(key);
        }
        if (isManualTrigger) {
          watchSessionSkipRef.current.clear();
          watchErrorRetryRef.current.clear();
        } else {
          for (const skipKey of Array.from(watchSessionSkipRef.current.keys())) {
            const sigPart = skipKey.split('::').slice(0, 3).join('::');
            if (sigPart && !activeSignatures.has(sigPart)) {
              watchSessionSkipRef.current.delete(skipKey);
            }
          }
          for (const errSig of Array.from(watchErrorRetryRef.current.keys())) {
            if (!activeSignatures.has(errSig)) watchErrorRetryRef.current.delete(errSig);
          }
        }

        const candidates = filterEntriesMatchingModeKeywords(scanRes.files, cfg);
        const seenMap = loadProcessedWatchSignatures();
        // Prune signatures no longer present in this folder (or previous transient error records on manual check)
        // so replacing a file with the exact same filename always re-syncs cleanly
        let prunedAny = false;
        for (const [existingSig, existingRec] of Object.entries(seenMap)) {
          if (
            !activeSignatures.has(existingSig) ||
            (isManualTrigger && getWatchProcessedKind(existingRec) === 'error')
          ) {
            delete seenMap[existingSig];
            prunedAny = true;
          }
        }
        if (prunedAny) {
          saveProcessedWatchSignatures(seenMap);
        }

        let alreadySeenCount = 0;
        let waitingStabilityCount = 0;
        const unseenStable = candidates.filter((entry) => {
          const sig = buildWatchFileSignature(entry);
          if (!isManualTrigger && watchSessionSkipRef.current.has(`reconcile_cancel::${sig}`)) {
            alreadySeenCount += 1;
            return false;
          }
          if (!isManualTrigger && (watchErrorRetryRef.current.get(sig) || 0) >= 6) {
            alreadySeenCount += 1;
            return false;
          }
          const seenRec = seenMap[sig];
          if (seenRec) {
            const seenKind = getWatchProcessedKind(seenRec);
            const manualRecovery =
              isManualTrigger &&
              !cfg.skipExistingOnStart &&
              ((seenKind === 'pending_orders' &&
                (cfg.mode === 'PENDING_ONLY' || cfg.mode === 'BOTH') &&
                cleanedRef.current.length === 0) ||
                (seenKind === 'fg_stock' &&
                  (cfg.mode === 'FG_ONLY' || cfg.mode === 'BOTH') &&
                  fgStockRef.current.length === 0));
            if (!manualRecovery) {
              alreadySeenCount += 1;
              return false;
            }
          }
          let firstSeenAt = watchFirstSeenRef.current.get(sig);
          if (firstSeenAt === undefined) {
            firstSeenAt = now;
            watchFirstSeenRef.current.set(sig, firstSeenAt);
          }
          const stable = isWatchFileStable(entry, now, firstSeenAt);
          if (!stable) waitingStabilityCount += 1;
          return stable;
        });

        if (unseenStable.length === 0) {
          if (scanRes.files.length === 0) {
            setWatchScanHint('Folder khali hai (koi .xlsx/.xls/.csv spreadsheet nahi mili).');
          } else if (candidates.length === 0) {
            setWatchScanHint(
              `${scanRes.files.length} file(s) mili, lekin filename "${cfg.mode}" keywords se match nahi huyi.`
            );
          } else if (waitingStabilityCount > 0) {
            setWatchScanHint(
              `${waitingStabilityCount} nayi file save ho rahi hai — 1.5s baad auto-sync hogi...`
            );
          } else if (alreadySeenCount > 0 && cfg.skipExistingOnStart) {
            setWatchScanHint(
              `"Skip Existing Files" ON hone se ${alreadySeenCount} file(s) skip hui hain — turant sync karne ke liye neeche "Turn OFF & Sync" dabayein.`
            );
          } else {
            setWatchScanHint(
              `${scanRes.files.length} file(s) folder me hain (${alreadySeenCount} pehle se synced — nayi/updated file aane par turant sync hogi).`
            );
          }
          if (!isManualTrigger && waitingStabilityCount === 0) {
            if (cfg.mode === 'PENDING_ONLY' || cfg.mode === 'BOTH') clearWatchResetCutoff('pending');
            if (cfg.mode === 'FG_ONLY' || cfg.mode === 'BOTH') clearWatchResetCutoff('fg');
          }
          if (isManualTrigger) {
            pushToastRef.current(
              'info',
              'Watch Folder Checked',
              `Scanned ${scanRes.files.length} spreadsheet(s) — koi naya matching export abhi nahi mila.`
            );
          }
          return;
        }

        // Read & classify candidates first so if multiple historical exports exist for the
        // same category (e.g. 10 older FG files), we cleanly import ONLY the newest per type.
        type ClassifiedCandidate = {
          entry: (typeof unseenStable)[number];
          sig: string;
          file: File;
          detectedType: WatchDetectedFileType;
          contentHash: string;
        };
        const readyFg: ClassifiedCandidate[] = [];
        const readyPending: ClassifiedCandidate[] = [];
        const readyBilling: ClassifiedCandidate[] = [];

        for (const entry of unseenStable) {
          const sig = buildWatchFileSignature(entry);
          try {
            const file = await readWatchedEntryAsFile({
              backend: watchBackend,
              electronFolderPath: cfg.electronFolderPath,
              entry,
            });
            if (scanEpoch !== watchEpochRef.current) return;
            const buf = await file.arrayBuffer();
            const contentHash = computeFastContentHash(buf);
            const detectedType = await classifyWatchedSpreadsheet(file, cfg, buf);
            if (scanEpoch !== watchEpochRef.current) return;
            const wantsFg =
              (cfg.mode === 'FG_ONLY' || cfg.mode === 'BOTH') &&
              detectedType === 'fg_stock';
            const wantsPending =
              (cfg.mode === 'PENDING_ONLY' || cfg.mode === 'BOTH') &&
              detectedType === 'pending_orders';
            const wantsBilling =
              ((cfg.mode === 'BOTH' && cfg.autoSyncBillingObd) || cfg.mode === 'BILLING_ONLY') &&
              detectedType === 'billing_obd';

            if (!wantsFg && !wantsPending && !wantsBilling) {
              const skipKey = `${sig}::${cfg.mode}::${cfg.fgKeywords}::${cfg.pendingKeywords}::${cfg.billingKeywords}::${cfg.autoSyncBillingObd}::${detectedType}`;
              if (!watchSessionSkipRef.current.has(skipKey) || isManualTrigger) {
                watchSessionSkipRef.current.add(skipKey);
                appendWatchLogEntry({
                  fileName: entry.name,
                  detectedType,
                  status: 'skipped',
                  message:
                    detectedType === 'unknown'
                      ? 'Headers FG Stock, Pending Orders ya Billing/OBD format se match nahi huye.'
                      : `Watch mode (${cfg.mode}) abhi ${
                          detectedType === 'fg_stock'
                            ? 'FG Stock'
                            : detectedType === 'billing_obd'
                            ? 'Billing / OBD'
                            : 'Pending Orders'
                        } ignore kar raha hai (mode/toggle on karte hi sync hoga).`,
                });
              }
              continue;
            }

            const resetCutoff = !isManualTrigger ? loadWatchResetCutoff() : null;
            const blockedByResetCutoff =
              Boolean(resetCutoff) &&
              ((detectedType === 'pending_orders' &&
                typeof resetCutoff?.pendingBeforeMs === 'number' &&
                entry.mtimeMs <= resetCutoff.pendingBeforeMs) ||
                (detectedType === 'fg_stock' &&
                  typeof resetCutoff?.fgBeforeMs === 'number' &&
                  entry.mtimeMs <= resetCutoff.fgBeforeMs));
            if (blockedByResetCutoff) {
              seenMap[sig] = {
                ts: Date.now(),
                kind: detectedType,
                hash: contentHash,
                name: entry.name,
              };
              saveProcessedWatchSignatures(seenMap);
              alreadySeenCount += 1;
              continue;
            }

            // Content hash deduplication: if byte content is identical to already synced version of this file
            const liveHasData =
              detectedType === 'fg_stock'
                ? fgStockRef.current.length > 0
                : detectedType === 'pending_orders'
                ? cleanedRef.current.length > 0
                : true;
            const sameContentAlreadyImported =
              !isManualTrigger &&
              liveHasData &&
              Object.values(seenMap).some(
                (rec) =>
                  getWatchProcessedHash(rec) === contentHash &&
                  getWatchProcessedName(rec) === entry.name &&
                  getWatchProcessedKind(rec) === detectedType
              );
            if (sameContentAlreadyImported) {
              seenMap[sig] = {
                ts: Date.now(),
                kind: detectedType,
                hash: contentHash,
                name: entry.name,
              };
              saveProcessedWatchSignatures(seenMap);
              alreadySeenCount += 1;
              continue;
            }

            if (wantsFg) {
              readyFg.push({ entry, sig, file, detectedType, contentHash });
            } else if (wantsPending) {
              readyPending.push({ entry, sig, file, detectedType, contentHash });
            } else if (wantsBilling) {
              readyBilling.push({ entry, sig, file, detectedType, contentHash });
            }
          } catch (err) {
            const retries = (watchErrorRetryRef.current.get(sig) || 0) + 1;
            watchErrorRetryRef.current.set(sig, retries);
            const errMsg = err instanceof Error ? err.message : 'Unable to read watched file.';
            if (retries === 5 || isManualTrigger) {
              appendWatchLogEntry({
                fileName: entry.name,
                detectedType: 'unknown',
                status: 'error',
                message: errMsg,
              });
              pushToastRef.current('warning', `Watch Sync Error (${entry.name})`, errMsg);
            }
          }
        }

        const importLatestBatch = async (
          list: ClassifiedCandidate[],
          kind: 'fg_stock' | 'pending_orders' | 'billing_obd'
        ): Promise<number> => {
          if (list.length === 0) return 0;
          const kindLabel =
            kind === 'fg_stock'
              ? 'FG Stock'
              : kind === 'billing_obd'
              ? 'SAP Billing / OBD'
              : 'Pending Orders';
          // Mark any older superseded duplicates as seen so we don't replay historical exports
          for (let i = 0; i < list.length - 1; i++) {
            const older = list[i];
            seenMap[older.sig] = {
              ts: Date.now(),
              kind: 'superseded',
              hash: older.contentHash,
              name: older.entry.name,
            };
            appendWatchLogEntry({
              fileName: older.entry.name,
              detectedType: kind,
              status: 'skipped',
              message: `Skipped older ${kindLabel} file (newer "${list[list.length - 1].entry.name}" synced).`,
            });
          }
          saveProcessedWatchSignatures(seenMap);

          const latest = list[list.length - 1];
          try {
            if (scanEpoch !== watchEpochRef.current) return 0;
            if (kind === 'fg_stock') {
              const skuCount = await importFgRef.current(latest.file, {
                fromWatch: true,
                silentResetReceipts: cfg.clearDaytimeReceiptsOnFgSync,
              });
              if (scanEpoch === watchEpochRef.current) {
                seenMap[latest.sig] = {
                  ts: Date.now(),
                  kind: 'fg_stock',
                  hash: latest.contentHash,
                  name: latest.entry.name,
                };
                saveProcessedWatchSignatures(seenMap);
                watchErrorRetryRef.current.delete(latest.sig);
                appendWatchLogEntry({
                  fileName: latest.entry.name,
                  detectedType: 'fg_stock',
                  status: 'imported',
                  message: `Synced ${skuCount || 0} SKUs into Opening FG Stock.`,
                });
              }
              return 1;
            } else if (kind === 'pending_orders') {
              const importRes = await importPendingRef.current(latest.file, {
                fromWatch: true,
                autoAdjustUndeducted: cfg.autoAdjustUndeductedPendingSync,
                watchSig: latest.sig,
              });
              if (scanEpoch === watchEpochRef.current) {
                watchErrorRetryRef.current.delete(latest.sig);
                if (importRes.awaitingReconcile) {
                  appendWatchLogEntry({
                    fileName: latest.entry.name,
                    detectedType: 'pending_orders',
                    status: 'skipped',
                    message: `Found ${importRes.rowCount} rows — Smart Reconcile confirmation ka wait kar raha hai.`,
                  });
                } else {
                  seenMap[latest.sig] = {
                    ts: Date.now(),
                    kind: 'pending_orders',
                    hash: latest.contentHash,
                    name: latest.entry.name,
                  };
                  saveProcessedWatchSignatures(seenMap);
                  appendWatchLogEntry({
                    fileName: latest.entry.name,
                    detectedType: 'pending_orders',
                    status: 'imported',
                    message: `Synced ${importRes.rowCount || 0} rows into Pending Orders (FG Stock preserved).`,
                  });
                }
              }
              return 1;
            } else {
              // SAP Billing / OBD (VL06O / VF05) auto-punch against Demand Archive
              if (archiveRef.current.length === 0) {
                watchSessionSkipRef.current.add(`reconcile_cancel::${latest.sig}`);
                appendWatchLogEntry({
                  fileName: latest.entry.name,
                  detectedType: 'billing_obd',
                  status: 'skipped',
                  message: 'SAP Billing / OBD file mili, lekin Demand Archive abhi khali hai.',
                });
                return 0;
              }
              const parsedBilling = await parseSapBillingReportFile(latest.file);
              if (scanEpoch !== watchEpochRef.current) return 0;
              const rec = reconcileSapBillingAgainstArchive(
                parsedBilling.lines,
                archiveRef.current,
                latest.entry.name,
                {
                  detectedQtyHeader: parsedBilling.detectedQtyHeader,
                  detectedSoHeader: parsedBilling.detectedSoHeader,
                  detectedObdHeader: parsedBilling.detectedObdHeader,
                  detectedMatHeader: parsedBilling.detectedMatHeader,
                }
              );
              const pairsToPunch = rec.demandMatches
                .filter((m) => m.suggestedObdNos.length > 0)
                .map((m) => {
                  const merged = Array.from(
                    new Set([
                      ...String(m.existingObdNo || '')
                        .split(/[,;\s]+/)
                        .map((s) => s.trim().toUpperCase())
                        .filter(Boolean),
                      ...m.suggestedObdNos.map((s) => s.trim().toUpperCase()).filter(Boolean),
                    ])
                  ).join(', ');
                  return {
                    demandId: m.demandId,
                    obdNo: merged,
                    changed: merged !== String(m.existingObdNo || '').trim().toUpperCase(),
                  };
                })
                .filter((x) => x.changed)
                .map(({ demandId, obdNo }) => ({ demandId, obdNo }));

              seenMap[latest.sig] = {
                ts: Date.now(),
                kind: 'billing_obd',
                hash: latest.contentHash,
                name: latest.entry.name,
              };
              saveProcessedWatchSignatures(seenMap);
              watchErrorRetryRef.current.delete(latest.sig);

              if (pairsToPunch.length > 0) {
                applyBulkObdRef.current(pairsToPunch, { silent: true });
                const mismatchNote =
                  rec.mismatches.length > 0
                    ? ` · ${rec.mismatches.length} Qty Mismatch detected (Ops Hub > Billing Reconciler check karein)`
                    : '';
                appendWatchLogEntry({
                  fileName: latest.entry.name,
                  detectedType: 'billing_obd',
                  status: 'imported',
                  message: `Auto-punched OBD across ${pairsToPunch.length} demand(s) from ${parsedBilling.lines.length} billing rows${mismatchNote}.`,
                });
                pushToastRef.current(
                  rec.mismatches.length > 0 ? 'warning' : 'success',
                  `Billing / OBD Auto-Punched (${pairsToPunch.length} Demands)`,
                  `Watch synced "${latest.entry.name}" — ${pairsToPunch.length} demand(s) SAP Punched ho gayin${mismatchNote}.`
                );
                return 1;
              } else {
                appendWatchLogEntry({
                  fileName: latest.entry.name,
                  detectedType: 'billing_obd',
                  status: 'skipped',
                  message: `Checked ${parsedBilling.lines.length} billing rows — ${rec.demandMatches.length} demand(s) pehle se punched hain${
                    rec.mismatches.length > 0 ? ` (${rec.mismatches.length} qty mismatch)` : ''
                  }.`,
                });
                return 0;
              }
            }
          } catch (err) {
            const retries = (watchErrorRetryRef.current.get(latest.sig) || 0) + 1;
            watchErrorRetryRef.current.set(latest.sig, retries);
            const errMsg = err instanceof Error ? err.message : 'Unable to parse watched file.';
            if (err instanceof SapHeaderMappingError) {
              seenMap[latest.sig] = {
                ts: Date.now(),
                kind: 'error',
                hash: latest.contentHash,
                name: latest.entry.name,
              };
              saveProcessedWatchSignatures(seenMap);
            }
            if (err instanceof SapHeaderMappingError || retries === 5 || isManualTrigger) {
              appendWatchLogEntry({
                fileName: latest.entry.name,
                detectedType: kind,
                status: 'error',
                message: errMsg,
              });
              pushToastRef.current('warning', `Watch Sync Error (${latest.entry.name})`, errMsg);
            }
            return 0;
          }
        };

        let importedCount = 0;
        importedCount += await importLatestBatch(readyFg, 'fg_stock');
        importedCount += await importLatestBatch(readyPending, 'pending_orders');
        importedCount += await importLatestBatch(readyBilling, 'billing_obd');

        if (importedCount > 0) {
          setWatchScanHint(
            `Last scan me ${importedCount} file(s) auto-sync ho chuki hain (${scanRes.files.length} total in folder).`
          );
        } else {
          setWatchScanHint(
            `${unseenStable.length} file(s) check ki gayi (${cfg.mode} mode) — Watch Log dekhein.`
          );
        }

        if (!isManualTrigger && waitingStabilityCount === 0) {
          if (cfg.mode === 'PENDING_ONLY' || cfg.mode === 'BOTH') clearWatchResetCutoff('pending');
          if (cfg.mode === 'FG_ONLY' || cfg.mode === 'BOTH') clearWatchResetCutoff('fg');
        }
        if (isManualTrigger && importedCount === 0) {
          pushToastRef.current(
            'info',
            'Watch Check Complete',
            `Checked ${unseenStable.length} new file(s); koi matching active-mode file import nahi hui (Watch Log dekhein).`
          );
        }
      } finally {
        watchScanInFlightRef.current = false;
        setWatchScanningNow(false);
      }
    },
    [appendWatchLogEntry, watchBackend]
  );

  const runWatchFolderScanRef = useRef(runWatchFolderScan);
  runWatchFolderScanRef.current = runWatchFolderScan;

  // Restore saved browser directory handle from IndexedDB on load
  useEffect(() => {
    if (watchBackend !== 'browser_fsa') return;
    let cancelled = false;
    void (async () => {
      const savedHandle = await loadBrowserDirHandleFromIdb();
      if (!savedHandle || cancelled) return;
      watchBrowserDirHandleRef.current = savedHandle;
      const permitted = await ensureBrowserDirPermission(savedHandle, false);
      if (cancelled) return;
      if (permitted) {
        setWatchNeedsPermissionResume(false);
        try {
          if (localStorage.getItem('gaadidispatch_watch_enabled_v1') === '1') {
            watchActiveRef.current = true;
            setWatchActive(true);
          }
        } catch {
          // ignore
        }
      } else {
        setWatchNeedsPermissionResume(true);
      }
    })();
    return () => {
      cancelled = true;
    };
  }, [watchBackend]);

  // Background polling interval + instant focus/visibility rescan when Watch Folder is active
  useEffect(() => {
    if (!watchActive) return;
    const intervalMs = Math.max(2000, (watchConfig.pollIntervalSec || 4) * 1000);
    // Run an immediate scan as soon as polling starts so user never waits 4s or clicks manual reset
    void runWatchFolderScan(false);
    const id = window.setInterval(() => {
      void runWatchFolderScan(false);
    }, intervalMs);
    const handleResumeScan = () => {
      if (document.visibilityState === 'visible') {
        void runWatchFolderScan(false);
      }
    };
    window.addEventListener('focus', handleResumeScan);
    document.addEventListener('visibilitychange', handleResumeScan);
    return () => {
      window.clearInterval(id);
      window.removeEventListener('focus', handleResumeScan);
      document.removeEventListener('visibilitychange', handleResumeScan);
    };
  }, [runWatchFolderScan, watchActive, watchConfig.pollIntervalSec]);

  const handleSaveWatchBackupToFolder = async () => {
    try {
      const folderPath = watchConfigRef.current.electronFolderPath;
      const bridge = window.__GD_ELECTRON_RUNTIME__;
      if (watchBackend !== 'electron' || !folderPath || !bridge?.saveWatchBackup) {
        pushToast(
          'info',
          'Desktop EXE Only',
          'Ye feature Windows Desktop Portable EXE me active Watch Folder ke andar backup save karta hai.'
        );
        return;
      }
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
      const stamp = new Date().toISOString().replace(/[:T]/g, '-').slice(0, 16);
      const fileName = `GaadiDispatch_Backup_${stamp}.json`;
      const res = await bridge.saveWatchBackup(folderPath, fileName, jsonText);
      if (!res.ok) {
        throw new Error(res.error || 'Failed to write backup JSON.');
      }
      appendActivityLog(
        'PIPELINE_UPDATED',
        'Backup Saved to Watch Folder',
        `Saved ${fileName} inside GaadiDispatch_Backups`
      );
      pushToast(
        'success',
        'Backup Saved in Watch Folder',
        `Full JSON backup "${fileName}" GaadiDispatch_Backups/ subfolder me save ho gaya hai.`
      );
    } catch (err) {
      pushToast(
        'error',
        'Folder Backup Failed',
        err instanceof Error ? err.message : 'Unable to save backup into Watch Folder.'
      );
    }
  };

  const handlePickWatchFolder = async () => {
    try {
      if (watchBackend === 'electron') {
        const bridge = window.__GD_ELECTRON_RUNTIME__;
        if (!bridge?.pickWatchFolder) return;
        const res = await bridge.pickWatchFolder();
        if (res.cancelled || !res.folderPath) return;
        const nextCfg: WatchFolderConfig = {
          ...watchConfigRef.current,
          configVersion: CURRENT_WATCH_CONFIG_VERSION,
          electronFolderPath: res.folderPath,
          folderLabel: res.folderName || res.folderPath,
        };
        watchConfigRef.current = nextCfg;
        setWatchConfig(nextCfg);
        saveWatchFolderConfig(nextCfg);
        setWatchNeedsPermissionResume(false);
        setWatchScanHint('');
        watchEpochRef.current += 1;
        if (!nextCfg.skipExistingOnStart) {
          clearProcessedWatchSignatures();
        }
        watchSessionSkipRef.current.clear();
        watchErrorRetryRef.current.clear();
        watchFirstSeenRef.current.clear();
        if (watchActiveRef.current) {
          pushToast('success', 'Watch Folder Updated', `Scanning "${nextCfg.folderLabel}" now...`);
          void runWatchFolderScan(false);
        } else {
          pushToast(
            'success',
            'Watch Folder Selected',
            `Folder "${nextCfg.folderLabel}" set. Ab "Start Auto-Watch" dabayein.`
          );
        }
        return;
      }

      if (watchBackend === 'browser_fsa' && window.showDirectoryPicker) {
        const handle = await window.showDirectoryPicker({
          id: 'sap_watch_folder',
          mode: 'read',
          startIn: 'downloads',
        });
        watchBrowserDirHandleRef.current = handle;
        await saveBrowserDirHandleToIdb(handle);
        const nextCfg: WatchFolderConfig = {
          ...watchConfigRef.current,
          configVersion: CURRENT_WATCH_CONFIG_VERSION,
          folderLabel: handle.name || 'Selected Folder',
        };
        watchConfigRef.current = nextCfg;
        setWatchConfig(nextCfg);
        saveWatchFolderConfig(nextCfg);
        setWatchNeedsPermissionResume(false);
        setWatchScanHint('');
        watchEpochRef.current += 1;
        if (!nextCfg.skipExistingOnStart) {
          clearProcessedWatchSignatures();
        }
        watchSessionSkipRef.current.clear();
        watchErrorRetryRef.current.clear();
        watchFirstSeenRef.current.clear();
        if (watchActiveRef.current) {
          pushToast('success', 'Watch Folder Updated', `Scanning "${nextCfg.folderLabel}" now...`);
          void runWatchFolderScan(false);
        } else {
          pushToast(
            'success',
            'Watch Folder Linked',
            `Folder "${nextCfg.folderLabel}" linked. Ab "Start Auto-Watch" dabayein.`
          );
        }
      }
    } catch (err) {
      if (err instanceof Error && err.name === 'AbortError') return;
      pushToast(
        'error',
        'Folder Pick Failed',
        err instanceof Error ? err.message : 'Unable to pick folder.'
      );
    }
  };

  const handleResumeBrowserWatchPermission = async () => {
    const handle = watchBrowserDirHandleRef.current;
    if (!handle) {
      await handlePickWatchFolder();
      return;
    }
    const granted = await ensureBrowserDirPermission(handle, true);
    if (granted) {
      setWatchNeedsPermissionResume(false);
      let shouldAutoWatch = watchActiveRef.current;
      try {
        if (localStorage.getItem('gaadidispatch_watch_enabled_v1') === '1') {
          shouldAutoWatch = true;
        }
      } catch {
        // ignore
      }
      if (shouldAutoWatch && !watchActiveRef.current) {
        watchActiveRef.current = true;
        setWatchActive(true);
      } else if (watchActiveRef.current) {
        void runWatchFolderScan(false);
      }
      pushToast('success', 'Folder Permission Granted', `Ready to watch "${handle.name}".`);
    } else {
      pushToast('warning', 'Permission Denied', 'Browser ne read permission allow nahi ki.');
    }
  };

  const handleToggleWatchActive = async () => {
    if (watchActive) {
      watchActiveRef.current = false;
      setWatchActive(false);
      try {
        localStorage.setItem('gaadidispatch_watch_enabled_v1', '0');
      } catch {
        // ignore
      }
      pushToast('info', 'Auto-Watch Paused', 'SAP Fiori folder watch pause kar diya gaya hai.');
      return;
    }

    if (watchBackend === 'browser_fsa') {
      if (!watchBrowserDirHandleRef.current) {
        pushToast('warning', 'Pick Folder First', 'Pehle SAP export folder select karein.');
        return;
      }
      const ok = await ensureBrowserDirPermission(watchBrowserDirHandleRef.current, true);
      if (!ok) {
        setWatchNeedsPermissionResume(true);
        pushToast('warning', 'Permission Needed', 'Folder read access allow karein.');
        return;
      }
      setWatchNeedsPermissionResume(false);
    }

    watchSessionSkipRef.current.clear();
    watchErrorRetryRef.current.clear();

    if (watchConfigRef.current.skipExistingOnStart) {
      const baselined = await markCurrentFolderFilesAsSeen(watchConfigRef.current);
      if (baselined > 0) {
        appendWatchLogEntry({
          fileName: `${baselined} Existing File(s)`,
          detectedType: 'unknown',
          status: 'skipped',
          message:
            'Skip Existing Files ON tha — purani files skip ki gayi hain; ab aane wali nayi/updated files auto-sync hongi.',
        });
      }
    }

    watchActiveRef.current = true;
    setWatchActive(true);
    try {
      localStorage.setItem('gaadidispatch_watch_enabled_v1', '1');
    } catch {
      // ignore
    }
    pushToast(
      'success',
      'SAP Watch Folder Active',
      `Watching every ${watchConfigRef.current.pollIntervalSec}s (${watchConfigRef.current.mode}).`
    );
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

  const handleFitAvailableFgFifo = (shortages: VariantShortageInfo[]) => {
    if (!currentMatrix || currentMatrix.isMultiDemand) return;
    if (checkLockedDemandGuard(currentMatrix.demandId)) return;
    const res = fitAvailableFgFifoToMatrix({
      matrix: currentMatrix,
      shortages,
    });
    if (!res) {
      pushToast(
        'info',
        'Already Fits Ready FG',
        'Current Demand quantities already fit within Ready FG Availability.'
      );
      return;
    }
    pushUndoSnapshot(currentMatrix);
    setCurrentMatrix(res.updatedMatrix);
    setHasUnsavedEdits(true);
    pushToast(
      'success',
      'Fitted to Available FG (FIFO)',
      `Allocated ready FG stock in Row 1 → ${currentMatrix.rows.length} loading order across ${res.adjustedSkus} SKU(s) (−${res.totalReducedBags} overflow bags).`
    );
  };

  const handleApplyResizeAndSplit = (
    movedRowIndices: number[],
    newCapMt: number,
    newMaxBags: number,
    splitVehicleNo: string
  ) => {
    if (!currentMatrix || currentMatrix.isMultiDemand) return;
    if (movedRowIndices.length > 0 && splitVehicleNo.trim()) {
      if (checkLockedDemandGuard(currentMatrix.demandId)) return;
    }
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
    if (checkLockedDemandGuard(fromDemandId)) return;

    const fromIdUp = fromDemandId.trim().toUpperCase();
    const currentArchive = archiveRef.current;
    const oldFromRows = currentArchive.filter((r) => r.demandId.trim().toUpperCase() === fromIdUp);

    let remainingToDeduct = borrowQty;
    let deductedActual = 0;

    const updatedArchive: ArchiveRecord[] = [];
    for (const rec of currentArchive) {
      if (
        remainingToDeduct > 0 &&
        rec.demandId.trim().toUpperCase() === fromIdUp &&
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

    archiveRef.current = updatedArchive;
    setArchive(updatedArchive);

    let nextCleaned = cleanedRef.current;
    if (oldFromRows.some(isArchiveDeducted)) {
      const newFromRows = updatedArchive.filter(
        (r) => r.demandId.trim().toUpperCase() === fromIdUp
      );
      nextCleaned = reconcileCleanedDataForDeductedChange(nextCleaned, oldFromRows, newFromRows);
      cleanedRef.current = nextCleaned;
      setCleanedData(nextCleaned);
    }

    if (
      currentMatrix &&
      currentMatrix.demandId.trim().toUpperCase() === fromIdUp
    ) {
      const rebuilt = buildDemandMatrixFromArchiveIds(updatedArchive, [fromDemandId]);
      const nextMat = rebuilt ? enrichMatrixOrderMetadata(rebuilt, nextCleaned, updatedArchive) : null;
      setCurrentMatrix(nextMat);
      setBaselineMatrix(nextMat);
      setUndoStack([]);
      setHasUnsavedEdits(false);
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

  const handleApplyBulkObdMatches = (
    pairs: Array<{ demandId: string; obdNo: string }>,
    opts?: { silent?: boolean }
  ) => {
    const map = new Map<string, string>();
    for (const p of pairs) {
      map.set(p.demandId.trim().toUpperCase(), p.obdNo.trim().toUpperCase());
    }
    if (map.size === 0) return;

    let updatedLines = 0;
    const nextArchive = archiveRef.current.map((rec) => {
      const obd = map.get(rec.demandId.trim().toUpperCase());
      if (!obd) return rec;
      updatedLines += 1;
      return {
        ...rec,
        status: isArchiveDeducted(rec) ? ('SAP Punched (Deducted)' as const) : ('SAP Punched' as const),
        sapObdNo: obd,
      };
    });
    archiveRef.current = nextArchive;
    setArchive(nextArchive);
    if (!opts?.silent) {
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
    }
  };
  applyBulkObdRef.current = handleApplyBulkObdMatches;

  // Sync partial billed qty from VL06O Reconciler -> Archive, CleanedData, and Active Matrix
  const handleSyncSapMismatchQty = (items: SapBillingMismatchSyncItem[]) => {
    if (items.length === 0) return;

    const itemByCompositeKey = new Map<string, SapBillingMismatchSyncItem>();
    const touchedDemands = new Set<string>();
    for (const item of items) {
      const demUp = item.demandId.trim().toUpperCase();
      const soUp = (item.salesOrder || '').trim().toUpperCase();
      const drUp = (item.drCode || '').trim().toUpperCase();
      const matNorm = normalizeSkuKey(item.materialCode);
      const compKey = `${demUp}||${soUp}||${drUp}||${matNorm}`;
      itemByCompositeKey.set(compKey, item);
      touchedDemands.add(demUp);
    }

    const oldArchive = archiveRef.current;
    const oldRowsForTouched = oldArchive.filter((r) =>
      touchedDemands.has(r.demandId.trim().toUpperCase())
    );

    const seenCompositeKeys = new Set<string>();
    const nextArchive: ArchiveRecord[] = [];
    let updatedCount = 0;

    for (const rec of oldArchive) {
      const demUp = rec.demandId.trim().toUpperCase();
      if (!touchedDemands.has(demUp)) {
        nextArchive.push(rec);
        continue;
      }

      const compKey = `${demUp}||${(rec.salesOrder || '').trim().toUpperCase()}||${(rec.drCode || '')
        .trim()
        .toUpperCase()}||${normalizeSkuKey(rec.materialCode)}`;
      const syncItem = itemByCompositeKey.get(compKey);
      if (!syncItem) {
        nextArchive.push(rec);
        continue;
      }

      // First matching record in a group gets the full sapBilledQty (if > 0); duplicate split rows drop cleanly
      if (seenCompositeKeys.has(compKey)) {
        updatedCount += 1;
        continue;
      }
      seenCompositeKeys.add(compKey);

      const billedQty = Math.max(0, Math.round(Number(syncItem.sapBilledQty) || 0));
      const prevQty = Number(rec.qty) || 0;
      updatedCount += 1;

      if (billedQty <= 0) {
        continue;
      }

      const origQty = Math.max(Number(rec.originalPendingQty) || 0, prevQty);
      const nextStatus = syncItem.obdNo
        ? isArchiveDeducted(rec)
          ? 'SAP Punched (Deducted)'
          : 'SAP Punched'
        : rec.status;
      nextArchive.push({
        ...rec,
        qty: billedQty,
        sapObdNo: syncItem.obdNo || rec.sapObdNo,
        status: pickHigherDemandStatus(rec.status, nextStatus),
        originalPendingQty: origQty > billedQty ? origQty : rec.originalPendingQty,
        shortageReason:
          billedQty < origQty ? 'SAP VL06O Billed Qty Synced' : rec.shortageReason,
      });
    }

    archiveRef.current = nextArchive;
    setArchive(nextArchive);

    let nextCleaned = cleanedRef.current;
    let cleanedChanged = false;
    for (const demUp of Array.from(touchedDemands)) {
      const oldForDem = oldRowsForTouched.filter(
        (r) => r.demandId.trim().toUpperCase() === demUp
      );
      if (oldForDem.some(isArchiveDeducted)) {
        const newForDem = nextArchive.filter(
          (r) => r.demandId.trim().toUpperCase() === demUp
        );
        nextCleaned = reconcileCleanedDataForDeductedChange(nextCleaned, oldForDem, newForDem);
        cleanedChanged = true;
      }
    }
    if (cleanedChanged) {
      cleanedRef.current = nextCleaned;
      setCleanedData(nextCleaned);
    }

    if (
      currentMatrix &&
      !currentMatrix.isMultiDemand &&
      touchedDemands.has(currentMatrix.demandId.trim().toUpperCase())
    ) {
      const rebuilt = buildDemandMatrixFromArchiveIds(nextArchive, [currentMatrix.demandId]);
      const enriched = rebuilt ? enrichMatrixOrderMetadata(rebuilt, nextCleaned, nextArchive) : null;
      setCurrentMatrix(enriched);
      setBaselineMatrix(enriched);
      setUndoStack([]);
      setHasUnsavedEdits(false);
    }

    appendActivityLog(
      'OBD_PUNCHED',
      `VL06O Partial Qty Synced (${items.length} Lines)`,
      `Adjusted ${updatedCount} archive record(s) across ${touchedDemands.size} demand(s) to match SAP VL06O Billed Qty`
    );
    pushToast(
      'success',
      `VL06O Billed Qty Synced (${items.length} Lines)`,
      `Updated ${updatedCount} archive record(s) across ${touchedDemands.size} demand(s) — Pending Remaining Balance & Matrix synced.`
    );
  };

  // Fast Skipped Orders Quick-Add (either append to Active Demand or create a New Truck Demand)
  const handleQuickAddSkippedTokens = (tokens: string[], targetVehicleNo?: string) => {
    const cleanTokens = tokens.map((t) => t.trim()).filter(Boolean);
    if (cleanTokens.length === 0) return;

    const vehOverride = (targetVehicleNo || '').trim().toUpperCase();

    if (!vehOverride && currentMatrix && !currentMatrix.isMultiDemand && !isDemandIdLocked(currentMatrix.demandId)) {
      const ok = handleAppendPartiesToCurrentMatrix(cleanTokens.join(' '));
      if (ok) {
        setShowSkippedOrdersModal(false);
        setActiveTab('demand_view');
      }
      return;
    }

    if (vehOverride) {
      const res = generateDemandInTypedSequence({
        vehicleNo: vehOverride,
        rawParties: cleanTokens.join(' '),
        routeFilter: '',
        cleanedData: cleanedRef.current,
        archive: archiveRef.current,
        colorCounter,
        planMode: 'ALL',
      });
      if (res) {
        const taggedSkippedRecords = tagArchiveRecordsWithBatch(res.archiveRecords);
        const nextArchive = [...archiveRef.current, ...taggedSkippedRecords];
        archiveRef.current = nextArchive;
        setArchive(nextArchive);
        setColorCounter(res.nextColorCounter);
        seedDemandMetaFromVehicle(res.matrix.demandId, res.matrix.vehicleNo, taggedSkippedRecords);
        recordVehicleNoInDirectory(res.matrix.vehicleNo, res.matrix.route);
        setCurrentMatrix(res.matrix);
        setBaselineMatrix(res.matrix);
        setUndoStack([]);
        setHasUnsavedEdits(false);
        setShowSkippedOrdersModal(false);
        setActiveTab('demand_view');
        pushToast(
          'success',
          `Skipped Orders Loaded (${res.matrix.colorCode})`,
          `Created ${res.matrix.demandId} for ${res.matrix.vehicleNo} with ${res.matrix.rows.length} stop(s).`
        );
        return;
      }
    }

    setRawParties((prev) => {
      const existing = prev.trim();
      const joined = cleanTokens.join(' ');
      return existing ? `${existing} ${joined}` : joined;
    });
    if (vehOverride) setVehicleNo(vehOverride);
    setShowSkippedOrdersModal(false);
    setActiveTab('quick_input');
    pushToast(
      'info',
      `Added ${cleanTokens.length} Skipped Party Token(s)`,
      'Queued into Quick Input — enter Gaadi No and press Ctrl+Enter to generate.'
    );
  };

  const handleCreateMultiplePackTrucks = (
    plans: MultiTruckPackPlan[],
    vehicleNames: Record<number, string>
  ) => {
    if (plans.length === 0) return;
    let runningArchive = [...archiveRef.current];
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
        cleanedData: cleanedRef.current,
        archive: runningArchive,
        colorCounter: runningCounter,
      });
      if (!res) continue;
      const taggedPackRecords = tagArchiveRecordsWithBatch(res.archiveRecords);
      runningArchive = [...runningArchive, ...taggedPackRecords];
      runningCounter = res.nextColorCounter;
      lastMatrix = res.matrix;
      createdCount += 1;
      recordVehicleNoInDirectory(res.matrix.vehicleNo, res.matrix.route);
      const vehKey = res.matrix.vehicleNo.trim().toUpperCase().replace(/\s+/g, '');
      const matchedDir = opsConfigRef.current.vehicleDirectory.find(
        (v) => v.vehicleNo.trim().toUpperCase().replace(/\s+/g, '') === vehKey
      );
      const metaKey = normalizeDemandMetaKey(res.matrix.demandId) || res.matrix.demandId;
      newMetaEntries[metaKey] = {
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

    archiveRef.current = runningArchive;
    setArchive(runningArchive);
    setColorCounter(runningCounter);
    setDemandMeta((prev) => ({ ...prev, ...newMetaEntries }));
    setCurrentMatrix(lastMatrix);
    setBaselineMatrix(lastMatrix);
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
    const meta = getDemandMetaEntry(demandMeta, currentMatrix.demandId);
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
    setSelectedOrderDates([]);
    if (draft.vehicleNo) {
      setVehicleNo(draft.vehicleNo);
      const cleanVehNoSpace = draft.vehicleNo.trim().toUpperCase().replace(/\s+/g, '');
      const dirHit = opsConfigRef.current.vehicleDirectory.find(
        (v) => v.vehicleNo.trim().toUpperCase().replace(/\s+/g, '') === cleanVehNoSpace
      );
      if (dirHit && (dirHit.freightRate || 0) > 0) {
        setQuickFreightMode(dirHit.freightMode || defaultQuickFreightMode);
        setQuickFreightRate(String(dirHit.freightRate));
      } else {
        setQuickFreightMode(defaultQuickFreightMode);
        setQuickFreightRate('');
      }
    }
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
      archiveRef.current,
      colorCounter
    );
    archiveRef.current = normalized;
    setArchive(normalized);
    setColorCounter(nextColorCounter);

    if (currentMatrix && !currentMatrix.isMultiDemand) {
      const refreshed = buildDemandMatrixFromArchiveIds(normalized, [currentMatrix.demandId]);
      if (refreshed) {
        const enriched = enrichMatrixOrderMetadata(refreshed, cleanedRef.current, normalized);
        setCurrentMatrix(enriched);
        setBaselineMatrix(enriched);
        setUndoStack([]);
        setHasUnsavedEdits(false);
      }
    }

    pushToast(
      'success',
      'All Logic Applied & Synced',
      `Demands unique-coded/updated: ${updatedDemandCount} · All workbook views synced · B&W Landscape Print ready.`
    );
  };

  const normalizeShortcutKey = (e: KeyboardEvent): string => {
    const code = e.code || '';
    if (code.startsWith('Key') && code.length === 4) {
      return code.slice(3).toLowerCase();
    }
    if (code.startsWith('Digit') && code.length === 6) {
      return code.slice(5);
    }
    if (code === 'Backspace') return 'backspace';
    if (code === 'Enter' || code === 'NumpadEnter') return 'enter';
    if (code === 'Slash') return '/';
    return e.key.toLowerCase();
  };

  shortcutActionRef.current = (e: KeyboardEvent) => {
    if (isCheckingQrUrl || qrStandaloneMode) {
      if (e.key === 'Escape' && showQrScannerModal) {
        e.preventDefault();
        setShowQrScannerModal(false);
      }
      return;
    }

    const key = normalizeShortcutKey(e);
    const target = e.target as HTMLElement | null;
    const tag = target?.tagName?.toLowerCase() || '';
    const isTypingInput =
      tag === 'input' ||
      tag === 'textarea' ||
      tag === 'select' ||
      Boolean(target?.isContentEditable);

    if (key === 'f1' || (e.altKey && !e.shiftKey && !e.ctrlKey && !e.metaKey && key === 'h')) {
      e.preventDefault();
      setShowShortcutsModal((prev) => !prev);
      return;
    }

    if (e.key === '?' && !e.ctrlKey && !e.metaKey && !e.altKey && !isTypingInput) {
      e.preventDefault();
      setShowShortcutsModal((prev) => !prev);
      return;
    }

    if ((e.ctrlKey || e.metaKey) && !e.altKey && !e.shiftKey && (e.code === 'Space' || e.key === ' ')) {
      if (!confirmPrompt && !showStartupAuthGate) {
        e.preventDefault();
        setShowSpotlight((prev) => !prev);
        return;
      }
    }

    if (e.key === 'Escape') {
      if (confirmPrompt) setConfirmPrompt(null);
      else if (showResetDataModal) setShowResetDataModal(false);
      else if (sapMappingPrompt) setSapMappingPrompt(null);
      else if (supervisorPinModalMode) {
        setSupervisorPinModalMode(null);
        setPinVerifyRequest(null);
      } else if (showAdminModal) setShowAdminModal(false);
      else if (showAuthModal && !showStartupAuthGate) setShowAuthModal(false);
      else if (showSpotlight) setShowSpotlight(false);
      else if (showTruckBalancer) setShowTruckBalancer(false);
      else if (partyHistoryTarget) setPartyHistoryTarget(null);
      else if (showBrandStampModal) setShowBrandStampModal(false);
      else if (showDeliveryBillingModal) setShowDeliveryBillingModal(false);
      else if (showThermalModal) setShowThermalModal(false);
      else if (showUserGuideModal) setShowUserGuideModal(false);
      else if (sapSummaryModalTab !== null) setSapSummaryModalTab(null);
      else if (showWatchFolderModal) setShowWatchFolderModal(false);
      else if (showOfflinePortableModal) setShowOfflinePortableModal(false);
      else if (showShortcutsModal) setShowShortcutsModal(false);
      else if (showGlobalSearch) setShowGlobalSearch(false);
      else if (showPreviewModal) setShowPreviewModal(false);
      else if (markObdDefaultId !== null) setMarkObdDefaultId(null);
      else if (deleteDefaultId !== null) setDeleteDefaultId(null);
      else if (showBackupModal) setShowBackupModal(false);
      else if (showExcelMacroModal) setShowExcelMacroModal(false);
      else if (showManualExcelModal) setShowManualExcelModal(false);
      else if (manualModalState?.open) setManualModalState(null);
      else if (showCloudModal) setShowCloudModal(false);
      else if (showReverseLoadingModal) setShowReverseLoadingModal(false);
      else if (showA5ChallanModal) setShowA5ChallanModal(false);
      else if (showBatchChallanModal) setShowBatchChallanModal(false);
      else if (showDowngradeModal) setShowDowngradeModal(false);
      else if (showBorrowModal) setShowBorrowModal(false);
      else if (showBulkObdModal) setShowBulkObdModal(false);
      else if (showWhatsAppParserModal) setShowWhatsAppParserModal(false);
      else if (showSapBillingModal) setShowSapBillingModal(false);
      else if (showSkippedOrdersModal) setShowSkippedOrdersModal(false);
      else if (showEodWizard) setShowEodWizard(false);
      else if (showPendingDiffModal) setShowPendingDiffModal(false);
      else if (showDemandQrModal) setShowDemandQrModal(false);
      else if (showQrScannerModal) setShowQrScannerModal(false);
      else if (showThemeModal) setShowThemeModal(false);
      else if (showUndoPopover) setShowUndoPopover(false);
      else if (showSizePopover) setShowSizePopover(false);
      else if (showSapStrip) setShowSapStrip(false);
      else if (showCalcWidget) setShowCalcWidget(false);
      else if (focusMode) setFocusMode(false);
      else if (qrScannedDemand) {
        setQrScannedDemand(null);
        setQrStandaloneMode(false);
      }
      return;
    }

    const hasOpenBlockingModal = Boolean(
      confirmPrompt ||
        showResetDataModal ||
        sapMappingPrompt ||
        showBrandStampModal ||
        showDeliveryBillingModal ||
        supervisorPinModalMode ||
        showAdminModal ||
        showAuthModal ||
        showStartupAuthGate ||
        showSpotlight ||
        showTruckBalancer ||
        partyHistoryTarget ||
        showThermalModal ||
        pendingReuploadState ||
        showUserGuideModal ||
        sapSummaryModalTab !== null ||
        showWatchFolderModal ||
        showOfflinePortableModal ||
        showShortcutsModal ||
        showGlobalSearch ||
        showPreviewModal ||
        markObdDefaultId !== null ||
        deleteDefaultId !== null ||
        showBackupModal ||
        showExcelMacroModal ||
        showManualExcelModal ||
        manualModalState?.open ||
        showCloudModal ||
        showReverseLoadingModal ||
        showA5ChallanModal ||
        showBatchChallanModal ||
        showDowngradeModal ||
        showBorrowModal ||
        showBulkObdModal ||
        showWhatsAppParserModal ||
        showSapBillingModal ||
        showSkippedOrdersModal ||
        showEodWizard ||
        showPendingDiffModal ||
        showDemandQrModal ||
        showQrScannerModal ||
        showThemeModal ||
        qrScannedDemand
    );
    if (hasOpenBlockingModal) {
      return;
    }

    const getActiveSalesOrders = (): string[] => {
      const tab = activeTabRef.current;
      if (tab === 'row_wise') {
        if (currentMatrix) {
          return uniqueNonEmpty(currentMatrix.rows.map((r) => r.salesOrder));
        }
        return uniqueNonEmpty(archive.map((r) => r.salesOrder));
      }
      if (tab === 'sap_punch') {
        return uniqueNonEmpty(sapPunchLines.map((l) => l.salesOrder));
      }
      if (tab === 'all_merged' && mergedMatrix) {
        return uniqueNonEmpty(mergedMatrix.rows.map((r) => r.salesOrder));
      }
      if (tab === 'all_individual' && individualMatrices.length > 0) {
        return uniqueNonEmpty(
          individualMatrices.flatMap((blk) => blk.rows.map((r) => r.salesOrder))
        );
      }
      if (currentMatrix) {
        return uniqueNonEmpty(currentMatrix.rows.map((r) => r.salesOrder));
      }
      return uniqueNonEmpty(archive.map((r) => r.salesOrder));
    };

    if ((e.ctrlKey || e.metaKey) && e.altKey && !e.shiftKey) {
      switch (key) {
        case '0':
          e.preventDefault();
          handleResetActualSize();
          break;
        case 'a':
          e.preventDefault();
          setActiveTab('quick_input');
          setTimeout(() => {
            window.dispatchEvent(new CustomEvent('gd-quickinput-action', { detail: { action: 'focus-rate' } }));
          }, 60);
          break;
        case 'b':
          e.preventDefault();
          handleExportFullWorkspaceJson();
          break;
        case 'c': {
          e.preventDefault();
          if (activeTabRef.current === 'demand_view' && currentMatrix) {
            window.dispatchEvent(new CustomEvent('gd-demand-action', { detail: { action: 'copy-matrix-tsv' } }));
          } else {
            const sos = getActiveSalesOrders();
            if (sos.length === 0) {
              pushToast('info', 'No Sales Orders', 'Active view mein copy karne ke liye koi Sales Order nahi mila.');
            } else {
              markSalesOrdersCopied(sos);
              void copyTextToClipboard(sos.join('\n'), `Sales Orders (${sos.length})`);
            }
          }
          break;
        }
        case 'd':
          e.preventDefault();
          void handleDownloadFgTemplateSafe();
          break;
        case 'e': {
          e.preventDefault();
          const curTab = activeTabRef.current;
          if (curTab === 'demand_view' && currentMatrix) {
            void handleExportCurrentSheetSafe(currentMatrix);
          } else if (curTab === 'master_sheet') {
            void exportMasterSheetExcel(opsConfig.vehicleDirectory, opsConfig.partyRouteMaster || []);
            pushToast('success', 'Master Sheet Exported', 'Downloaded Master_Sheet_Veh_DR.xlsx.');
          } else if (curTab === 'product_tally') {
            void handleExportProductTallySafe();
          } else if (curTab === 'sap_punch') {
            void exportSapPunchExcel(sapPunchLines, currentMatrix?.demandId || 'Current');
          } else if (curTab === 'freight_ledger') {
            const mis = buildMonthlyMisSummary({
              archive,
              cleanedData,
              demandMeta,
              vehicleDirectory: opsConfig.vehicleDirectory,
              monthKey: 'ALL',
              defaultBagWeightKg,
            });
            void exportMonthlyMisExcel(mis);
          } else if (curTab === 'all_merged' && mergedMatrix) {
            void exportSingleMatrixExcel(mergedMatrix, cleanedData, 'all_merged', archive);
          } else {
            void handleExportWorkbookSafe();
          }
          break;
        }
        case 'f':
          e.preventDefault();
          setOpsHubInitialSubTab('fg_pipeline');
          setActiveTab('fg_pipeline');
          break;
        case 'g':
          e.preventDefault();
          if (currentMatrix && !currentMatrix.isMultiDemand) {
            setActiveTab('demand_view');
            setTimeout(() => {
              window.dispatchEvent(new CustomEvent('gd-demand-action', { detail: { action: 'toggle-gate-pass' } }));
            }, 60);
          } else {
            pushToast('info', 'Single Demand Required', 'Gate Pass edit karne ke liye Demand View open karein.');
          }
          break;
        case 'h':
          e.preventDefault();
          handleHardResetEverything();
          break;
        case 'i':
          e.preventDefault();
          setActiveTab('cleaned_data');
          break;
        case 'j':
          e.preventDefault();
          setActiveTab('loading_sequence');
          break;
        case 'k': {
          e.preventDefault();
          const modes: DeskMode[] = ['BILLING', 'GODOWN', 'GATE'];
          const nextIdx = (modes.indexOf(deskMode) + 1) % modes.length;
          const nextMode = modes[nextIdx];
          setDeskMode(nextMode);
          setShowAllDeskTabs(false);
          const allowed = DESK_MODE_TABS[nextMode];
          if (allowed && !allowed.includes(activeTabRef.current)) {
            setActiveTab(allowed[0]);
          }
          pushToast('info', `Role Desk → ${nextMode}`, `Switched workspace mode to ${nextMode}.`);
          break;
        }
        case 'l':
          e.preventDefault();
          setActiveTab('demand_view');
          setTimeout(() => {
            window.dispatchEvent(new CustomEvent('gd-demand-action', { detail: { action: 'reset-print-setup' } }));
          }, 60);
          pushToast('info', 'Page Setup Reset', 'Demand Print Page Setup default values par reset ho gaya.');
          break;
        case 'm':
          e.preventDefault();
          if (currentMatrix && !currentMatrix.isMultiDemand) {
            setActiveTab('demand_view');
            setTimeout(() => {
              window.dispatchEvent(new CustomEvent('gd-demand-action', { detail: { action: 'open-save-template' } }));
            }, 60);
          } else {
            pushToast('info', 'Single Demand Required', 'Weekly Milk-Run Template save karne ke liye Demand View kholein.');
          }
          break;
        case 'n':
          e.preventDefault();
          setActiveTab('quick_input');
          setTimeout(() => {
            window.dispatchEvent(new CustomEvent('gd-quickinput-action', { detail: { action: 'queue-all-unplanned' } }));
          }, 60);
          break;
        case 'o':
          e.preventDefault();
          void handleDownloadOfflineHtmlApp(true);
          break;
        case 'p':
          e.preventDefault();
          setActiveTab('demand_view');
          setTimeout(() => {
            window.dispatchEvent(new CustomEvent('gd-demand-action', { detail: { action: 'toggle-half-page-print' } }));
          }, 60);
          pushToast('info', 'Half-Page (50%) Print Toggled', 'Switched between Half-Page Auto-Fit & Full 1-Page in Demand View.');
          break;
        case 'q':
          e.preventDefault();
          setActiveTab('loading_floor');
          setTimeout(() => {
            window.dispatchEvent(new CustomEvent('gd-open-gate-queue-form'));
          }, 80);
          break;
        case 'r': {
          e.preventDefault();
          if (!currentMatrix || currentMatrix.isMultiDemand) {
            pushToast('info', 'Single Demand Required', 'Fair Rationing ke liye Demand View open karein.');
            break;
          }
          const rawShort = computeMatrixVariantShortages({
            matrix: currentMatrix,
            fgStock: effectiveFgStock,
            archive,
            fgDeductionMode,
            fgBaselineAt: opsConfig.fgBaselineAt,
            defaultBagWeightKg,
          });
          const enriched = enrichVariantShortagesWithPipeline({
            variants: rawShort,
            openingFgStock: fgStock,
            productionReceipts: opsConfig.productionReceipts,
            millPipeline: opsConfig.millPipeline,
          });
          handleApplyFairRationing(enriched);
          break;
        }
        case 's':
          e.preventDefault();
          setShowSkippedOrdersModal((prev) => !prev);
          break;
        case 't':
          e.preventDefault();
          void handleCreateBackup();
          break;
        case 'u':
          e.preventDefault();
          setActiveTab('self_builder');
          break;
        case 'v':
          e.preventDefault();
          setActiveTab('master_sheet');
          break;
        case 'w':
          e.preventDefault();
          setActiveTab('quick_input');
          setTimeout(() => {
            window.dispatchEvent(new CustomEvent('gd-quickinput-action', { detail: { action: 'focus-vehicle' } }));
          }, 60);
          break;
        case 'y':
          e.preventDefault();
          setActiveTab('freight_ledger');
          break;
        case 'z':
          e.preventDefault();
          setActiveTab('quick_input');
          setTimeout(() => {
            window.dispatchEvent(new CustomEvent('gd-quickinput-action', { detail: { action: 'focus-parties' } }));
          }, 60);
          break;
        default:
          break;
      }
      return;
    }

    if ((e.ctrlKey || e.metaKey) && !e.altKey) {
      if (key === 'k') {
        e.preventDefault();
        setShowGlobalSearch((prev) => !prev);
      } else if (key === 's') {
        if (activeTabRef.current === 'demand_view' || (currentMatrix && !currentMatrix.isMultiDemand)) {
          e.preventDefault();
          handleSaveEditedDemand();
        }
      } else if (key === 'enter') {
        e.preventDefault();
        handleGenerateDemand();
      }
      return;
    }

    const getActiveDrCodes = (): string[] => {
      const tab = activeTabRef.current;
      if (tab === 'row_wise') {
        if (currentMatrix) {
          return uniqueNonEmpty(currentMatrix.rows.map((r) => r.drCode));
        }
        return uniqueNonEmpty(archive.map((r) => r.drCode));
      }
      if (tab === 'sap_punch') {
        return uniqueNonEmpty(sapPunchLines.map((l) => l.drCode));
      }
      if (tab === 'all_merged' && mergedMatrix) {
        return uniqueNonEmpty(mergedMatrix.rows.map((r) => r.drCode));
      }
      if (tab === 'all_individual' && individualMatrices.length > 0) {
        return uniqueNonEmpty(
          individualMatrices.flatMap((blk) => blk.rows.map((r) => r.drCode))
        );
      }
      if (currentMatrix) {
        return uniqueNonEmpty(currentMatrix.rows.map((r) => r.drCode));
      }
      return uniqueNonEmpty(archive.map((r) => r.drCode));
    };

    if (e.altKey && e.shiftKey && !e.ctrlKey && !e.metaKey) {
      switch (key) {
        case 'a':
          e.preventDefault();
          if (archive.length > 0) setShowBatchChallanModal(true);
          else pushToast('info', 'No Archived Demands', 'Pehle koi demand banayein.');
          break;
        case 'b':
          e.preventDefault();
          setShowBulkObdModal(true);
          break;
        case 'c':
          e.preventDefault();
          setShowCloudModal((prev) => !prev);
          break;
        case 'd':
          e.preventDefault();
          setActiveTab('dispatch_register');
          break;
        case 'e':
          e.preventDefault();
          if (currentMatrix) {
            void handleExportCurrentSheetSafe(currentMatrix);
          } else {
            pushToast('info', 'No Active Demand', 'Pehle koi Demand open karein tabhi Current Sheet export hogi.');
          }
          break;
        case 'f':
          e.preventDefault();
          if (pendingDiff) {
            setShowPendingDiffModal(true);
          } else {
            setOpsHubInitialSubTab('radars_diff');
            setActiveTab('fg_pipeline');
          }
          break;
        case 'g':
          e.preventDefault();
          setActiveTab('all_merged');
          break;
        case 'h':
          e.preventDefault();
          setActiveTab('demand_view');
          setShowDemandHeaderEdit((prev) => !prev);
          break;
        case 'i':
          e.preventDefault();
          setActiveTab('all_individual');
          break;
        case 'j':
          e.preventDefault();
          if (!currentMatrix) {
            pushToast('info', 'No Active Demand', 'Demand PDF download ke liye pehle koi Demand open karein.');
          } else {
            setActiveTab('demand_view');
            setTimeout(() => {
              window.dispatchEvent(new CustomEvent('gd-demand-action', { detail: { action: 'download-pdf' } }));
            }, 60);
          }
          break;
        case 'k': {
          e.preventDefault();
          const drs = getActiveDrCodes();
          if (drs.length === 0) {
            pushToast('info', 'No DR Codes', 'Active view mein copy karne ke liye koi DR Code nahi mila.');
          } else {
            void copyTextToClipboard(drs.join('\n'), `DR Codes (${drs.length})`);
          }
          break;
        }
        case 'l':
          e.preventDefault();
          if (!currentMatrix) {
            pushToast('info', 'No Active Demand', 'Pehle Demand View mein koi demand load karein.');
          } else {
            const vl01n = buildSapVl01nGridText(currentMatrix, opsConfig.materialSlocs);
            void copyTextToClipboard(vl01n, 'SAP VL01N Grid');
          }
          break;
        case 'm':
          e.preventDefault();
          setActiveTab('partial_materials');
          break;
        case 'n':
          e.preventDefault();
          handleStartNewDay();
          break;
        case 'o':
          e.preventDefault();
          if (currentMatrix && !currentMatrix.isMultiDemand) {
            setShowBorrowModal(true);
          } else {
            pushToast('info', 'Single Demand Required', 'Borrow / Swap Stock ke liye single Demand kholein.');
          }
          break;
        case 'p':
          e.preventDefault();
          setActiveTab('product_tally');
          break;
        case 'q':
          e.preventDefault();
          setShowQrScannerModal(true);
          break;
        case 'r':
          e.preventDefault();
          if (currentMatrix && !currentMatrix.isMultiDemand) {
            setShowDowngradeModal(true);
          } else {
            pushToast('info', 'Single Demand Required', 'Resize / Split Truck ke liye single Demand kholein.');
          }
          break;
        case 's':
          e.preventDefault();
          setAutoSaveEnabled((prev) => {
            const next = !prev;
            pushToast('info', `Auto-Save ${next ? 'ON' : 'OFF'}`, next ? 'Auto-Save enabled.' : 'Manual Save mode.');
            return next;
          });
          break;
        case 't':
          e.preventDefault();
          setShowThemeModal((prev) => !prev);
          break;
        case 'u':
          e.preventDefault();
          if (currentMatrix && !currentMatrix.isMultiDemand) {
            const currentlyLocked = isDemandIdLocked(currentMatrix.demandId);
            handleUpdateLogisticsMeta(currentMatrix.demandId, {
              isLocked: !currentlyLocked,
              lockedAt: !currentlyLocked ? new Date().toISOString() : undefined,
              lockedReason: !currentlyLocked ? 'Keyboard Lock' : undefined,
            });
          } else {
            pushToast('info', 'Single Demand Required', 'Lock/Unlock toggle karne ke liye Demand View kholein.');
          }
          break;
        case 'v':
          e.preventDefault();
          setShowExcelMacroModal((prev) => !prev);
          break;
        case 'w':
          e.preventDefault();
          setShowEodWizard((prev) => !prev);
          break;
        case 'x':
          e.preventDefault();
          if (!currentMatrix) {
            pushToast('info', 'No Active Demand', 'SAP .vbs script ke liye koi Demand open karein.');
          } else {
            const scriptText = buildSapVl01nVbsScript(currentMatrix, opsConfig.materialSlocs);
            const blob = new Blob([scriptText], { type: 'text/plain;charset=utf-8' });
            const url = URL.createObjectURL(blob);
            const a = document.createElement('a');
            a.href = url;
            a.download = `SAP_VL01N_${currentMatrix.vehicleNo || currentMatrix.demandId}_${currentMatrix.demandId}.vbs`;
            document.body.appendChild(a);
            a.click();
            document.body.removeChild(a);
            URL.revokeObjectURL(url);
            pushToast('success', 'SAP .vbs Script Downloaded', `Ready for ${currentMatrix.demandId}`);
          }
          break;
        case 'y':
          e.preventDefault();
          if (!currentMatrix) {
            pushToast('info', 'No Active Demand', 'WhatsApp Dispatch Slip ke liye koi Demand open karein.');
          } else {
            const slip = buildWhatsAppDispatchSlip({
              matrix: currentMatrix,
              meta: getDemandMetaEntry(demandMeta, currentMatrix.demandId),
              defaultBagWeightKg,
              customFields: opsConfig.customBuilder?.customFields || [],
            });
            void copyTextToClipboard(slip, 'WhatsApp Dispatch Slip');
          }
          break;
        case 'z': {
          e.preventDefault();
          const sos = getActiveSalesOrders();
          clearCopiedSalesOrders(sos.length > 0 ? sos : undefined);
          pushToast(
            'info',
            'Copied SO Marks Reset',
            sos.length > 0
              ? `Reset SO copy highlight for active view (${sos.length} SOs).`
              : 'Cleared all Sales Order copy marks.'
          );
          break;
        }
        case '1':
          e.preventDefault();
          setActiveTab('demand_view');
          setTimeout(() => {
            window.dispatchEvent(new CustomEvent('gd-demand-action', { detail: { action: 'toggle-print-setup' } }));
          }, 60);
          break;
        case '2': {
          e.preventDefault();
          downloadUserGuidePdf(appBrandTitle);
          const safeBrand = appBrandTitle.replace(/[^a-zA-Z0-9_-]/g, '_');
          pushToast('success', 'User Guide PDF Downloaded', `Saved ${safeBrand}_Complete_User_Guide.pdf`);
          break;
        }
        case '3':
          e.preventDefault();
          toggleShowQrOnDemands();
          break;
        case '4':
          e.preventDefault();
          setActiveTab('demand_view');
          setTimeout(() => {
            window.dispatchEvent(new CustomEvent('gd-demand-action', { detail: { action: 'toggle-add-party' } }));
          }, 60);
          break;
        case '5':
          e.preventDefault();
          setManualModalState({
            open: true,
            mode:
              currentMatrix && !currentMatrix.isMultiDemand && !isDemandIdLocked(currentMatrix.demandId)
                ? 'append'
                : 'create',
          });
          break;
        case '6':
          e.preventDefault();
          setActiveTab('demand_view');
          setTimeout(() => {
            window.dispatchEvent(new CustomEvent('gd-demand-action', { detail: { action: 'toggle-change-gaadi' } }));
          }, 60);
          break;
        case '7':
          e.preventDefault();
          setActiveTab('demand_view');
          setTimeout(() => {
            window.dispatchEvent(new CustomEvent('gd-demand-action', { detail: { action: 'toggle-gate-pass' } }));
          }, 60);
          break;
        case '8':
          e.preventDefault();
          if (!currentMatrix) {
            pushToast('info', 'No Active Demand', 'Excel TSV copy karne ke liye Demand open karein.');
          } else {
            setActiveTab('demand_view');
            setTimeout(() => {
              window.dispatchEvent(new CustomEvent('gd-demand-action', { detail: { action: 'copy-matrix-tsv' } }));
            }, 60);
          }
          break;
        case '9':
          e.preventDefault();
          if (!currentMatrix) {
            pushToast('info', 'No Active Demand', 'Party Dispatch Update copy karne ke liye Demand open karein.');
          } else {
            setActiveTab('demand_view');
            setTimeout(() => {
              window.dispatchEvent(new CustomEvent('gd-demand-action', { detail: { action: 'copy-party-update' } }));
            }, 60);
          }
          break;
        case '0': {
          e.preventDefault();
          if (archive.length === 0) {
            pushToast('info', 'No Archived Demands', 'Monthly MIS export ke liye kam se kam ek demand banayein.');
          } else {
            const mis = buildMonthlyMisSummary({
              archive,
              cleanedData,
              demandMeta,
              vehicleDirectory: opsConfig.vehicleDirectory,
              monthKey: 'ALL',
              defaultBagWeightKg,
            });
            void exportMonthlyMisExcel(mis);
            pushToast(
              'success',
              'Monthly MIS Exported (.xlsx)',
              `Downloaded complete MIS (${mis.totalDemands} trips · ${mis.totalPlannedMt.toFixed(2)} MT · ${mis.transporters.length} transporters).`
            );
          }
          break;
        }
        case 'backspace':
          e.preventDefault();
          handleClearQuickInput();
          break;
        default:
          break;
      }
      return;
    }

    if (!e.altKey || e.ctrlKey || e.metaKey || e.shiftKey) return;

    switch (key) {
      case 'g':
        e.preventDefault();
        handleGenerateDemand();
        break;
      case 's':
        e.preventDefault();
        handleSaveEditedDemand();
        break;
      case 'p':
        e.preventDefault();
        setShowPreviewModal(true);
        break;
      case 'l':
        e.preventDefault();
        handleExportSapPunch();
        break;
      case 'b':
        e.preventDefault();
        setShowBackupModal(true);
        break;
      case 'd':
        e.preventDefault();
        handleDeductArchived();
        break;
      case 'backspace':
        e.preventDefault();
        setDeleteDefaultId(
          currentMatrix && !currentMatrix.isMultiDemand ? currentMatrix.demandId : ''
        );
        break;
      case 'y':
        e.preventDefault();
        setActiveTab('daily_summary');
        break;
      case 'o':
        e.preventDefault();
        setMarkObdDefaultId(
          currentMatrix && !currentMatrix.isMultiDemand ? currentMatrix.demandId : ''
        );
        break;
      case 'r':
        e.preventDefault();
        setActiveTab('remaining_balance');
        break;
      case 'i':
        e.preventDefault();
        fileInputRef.current?.click();
        break;
      case 'a':
        e.preventDefault();
        handleApplyAllAndSync();
        break;
      case 'm':
        e.preventDefault();
        setManualModalState({ open: true, mode: 'create' });
        break;
      case 'u':
        e.preventDefault();
        setActiveTab('route_planner');
        break;
      case 'x':
        e.preventDefault();
        setShowManualExcelModal(true);
        break;
      case 'w':
        e.preventDefault();
        setShowWhatsAppParserModal(true);
        break;
      case 'v':
        e.preventDefault();
        setShowSapBillingModal(true);
        break;
      case 'q':
        e.preventDefault();
        if (currentMatrix && !currentMatrix.isMultiDemand) {
          setQrModalMatrix(null);
          setShowDemandQrModal(true);
        } else {
          setShowQrScannerModal(true);
        }
        break;
      case 't':
        e.preventDefault();
        if (currentMatrix) setShowA5ChallanModal(true);
        else pushToast('info', 'No Active Demand', 'Pehle koi Demand open karein.');
        break;
      case 'f':
        e.preventDefault();
        if (currentMatrix) setShowReverseLoadingModal(true);
        else pushToast('info', 'No Active Demand', 'Pehle koi Demand open karein.');
        break;
      case 'j':
        e.preventDefault();
        setShowUserGuideModal((prev) => !prev);
        break;
      case 'k':
        e.preventDefault();
        setSupervisorPinModalMode((prev) => (prev === 'manage' ? null : 'manage'));
        break;
      case 'e':
        e.preventDefault();
        void handleExportWorkbookSafe();
        break;
      case 'z':
        if (activeTabRef.current === 'demand_view') {
          e.preventDefault();
          handleUndoMatrixEdit();
        }
        break;
      case 'n': {
        e.preventDefault();
        const sos = getActiveSalesOrders();
        if (sos.length === 0) {
          pushToast('info', 'No Sales Orders', 'Current view has no Sales Orders to copy.');
          break;
        }
        const nextSo = getNextUncopiedFromStorage(sos);
        if (!nextSo) {
          pushToast(
            'success',
            'All SOs Already Copied',
            `Saare ${sos.length} Sales Order copy ho chuke hain. Reset karne ke liye Alt+Shift+Z dabayein.`
          );
          break;
        }
        markSalesOrderCopied(nextSo);
        void copyTextToClipboard(nextSo, 'Next Sales Order');
        break;
      }
      case 'c': {
        e.preventDefault();
        const sos = getActiveSalesOrders();
        if (sos.length === 0) {
          pushToast('info', 'No Sales Orders', 'Current view has no Sales Orders to copy.');
          break;
        }
        markSalesOrdersCopied(sos);
        void copyTextToClipboard(sos.join('\n'), `All Sales Orders (${sos.length})`);
        break;
      }
      case '1':
        e.preventDefault();
        setActiveTab('quick_input');
        break;
      case '2':
        e.preventDefault();
        setActiveTab('route_planner');
        break;
      case '3':
        e.preventDefault();
        setActiveTab('fg_pipeline');
        break;
      case '4':
        e.preventDefault();
        setActiveTab('demand_view');
        break;
      case '5':
        e.preventDefault();
        setActiveTab('row_wise');
        break;
      case '6':
        e.preventDefault();
        setActiveTab('sap_punch');
        break;
      case '7':
        e.preventDefault();
        setActiveTab('demand_archive');
        break;
      case '8':
        e.preventDefault();
        setActiveTab('cleaned_data');
        break;
      case '9':
        e.preventDefault();
        setActiveTab('loading_floor');
        break;
      case '0':
        e.preventDefault();
        setActiveTab('freight_ledger');
        break;
      case '/':
        e.preventDefault();
        setActiveTab('demand_view');
        setTimeout(() => {
          window.dispatchEvent(new CustomEvent('gd-demand-action', { detail: { action: 'toggle-tools-collapsed' } }));
        }, 60);
        break;
      default:
        break;
    }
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
        if (navCounts.activeYardCount > 0 && navCounts.waitingGateCount > 0) {
          return `${navCounts.activeYardCount} · Q${navCounts.waitingGateCount}`;
        }
        if (navCounts.waitingGateCount > 0) return `Q${navCounts.waitingGateCount}`;
        return navCounts.activeYardCount > 0 ? String(navCounts.activeYardCount) : null;
      case 'loading_sequence':
      case 'freight_ledger':
      case 'demand_archive':
        return navCounts.distinctDemands > 0 ? String(navCounts.distinctDemands) : null;
      case 'master_sheet': {
        const totalMasters =
          opsConfig.vehicleDirectory.length + (opsConfig.partyRouteMaster?.length || 0);
        return totalMasters > 0 ? String(totalMasters) : null;
      }
      case 'self_builder': {
        const cb = opsConfig.customBuilder;
        const count =
          (cb?.customFields.length || 0) +
          (cb?.customRules.length || 0) +
          (cb?.customTemplates.length || 0) +
          (cb?.customReports.length || 0);
        return count > 0 ? String(count) : null;
      }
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

  const hasActiveSupervisorPin = /^\d{4,6}$/.test((opsConfig.supervisorPin || '').trim());

  if (isCheckingQrUrl) {
    return (
      <div className="min-h-screen bg-slate-100 flex items-center justify-center p-4">
        <div className="bg-white border border-slate-200 rounded-xl shadow-lg px-6 py-8 max-w-sm w-full text-center space-y-2">
          <QrCode className="w-8 h-8 text-blue-700 mx-auto" />
          <div className="text-sm font-bold text-slate-900">
            {appBrandTitle} · Preparing Demand QR
          </div>
          <div className="text-xs text-slate-500">
            Demand file decode ho rahi hai… portal background open nahi hoga.
          </div>
        </div>
      </div>
    );
  }

  if (!isFileProtocolApp && !qrStandaloneMode && !qrUrlError && (!authInitialized || !authPolicyLoaded)) {
    return (
      <div className="min-h-screen bg-slate-950 flex items-center justify-center p-4">
        <div className="bg-white border border-slate-200 rounded-xl shadow-2xl px-6 py-8 max-w-sm w-full text-center space-y-2.5">
          <KeyRound className="w-8 h-8 text-blue-700 mx-auto animate-pulse" />
          <div className="text-sm font-bold text-slate-900">
            {appBrandTitle} · Verifying Access
          </div>
          <div className="text-xs text-slate-500">
            Security policy aur user session check ho raha hai…
          </div>
        </div>
      </div>
    );
  }

  if (qrStandaloneMode && qrUrlError && !qrScannedDemand) {
    return (
      <div className="min-h-screen bg-slate-100 flex items-center justify-center p-4">
        <div className="bg-white border border-red-200 rounded-xl shadow-xl max-w-md w-full overflow-hidden">
          <div className="bg-red-700 px-5 py-4 text-white flex items-center gap-2.5">
            <AlertTriangle className="w-5 h-5 text-red-100 shrink-0" />
            <div>
              <div className="text-sm font-bold">Invalid or Incomplete Demand QR</div>
              <div className="text-[11px] text-red-100">
                Portal background blocked (Isolated QR Mode)
              </div>
            </div>
          </div>
          <div className="p-5 space-y-4 text-xs text-slate-700">
            <p className="leading-relaxed">{qrUrlError}</p>
            <div className="flex flex-wrap items-center gap-2">
              <button
                type="button"
                onClick={() => setShowQrScannerModal(true)}
                className="w-full inline-flex items-center justify-center gap-1.5 px-3.5 py-2.5 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-md"
              >
                <ScanLine className="w-4 h-4" />
                Scan Another QR
              </button>
            </div>
          </div>
        </div>
        {showQrScannerModal && (
          <QrScannerModal
            open={showQrScannerModal}
            onClose={() => setShowQrScannerModal(false)}
            onDecoded={(decoded) => {
              setShowQrScannerModal(false);
              setQrUrlError(null);
              setQrAutoDownloaded(false);
              setQrScannedDemand(decoded);
            }}
          />
        )}
      </div>
    );
  }

  if (qrScannedDemand && qrStandaloneMode) {
    return (
      <>
        <QrScannedLandingModal
          standalone={true}
          decoded={qrScannedDemand}
          autoTriggered={qrAutoDownloaded}
          defaultBagWeightKg={defaultBagWeightKg}
          brandName={appBrandTitle}
          branding={activeBranding}
          currentDockStage={getDemandMetaEntry(demandMeta, qrScannedDemand.matrix.demandId)?.dockStage}
          onUpdateDockStage={(demandId, stage) => {
            handleUpdateLogisticsMeta(demandId, {
              dockStage: stage,
              stageUpdatedAt: new Date().toISOString(),
            });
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
          onDownloadPdf={() => {
            downloadDemandPdf(qrScannedDemand.matrix, {
              obdNo: qrScannedDemand.obdNo,
              meta: qrScannedDemand.logisticsMeta,
              defaultBagWeightKg,
              branding: activeBranding,
            });
          }}
          onDismiss={() => {
            // Standalone QR card stays on Demand view only
          }}
        />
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
      </>
    );
  }

  return (
    <div className="min-h-screen w-full max-w-full overflow-x-clip flex gd-app-shell">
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
      {sidebarOpen && !focusMode && (
        <div
          className="fixed inset-0 z-40 bg-slate-900/40 lg:hidden no-print"
          onClick={() => setSidebarOpen(false)}
        />
      )}

      {/* Floating Exit Focus Mode Pill */}
      {focusMode && (
        <button
          type="button"
          onClick={() => setFocusMode(false)}
          title="Exit Focus Mode (Esc)"
          className="no-print fixed top-3 right-3 z-50 inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-white bg-slate-900/95 hover:bg-slate-800 border border-slate-700 rounded-full shadow-lg transition-all"
        >
          <Minimize2 className="w-3.5 h-3.5 text-amber-400" />
          <span>Exit Focus Mode</span>
          <kbd className="px-1 text-[9px] font-mono-num bg-slate-800 border border-slate-600 rounded">
            Esc
          </kbd>
        </button>
      )}

      {/* Left Sidebar Navigation (Resizable 190–340px / Mini 68px, Actual = 248px) */}
      {!focusMode && (
      <aside
        className={`no-print gd-sidebar fixed lg:sticky top-0 left-0 z-40 h-screen w-[248px] shrink-0 bg-slate-900 text-slate-200 flex flex-col border-r border-slate-800 transition-transform duration-150 ${
          sidebarOpen ? 'translate-x-0' : '-translate-x-full lg:translate-x-0'
        }`}
      >
        {/* Desktop Right-Edge Drag Resize Handle (Double-click = 248px Actual Size) */}
        <div
          role="separator"
          aria-orientation="vertical"
          onMouseDown={startSidebarResizeDrag}
          onDoubleClick={() =>
            handleChangeDisplaySize({
              ...displaySize,
              sidebarCollapsed: false,
              sidebarWidthPx: 248,
            })
          }
          title="Drag to resize Sidebar (190–340px) · Double-click = 248px Actual Size"
          className="hidden lg:block absolute top-0 right-0 bottom-0 w-1.5 cursor-col-resize hover:bg-blue-500/45 active:bg-blue-500/70 transition-colors z-50"
        />

        <div
          className={`h-14 flex items-center justify-between border-b border-slate-800 gd-sidebar-divider shrink-0 ${
            displaySize.sidebarCollapsed ? 'px-5 lg:px-2 lg:justify-center' : 'px-4'
          }`}
        >
          <button
            type="button"
            onClick={() => {
              setActiveTab('quick_input');
              setSidebarOpen(false);
            }}
            className={`text-base font-bold tracking-tight text-white font-display whitespace-nowrap shrink-0 ${
              displaySize.sidebarCollapsed ? 'lg:hidden' : ''
            }`}
          >
            {appBrandTitle}
          </button>
          <div className="flex items-center gap-1 shrink-0">
            <button
              type="button"
              onClick={() =>
                handleChangeDisplaySize({
                  ...displaySize,
                  sidebarCollapsed: !displaySize.sidebarCollapsed,
                })
              }
              title={
                displaySize.sidebarCollapsed
                  ? 'Expand Full Sidebar'
                  : 'Collapse Sidebar to Mini Icons Only'
              }
              aria-label="Toggle mini sidebar"
              className="hidden lg:inline-flex p-1.5 text-slate-400 hover:text-white hover:bg-slate-800 rounded transition-colors"
            >
              {displaySize.sidebarCollapsed ? (
                <PanelLeftOpen className="w-4 h-4" />
              ) : (
                <PanelLeftClose className="w-4 h-4" />
              )}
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
        </div>

        <nav className={`flex-1 overflow-y-auto py-3 space-y-1 ${displaySize.sidebarCollapsed ? 'px-3 lg:px-2' : 'px-3'}`}>
          <div className={`px-1.5 pb-2 space-y-1.5 ${displaySize.sidebarCollapsed ? 'lg:hidden' : ''}`}>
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

          <div
            className={`px-2.5 pb-1 text-[11px] font-medium text-slate-400 ${
              displaySize.sidebarCollapsed ? 'lg:hidden' : ''
            }`}
          >
            Workbook Sheets
          </div>
          {SHEET_NAV_ITEMS.filter((item) => {
            if (showAllDeskTabs) return true;
            const allowed = DESK_MODE_TABS[deskMode];
            return !allowed || allowed.includes(item.id);
          }).map((item) => {
            const Icon = item.icon;
            const isActive = activeTab === item.id;
            const isPinned = pinnedTabs.includes(item.id);
            const countLabel = getTabCountLabel(item.id);
            return (
              <div key={item.id} className="group flex items-center gap-0.5">
                <button
                  type="button"
                  title={`${item.label} [${item.shortcut}]${countLabel ? ` (${countLabel})` : ''}`}
                  onClick={() => {
                    setActiveTab(item.id);
                    setSidebarOpen(false);
                  }}
                  className={`flex-1 min-w-0 py-2 rounded-md flex items-center justify-between gap-1.5 text-xs font-medium transition-colors whitespace-nowrap ${
                    displaySize.sidebarCollapsed ? 'px-2.5 lg:px-2 lg:justify-center' : 'px-2.5'
                  } ${
                    isActive
                      ? 'gd-sidebar-item-active bg-slate-800 text-white'
                      : 'gd-sidebar-item text-slate-300 hover:bg-slate-800/60 hover:text-white'
                  }`}
                >
                  <span className="flex items-center gap-2 min-w-0">
                    <span
                      className="w-2 h-2 rounded-[2px] shrink-0"
                      style={{ backgroundColor: SHEET_TAB_COLORS[item.id] }}
                    />
                    <Icon className="w-3.5 h-3.5 shrink-0 text-slate-400" />
                    <span className={`truncate ${displaySize.sidebarCollapsed ? 'lg:hidden' : ''}`}>
                      {item.label}
                    </span>
                  </span>
                  <span
                    className={`flex items-center gap-1 shrink-0 ${
                      displaySize.sidebarCollapsed ? 'lg:hidden' : ''
                    }`}
                  >
                    {countLabel && (
                      <span className="font-mono-num text-[10px] text-slate-300">
                        {countLabel}
                      </span>
                    )}
                    <kbd className="font-mono-num text-[9px] px-1 py-0.2 rounded bg-slate-950/60 text-slate-400 border border-slate-700/70">
                      {item.shortcut}
                    </kbd>
                  </span>
                </button>
                {!displaySize.sidebarCollapsed && (
                  <button
                    type="button"
                    onClick={() => handleTogglePinTab(item.id)}
                    title={isPinned ? 'Unpin from Top Quick-Pin Bar' : 'Pin to Top Quick-Pin Bar'}
                    aria-label={isPinned ? `Unpin ${item.label}` : `Pin ${item.label}`}
                    className={`p-1 rounded transition-opacity shrink-0 ${
                      isPinned
                        ? 'text-amber-400 opacity-100 hover:bg-slate-800'
                        : 'text-slate-500 opacity-0 group-hover:opacity-100 hover:text-amber-300 hover:bg-slate-800'
                    }`}
                  >
                    <Pin className="w-3 h-3" />
                  </button>
                )}
              </div>
            );
          })}
        </nav>

        {/* Sidebar Bottom Utilities */}
        <div
          className={`border-t border-slate-800 gd-sidebar-divider space-y-1.5 ${
            displaySize.sidebarCollapsed ? 'p-3 lg:p-2' : 'p-3'
          }`}
        >
          <button
            type="button"
            title="Quick Search [Ctrl+K]"
            onClick={() => {
              setShowGlobalSearch(true);
              setSidebarOpen(false);
            }}
            className={`w-full py-2 text-xs font-medium text-slate-200 hover:text-white bg-slate-800/70 hover:bg-slate-800 rounded-md flex items-center justify-between transition-colors whitespace-nowrap ${
              displaySize.sidebarCollapsed ? 'px-3 lg:px-2 lg:justify-center' : 'px-3'
            }`}
          >
            <span className="flex items-center gap-2">
              <Search className="w-3.5 h-3.5 text-slate-400 shrink-0" />
              <span className={displaySize.sidebarCollapsed ? 'lg:hidden' : ''}>Quick Search</span>
            </span>
            <span
              className={`font-mono-num text-[10px] text-slate-400 ${
                displaySize.sidebarCollapsed ? 'lg:hidden' : ''
              }`}
            >
              Ctrl+K
            </span>
          </button>

          <button
            type="button"
            onClick={() => {
              setAuthModalTab(firebaseUser ? 'profile' : 'login');
              setShowAuthModal(true);
              setSidebarOpen(false);
            }}
            title="User Login, New User, Reset/Forgot Password"
            className={`w-full py-2 text-xs font-semibold rounded-md flex items-center justify-between transition-colors whitespace-nowrap ${
              displaySize.sidebarCollapsed ? 'px-3 lg:px-2 lg:justify-center' : 'px-3'
            } ${
              firebaseUser
                ? firebaseUser.emailVerified
                  ? 'bg-blue-950/60 text-blue-200 hover:bg-blue-900/60 border border-blue-800/50'
                  : 'bg-amber-950/60 text-amber-200 hover:bg-amber-900/60 border border-amber-800/50'
                : 'text-slate-200 hover:text-white bg-slate-800/70 hover:bg-slate-800'
            }`}
          >
            <span className="flex items-center gap-2 truncate">
              {firebaseUser ? (
                <UserCheck className="w-3.5 h-3.5 shrink-0" />
              ) : (
                <KeyRound className="w-3.5 h-3.5 text-sky-300 shrink-0" />
              )}
              <span className={`truncate ${displaySize.sidebarCollapsed ? 'lg:hidden' : ''}`}>
                {firebaseUser
                  ? firebaseUser.displayName || firebaseUser.email || 'Account'
                  : 'User Login / Reset Pwd'}
              </span>
            </span>
            <span
              className={`font-mono-num text-[9px] shrink-0 ${
                displaySize.sidebarCollapsed ? 'lg:hidden' : ''
              }`}
            >
              {firebaseUser
                ? isCurrentUserAdmin
                  ? 'ADMIN'
                  : (userProfile?.role || 'USER').toUpperCase()
                : 'SIGN IN'}
            </span>
          </button>

          <button
            type="button"
            onClick={() => {
              setShowAdminModal(true);
              setSidebarOpen(false);
            }}
            title="Admin Console, User Roles & App Health Check"
            className={`w-full py-2 text-xs font-semibold rounded-md flex items-center justify-between transition-colors whitespace-nowrap ${
              displaySize.sidebarCollapsed ? 'px-3 lg:px-2 lg:justify-center' : 'px-3'
            } ${
              isCurrentUserAdmin
                ? 'bg-purple-950/65 text-purple-200 hover:bg-purple-900/70 border border-purple-700/60'
                : 'text-purple-200/90 hover:text-white hover:bg-slate-800 border border-slate-700/60'
            }`}
          >
            <span className="flex items-center gap-2 truncate">
              <ShieldAlert className="w-3.5 h-3.5 text-purple-300 shrink-0" />
              <span className={`truncate ${displaySize.sidebarCollapsed ? 'lg:hidden' : ''}`}>
                Admin &amp; Health Check
              </span>
            </span>
            <span
              className={`font-mono-num text-[10px] text-purple-300 shrink-0 ${
                displaySize.sidebarCollapsed ? 'lg:hidden' : ''
              }`}
            >
              {isCurrentUserAdmin ? 'ADMIN' : 'CHECK'}
            </span>
          </button>

          <button
            type="button"
            onClick={() => {
              setShowCloudModal(true);
              setSidebarOpen(false);
            }}
            title="Multi-PC Cloud Sync [Alt+Shift+C]"
            className={`w-full py-2 text-xs font-semibold rounded-md flex items-center justify-between transition-colors whitespace-nowrap ${
              displaySize.sidebarCollapsed ? 'px-3 lg:px-2 lg:justify-center' : 'px-3'
            } ${
              firebaseUser && cloudWorkspace
                ? 'bg-emerald-950/60 text-emerald-300 hover:bg-emerald-900/60'
                : 'text-sky-300 hover:text-sky-200 hover:bg-slate-800'
            }`}
          >
            <span className="flex items-center gap-2 truncate">
              <Cloud className="w-3.5 h-3.5 shrink-0" />
              <span className={`truncate ${displaySize.sidebarCollapsed ? 'lg:hidden' : ''}`}>
                {firebaseUser && cloudWorkspace ? 'Cloud Sync (Live)' : 'Multi-PC Cloud Sync'}
              </span>
            </span>
            {cloudWorkspace?.joinCode ? (
              <span
                className={`font-mono-num text-[10px] text-emerald-400 shrink-0 ${
                  displaySize.sidebarCollapsed ? 'lg:hidden' : ''
                }`}
              >
                {cloudWorkspace.joinCode}
              </span>
            ) : (
              <span
                className={`font-mono-num text-[10px] text-slate-400 shrink-0 ${
                  displaySize.sidebarCollapsed ? 'lg:hidden' : ''
                }`}
              >
                Alt+⇧+C
              </span>
            )}
          </button>

          <button
            type="button"
            onClick={() => {
              setShowBackupModal(true);
              setSidebarOpen(false);
            }}
            title="Archive Backups [Alt+B]"
            className={`w-full py-2 text-xs font-medium text-slate-300 hover:text-white hover:bg-slate-800 rounded-md flex items-center justify-between transition-colors whitespace-nowrap ${
              displaySize.sidebarCollapsed ? 'px-3 lg:px-2 lg:justify-center' : 'px-3'
            }`}
          >
            <span className="flex items-center gap-2">
              <DatabaseBackup className="w-3.5 h-3.5 text-slate-400 shrink-0" />
              <span className={displaySize.sidebarCollapsed ? 'lg:hidden' : ''}>Archive Backups</span>
            </span>
            <span
              className={`font-mono-num text-[11px] text-slate-400 ${
                displaySize.sidebarCollapsed ? 'lg:hidden' : ''
              }`}
            >
              {backups.length}
            </span>
          </button>

          <button
            type="button"
            onClick={() => {
              setShowDeliveryBillingModal(true);
              setSidebarOpen(false);
            }}
            title="Delivery Challan (Rule 55) & Billing Invoice Studio"
            className={`w-full py-2 text-xs font-semibold text-blue-200 hover:text-white hover:bg-slate-800 rounded-md flex items-center gap-2 transition-colors whitespace-nowrap ${
              displaySize.sidebarCollapsed ? 'px-3 lg:px-2 lg:justify-center' : 'px-3'
            }`}
          >
            <Receipt className="w-3.5 h-3.5 text-blue-300 shrink-0" />
            <span className={`truncate ${displaySize.sidebarCollapsed ? 'lg:hidden' : ''}`}>
              Challan &amp; Billing Doc
            </span>
          </button>

          <button
            type="button"
            onClick={() => {
              setShowBrandStampModal(true);
              setSidebarOpen(false);
            }}
            title="Rename App, Firm Profile, Digital Stamp & Signature"
            className={`w-full py-2 text-xs font-semibold text-indigo-200 hover:text-white hover:bg-slate-800 rounded-md flex items-center gap-2 transition-colors whitespace-nowrap ${
              displaySize.sidebarCollapsed ? 'px-3 lg:px-2 lg:justify-center' : 'px-3'
            }`}
          >
            <Stamp className="w-3.5 h-3.5 text-indigo-300 shrink-0" />
            <span className={`truncate ${displaySize.sidebarCollapsed ? 'lg:hidden' : ''}`}>
              Brand, Stamp &amp; Sign
            </span>
          </button>

          <button
            type="button"
            onClick={() => {
              setShowEodWizard(true);
              setSidebarOpen(false);
            }}
            title="EOD Closing Wizard [Alt+Shift+W]"
            className={`w-full py-2 text-xs font-semibold text-emerald-300 hover:text-emerald-200 hover:bg-slate-800 rounded-md flex items-center justify-between gap-2 transition-colors whitespace-nowrap ${
              displaySize.sidebarCollapsed ? 'px-3 lg:px-2 lg:justify-center' : 'px-3'
            }`}
          >
            <span className="flex items-center gap-2 truncate">
              <CheckCircle2 className="w-3.5 h-3.5 shrink-0" />
              <span className={`truncate ${displaySize.sidebarCollapsed ? 'lg:hidden' : ''}`}>
                EOD Closing Wizard
              </span>
            </span>
            <span
              className={`font-mono-num text-[10px] text-emerald-400/80 shrink-0 ${
                displaySize.sidebarCollapsed ? 'lg:hidden' : ''
              }`}
            >
              Alt+⇧+W
            </span>
          </button>

          <button
            type="button"
            onClick={() => {
              handleApplyAllAndSync();
              setSidebarOpen(false);
            }}
            title="Apply All & Sync [Alt+A]"
            className={`w-full py-2 text-xs font-medium text-slate-300 hover:text-white hover:bg-slate-800 rounded-md flex items-center justify-between gap-2 transition-colors whitespace-nowrap ${
              displaySize.sidebarCollapsed ? 'px-3 lg:px-2 lg:justify-center' : 'px-3'
            }`}
          >
            <span className="flex items-center gap-2 truncate">
              <RefreshCw className="w-3.5 h-3.5 text-slate-400 shrink-0" />
              <span className={`truncate ${displaySize.sidebarCollapsed ? 'lg:hidden' : ''}`}>
                Apply All &amp; Sync
              </span>
            </span>
            <span
              className={`font-mono-num text-[10px] text-slate-400 shrink-0 ${
                displaySize.sidebarCollapsed ? 'lg:hidden' : ''
              }`}
            >
              Alt+A
            </span>
          </button>

          <button
            type="button"
            onClick={() => {
              setShowExcelMacroModal(true);
              setSidebarOpen(false);
            }}
            title="Excel + VBA Macro Kit [Alt+Shift+V]"
            className={`w-full py-2 text-xs font-semibold text-teal-300 hover:text-teal-200 hover:bg-slate-800 rounded-md flex items-center justify-between gap-2 transition-colors whitespace-nowrap ${
              displaySize.sidebarCollapsed ? 'px-3 lg:px-2 lg:justify-center' : 'px-3'
            }`}
          >
            <span className="flex items-center gap-2 truncate">
              <Code2 className="w-3.5 h-3.5 shrink-0" />
              <span className={`truncate ${displaySize.sidebarCollapsed ? 'lg:hidden' : ''}`}>
                Excel + VBA Macro Kit
              </span>
            </span>
            <span
              className={`font-mono-num text-[10px] text-teal-400/80 shrink-0 ${
                displaySize.sidebarCollapsed ? 'lg:hidden' : ''
              }`}
            >
              Alt+⇧+V
            </span>
          </button>

          <button
            type="button"
            onClick={handleExportWorkbookSafe}
            title="Export Full Workbook [Alt+E]"
            className={`w-full py-2 text-xs font-medium text-emerald-300 hover:text-emerald-200 hover:bg-slate-800 rounded-md flex items-center justify-between gap-2 transition-colors whitespace-nowrap ${
              displaySize.sidebarCollapsed ? 'px-3 lg:px-2 lg:justify-center' : 'px-3'
            }`}
          >
            <span className="flex items-center gap-2 truncate">
              <FileSpreadsheet className="w-3.5 h-3.5 shrink-0" />
              <span className={`truncate ${displaySize.sidebarCollapsed ? 'lg:hidden' : ''}`}>
                Export Workbook (.xlsx)
              </span>
            </span>
            <span
              className={`font-mono-num text-[10px] text-emerald-400/80 shrink-0 ${
                displaySize.sidebarCollapsed ? 'lg:hidden' : ''
              }`}
            >
              Alt+E
            </span>
          </button>

          <button
            type="button"
            title="User Guide & PDF [Alt+J]"
            onClick={() => {
              setShowUserGuideModal(true);
              setSidebarOpen(false);
            }}
            className={`w-full py-2 text-xs font-semibold text-amber-200 hover:text-white bg-amber-950/40 hover:bg-amber-900/60 border border-amber-800/40 rounded-md flex items-center justify-between transition-colors whitespace-nowrap ${
              displaySize.sidebarCollapsed ? 'px-3 lg:px-2 lg:justify-center' : 'px-3'
            }`}
          >
            <span className="flex items-center gap-2 truncate">
              <BookOpen className="w-3.5 h-3.5 text-amber-300 shrink-0" />
              <span className={`truncate ${displaySize.sidebarCollapsed ? 'lg:hidden' : ''}`}>
                User Guide &amp; PDF
              </span>
            </span>
            <span
              className={`font-mono-num text-[10px] text-amber-300 shrink-0 ${
                displaySize.sidebarCollapsed ? 'lg:hidden' : ''
              }`}
            >
              Alt+J
            </span>
          </button>

          <button
            type="button"
            title="Offline HTML, Windows Portable Launcher & .exe Builder Kit [Ctrl+Alt+O for quick HTML]"
            onClick={() => {
              setSidebarOpen(false);
              setShowOfflinePortableModal(true);
            }}
            className={`w-full py-2 text-xs font-semibold text-sky-200 hover:text-white bg-sky-950/45 hover:bg-sky-900/65 border border-sky-800/45 rounded-md flex items-center justify-between transition-colors whitespace-nowrap ${
              displaySize.sidebarCollapsed ? 'px-3 lg:px-2 lg:justify-center' : 'px-3'
            }`}
          >
            <span className="flex items-center gap-2 truncate">
              <FileCode2 className="w-3.5 h-3.5 text-sky-300 shrink-0" />
              <span className={`truncate ${displaySize.sidebarCollapsed ? 'lg:hidden' : ''}`}>
                Offline / Win Portable / .exe
              </span>
            </span>
            <span
              className={`font-mono-num text-[10px] text-sky-300 shrink-0 ${
                displaySize.sidebarCollapsed ? 'lg:hidden' : ''
              }`}
            >
              Ctrl+Alt+O
            </span>
          </button>

          <button
            type="button"
            title="SAP Fiori PC Watch Folder Auto-Sync"
            onClick={() => {
              setSidebarOpen(false);
              setShowWatchFolderModal(true);
            }}
            className={`w-full py-2 text-xs font-semibold rounded-md flex items-center justify-between transition-colors whitespace-nowrap ${
              displaySize.sidebarCollapsed ? 'px-3 lg:px-2 lg:justify-center' : 'px-3'
            } ${
              watchActive
                ? 'bg-emerald-950/70 text-emerald-200 hover:bg-emerald-900/70 border border-emerald-700/60'
                : 'text-emerald-200/90 hover:text-white bg-slate-900/40 hover:bg-slate-800 border border-slate-700/60'
            }`}
          >
            <span className="flex items-center gap-2 truncate">
              <FolderSync
                className={`w-3.5 h-3.5 text-emerald-300 shrink-0 ${
                  watchActive ? 'animate-spin' : ''
                }`}
              />
              <span className={`truncate ${displaySize.sidebarCollapsed ? 'lg:hidden' : ''}`}>
                SAP Watch Folder
              </span>
            </span>
            <span
              className={`font-mono-num text-[10px] shrink-0 ${
                watchActive
                  ? 'text-emerald-300 font-bold'
                  : watchNeedsPermissionResume && watchConfig.folderLabel
                  ? 'text-amber-300 font-bold'
                  : 'text-slate-400'
              } ${displaySize.sidebarCollapsed ? 'lg:hidden' : ''}`}
            >
              {watchActive
                ? 'LIVE'
                : watchNeedsPermissionResume && watchConfig.folderLabel
                ? 'RESUME'
                : 'OFF'}
            </span>
          </button>

          <button
            type="button"
            onClick={() => {
              setSupervisorPinModalMode('manage');
              setSidebarOpen(false);
            }}
            title="Supervisor 4-Digit PIN Guard [Alt+K]"
            className={`w-full py-2 text-xs font-semibold rounded-md flex items-center justify-between transition-colors whitespace-nowrap ${
              displaySize.sidebarCollapsed ? 'px-3 lg:px-2 lg:justify-center' : 'px-3'
            } ${
              hasActiveSupervisorPin
                ? 'bg-emerald-950/60 text-emerald-300 hover:bg-emerald-900/60 border border-emerald-800/50'
                : 'text-slate-300 hover:text-white hover:bg-slate-800'
            }`}
          >
            <span className="flex items-center gap-2 truncate">
              <ShieldCheck className="w-3.5 h-3.5 shrink-0" />
              <span className={`truncate ${displaySize.sidebarCollapsed ? 'lg:hidden' : ''}`}>
                Supervisor PIN Guard
              </span>
            </span>
            <span
              className={`font-mono-num text-[10px] shrink-0 ${
                displaySize.sidebarCollapsed ? 'lg:hidden' : ''
              }`}
            >
              {hasActiveSupervisorPin ? 'ON' : 'OFF'} · Alt+K
            </span>
          </button>

          <button
            type="button"
            onClick={() => {
              setShowThemeModal(true);
              setSidebarOpen(false);
            }}
            title="Themes, Display & Size Control [Alt+Shift+T]"
            className={`w-full py-2 text-xs font-medium text-slate-200 hover:text-white gd-sidebar-item rounded-md flex items-center justify-between transition-colors whitespace-nowrap ${
              displaySize.sidebarCollapsed ? 'px-3 lg:px-2 lg:justify-center' : 'px-3'
            }`}
          >
            <span className="flex items-center gap-2 truncate">
              <Palette className="w-3.5 h-3.5 text-slate-400 shrink-0" />
              <span className={`truncate ${displaySize.sidebarCollapsed ? 'lg:hidden' : ''}`}>
                Themes &amp; Size
              </span>
            </span>
            <span
              className={`text-[10px] text-slate-400 shrink-0 ${
                displaySize.sidebarCollapsed ? 'lg:hidden' : ''
              }`}
            >
              {displaySize.uiScalePct}% · {getThemeDefinition(appThemeId).isDark ? 'Dark' : 'ERP'}
            </span>
          </button>

          {(cleanedData.length > 0 || archive.length > 0) && (
            <button
              type="button"
              title={isDemoData ? 'Remove Demo Data' : 'Reset / Clear Data'}
              onClick={() => {
                setSidebarOpen(false);
                handleRemoveDemoOrResetData();
              }}
              className={`w-full py-2 text-xs font-medium text-red-300 hover:text-red-200 hover:bg-slate-800 rounded-md flex items-center gap-2 transition-colors whitespace-nowrap ${
                displaySize.sidebarCollapsed ? 'px-3 lg:px-2 lg:justify-center' : 'px-3'
              }`}
            >
              <Trash2 className="w-3.5 h-3.5 shrink-0" />
              <span className={displaySize.sidebarCollapsed ? 'lg:hidden' : ''}>
                {isDemoData ? 'Remove Demo Data' : 'Reset / Clear Data'}
              </span>
            </button>
          )}

          <button
            type="button"
            title="Hard Reset Everything (Orders, FG, CLR-001) [Ctrl+Alt+H]"
            onClick={() => {
              setSidebarOpen(false);
              handleHardResetEverything();
            }}
            className={`w-full py-2 text-xs font-semibold text-rose-200 bg-rose-950/50 hover:bg-rose-900/70 hover:text-white border border-rose-800/60 rounded-md flex items-center justify-between gap-2 transition-colors whitespace-nowrap ${
              displaySize.sidebarCollapsed ? 'px-3 lg:px-2 lg:justify-center' : 'px-3'
            }`}
          >
            <span className="flex items-center gap-2">
              <RotateCcw className="w-3.5 h-3.5 text-rose-400 shrink-0" />
              <span className={displaySize.sidebarCollapsed ? 'lg:hidden' : ''}>
                Hard Reset (All + CLR)
              </span>
            </span>
            <span
              className={`font-mono-num text-[10px] text-rose-300 ${
                displaySize.sidebarCollapsed ? 'lg:hidden' : ''
              }`}
            >
              #{colorCounter} · Ctrl+Alt+H
            </span>
          </button>
        </div>
      </aside>
      )}

      {/* Main Content Area */}
      <div className="flex-1 min-w-0 max-w-full flex flex-col">
        {/* Top Bar: Clean 2-tier layout prevents breadcrumb / tab overlap & horizontal clipping at all widths */}
        <header className="no-print gd-header sticky top-0 z-30 w-full max-w-full bg-white border-b border-slate-200 px-3 lg:px-5 py-2 flex flex-col gap-1.5">
          {/* Tier 1: Breadcrumb + Right Action Buttons */}
          <div className="flex flex-wrap items-center justify-between gap-2 min-w-0 w-full">
            <div className="flex items-center gap-2.5 min-w-0">
              <button
                type="button"
                onClick={() => setSidebarOpen(true)}
                aria-label="Open navigation"
                className="lg:hidden p-1.5 text-slate-600 hover:text-slate-900 rounded-md hover:bg-slate-100 shrink-0"
              >
                <Menu className="w-5 h-5" />
              </button>
              <div className="flex items-center gap-1.5 text-sm min-w-0 whitespace-nowrap">
                <span className="text-slate-500 shrink-0">Operations</span>
                <span className="text-slate-300 shrink-0">/</span>
                <span className="font-semibold text-slate-900 truncate max-w-[180px] sm:max-w-[280px]">
                  {activeNavMeta.label}
                </span>
              </div>
            </div>

            <div className="flex flex-wrap items-center justify-end gap-1.5 min-w-0">
              <button
                type="button"
                onClick={() => {
                  setAuthModalTab(firebaseUser ? 'profile' : 'login');
                  setShowAuthModal(true);
                }}
                title="Current User Login, New User, Reset & Forgot Password"
                className={`inline-flex items-center gap-1 px-2 py-1.5 text-xs font-semibold border rounded-md transition-colors whitespace-nowrap shrink-0 ${
                  firebaseUser
                    ? firebaseUser.emailVerified
                      ? 'text-blue-900 bg-blue-50 border-blue-300 hover:bg-blue-100'
                      : 'text-amber-950 bg-amber-50 border-amber-300 hover:bg-amber-100'
                    : 'text-slate-700 bg-white border-slate-300 hover:bg-slate-50'
                }`}
              >
                {firebaseUser ? (
                  <UserCheck className="w-3.5 h-3.5 text-blue-700" />
                ) : (
                  <KeyRound className="w-3.5 h-3.5 text-blue-700" />
                )}
                <span className="hidden sm:inline truncate max-w-[130px]">
                  {firebaseUser
                    ? firebaseUser.displayName || firebaseUser.email || 'Account'
                    : 'Login / User'}
                </span>
                {firebaseUser && (
                  <span className="px-1 py-0.2 text-[9px] font-mono-num font-bold uppercase bg-white/80 text-blue-900 border border-blue-200 rounded">
                    {isCurrentUserAdmin
                      ? 'ADMIN'
                      : (userProfile?.role || 'USER').toUpperCase()}
                  </span>
                )}
              </button>
              <button
                type="button"
                onClick={() => setShowAdminModal(true)}
                title="Admin Console, Desk Lock & App Health Check"
                className={`inline-flex items-center gap-1 px-2 py-1.5 text-xs font-semibold border rounded-md transition-colors whitespace-nowrap shrink-0 ${
                  isCurrentUserAdmin
                    ? 'text-purple-900 bg-purple-50 border-purple-300 hover:bg-purple-100'
                    : 'text-slate-700 bg-white border-slate-300 hover:bg-slate-50'
                }`}
              >
                <ShieldAlert className="w-3.5 h-3.5 text-purple-700" />
                <span className="hidden md:inline">Admin</span>
              </button>
              <button
                type="button"
                onClick={() => setShowDeliveryBillingModal(true)}
                title="Generate Delivery Challan & Billing Invoice PDF with Stamp & Signature"
                className="inline-flex items-center gap-1 px-2 py-1.5 text-xs font-semibold text-blue-900 bg-blue-50 border border-blue-300 hover:bg-blue-100 rounded-md transition-colors whitespace-nowrap shrink-0"
              >
                <FileText className="w-3.5 h-3.5 text-blue-700" />
                <span className="hidden md:inline">Challan / Bill</span>
              </button>
              <button
                type="button"
                onClick={() => setShowBrandStampModal(true)}
                title="App Name, Firm Profile, Digital Stamp & Signature Setup"
                className="inline-flex items-center gap-1 px-2 py-1.5 text-xs font-semibold text-indigo-900 bg-indigo-50 border border-indigo-300 hover:bg-indigo-100 rounded-md transition-colors whitespace-nowrap shrink-0"
              >
                <Stamp className="w-3.5 h-3.5 text-indigo-700" />
                <span className="hidden xl:inline">Stamp / Brand</span>
              </button>
              <SoundControlsPopover />
              <OfflineIndicator />
              {watchNeedsPermissionResume && watchConfig.folderLabel && (
                <button
                  type="button"
                  onClick={() => {
                    void handleResumeBrowserWatchPermission();
                  }}
                  title={`Browser refresh ke baad "${watchConfig.folderLabel}" folder ko 1-click me dobara permission dein`}
                  className="inline-flex items-center gap-1 px-2.5 py-1.5 text-xs font-semibold text-amber-950 bg-amber-100 border border-amber-400 hover:bg-amber-200 rounded-md transition-colors whitespace-nowrap shrink-0"
                >
                  <FolderSync className="w-3.5 h-3.5 text-amber-800" />
                  <span>Resume Watch</span>
                </button>
              )}
              <button
                type="button"
                onClick={() => setShowWatchFolderModal(true)}
                title="SAP Fiori PC Watch Folder Auto-Sync"
                className={`inline-flex items-center gap-1 px-2 py-1.5 text-xs font-semibold border rounded-md transition-colors whitespace-nowrap shrink-0 ${
                  watchActive
                    ? 'text-emerald-900 bg-emerald-50 border-emerald-300 hover:bg-emerald-100'
                    : 'text-slate-700 bg-white border-slate-300 hover:bg-slate-50'
                }`}
              >
                <FolderSync
                  className={`w-3.5 h-3.5 ${
                    watchActive ? 'text-emerald-700 animate-spin' : 'text-emerald-700'
                  }`}
                />
                <span className="hidden sm:inline">
                  {watchActive ? 'Watching Folder' : 'Watch Folder'}
                </span>
              </button>
              <PWAInstallButton
                brandName={appBrandTitle}
                onDownloadOfflineHtml={(includeData) => {
                  void handleDownloadOfflineHtmlApp(includeData);
                }}
                onDownloadWindowsPortableKit={(includeData) => {
                  void handleDownloadWindowsPortableKit(includeData);
                }}
                onDownloadExeBuilderKit={(includeData) => {
                  void handleDownloadExeBuilderKit(includeData);
                }}
              />
              <button
                type="button"
                onClick={() => setShowSkippedOrdersModal(true)}
                title="Fast Skipped Orders Quick Add Drawer [Ctrl+Alt+S]"
                className="inline-flex items-center gap-1 px-2 py-1.5 text-xs font-semibold text-amber-950 bg-amber-50 border border-amber-300 hover:bg-amber-100 rounded-md transition-colors whitespace-nowrap shrink-0"
              >
                <ClipboardList className="w-3.5 h-3.5 text-amber-700" />
                <span className="hidden sm:inline">Skipped</span>
                <kbd className="hidden xl:inline px-1 py-0.2 text-[9px] font-mono-num bg-white/80 text-amber-900 border border-amber-300 rounded">
                  Ctrl+Alt+S
                </kbd>
              </button>
              <button
                type="button"
                onClick={() => setShowQrScannerModal(true)}
                title="Scan Demand QR via Camera or Image [Alt+Shift+Q]"
                className="inline-flex items-center gap-1 px-2 py-1.5 text-xs font-medium text-sky-900 bg-sky-50 border border-sky-300 hover:bg-sky-100 rounded-md transition-colors whitespace-nowrap shrink-0"
              >
                <ScanLine className="w-3.5 h-3.5 text-sky-700" />
                <span className="hidden sm:inline">Scan QR</span>
                <kbd className="hidden 2xl:inline px-1 py-0.2 text-[9px] font-mono-num bg-white/80 text-sky-900 border border-sky-300 rounded">
                  Alt+⇧+Q
                </kbd>
              </button>
              <button
                type="button"
                onClick={() => setShowUserGuideModal(true)}
                title="Open User Guide & Download Operations Manual PDF [Alt+J]"
                className="inline-flex items-center gap-1 px-2 py-1.5 text-xs font-medium text-amber-900 bg-amber-50 border border-amber-300 hover:bg-amber-100 rounded-md transition-colors whitespace-nowrap shrink-0"
              >
                <BookOpen className="w-3.5 h-3.5 text-amber-700" />
                <span className="hidden sm:inline">Guide PDF</span>
                <kbd className="hidden 2xl:inline px-1 py-0.2 text-[9px] font-mono-num bg-white/80 text-amber-900 border border-amber-300 rounded">
                  Alt+J
                </kbd>
              </button>
              <button
                type="button"
                onClick={() => setShowShortcutsModal(true)}
                title="Keyboard Shortcuts Guide (F1 / Alt+H / ?)"
                className="inline-flex items-center gap-1 px-2 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md transition-colors whitespace-nowrap shrink-0"
              >
                <Keyboard className="w-3.5 h-3.5 text-blue-700" />
                <span className="hidden sm:inline">Shortcuts</span>
                <kbd className="hidden lg:inline px-1 py-0.2 text-[9px] font-mono-num bg-slate-100 text-slate-600 border border-slate-300 rounded">
                  F1
                </kbd>
              </button>
              {undoSnapshots.length > 0 && (
                <div ref={undoPopoverRef} className="relative shrink-0">
                  <div className="inline-flex items-center">
                    <button
                      type="button"
                      onClick={() => handleRestoreUndoSnapshot(undoSnapshots[0].id)}
                      title={`1-Click Undo: ${undoSnapshots[0].label} (${undoSnapshots[0].detail})`}
                      className="inline-flex items-center gap-1 px-2 py-1.5 text-xs font-semibold text-amber-950 bg-amber-100 border border-amber-400 hover:bg-amber-200 rounded-l-md transition-colors whitespace-nowrap"
                    >
                      <Undo2 className="w-3.5 h-3.5 text-amber-800" />
                      <span className="hidden sm:inline">Undo</span>
                      <span className="font-mono-num text-[10px] px-1 bg-white/80 rounded border border-amber-300">
                        {undoSnapshots.length}
                      </span>
                    </button>
                    <button
                      type="button"
                      onClick={() => setShowUndoPopover((v) => !v)}
                      title="Recent 5 Undo History Snapshots"
                      className="inline-flex items-center px-1.5 py-1.5 text-xs font-semibold text-amber-950 bg-amber-100 border border-l-0 border-amber-400 hover:bg-amber-200 rounded-r-md transition-colors"
                    >
                      <History className="w-3.5 h-3.5 text-amber-800" />
                    </button>
                  </div>

                  {showUndoPopover && (
                    <div className="absolute right-0 mt-1.5 w-80 max-w-[92vw] bg-white border border-slate-200 rounded-lg shadow-2xl p-3 z-50 text-xs space-y-2">
                      <div className="flex items-center justify-between border-b border-slate-100 pb-1.5">
                        <span className="font-bold text-slate-900 flex items-center gap-1.5">
                          <History className="w-3.5 h-3.5 text-amber-700" />
                          Recent Safety Snapshots ({undoSnapshots.length}/5)
                        </span>
                        <button
                          type="button"
                          onClick={() => setShowUndoPopover(false)}
                          className="p-0.5 text-slate-400 hover:text-slate-700"
                        >
                          <X className="w-3.5 h-3.5" />
                        </button>
                      </div>
                      <div className="space-y-1.5 max-h-60 overflow-y-auto">
                        {undoSnapshots.map((snap) => (
                          <div
                            key={snap.id}
                            className="p-2 rounded border border-slate-200 bg-slate-50 flex items-center justify-between gap-2"
                          >
                            <div className="min-w-0">
                              <div className="font-semibold text-slate-900 truncate">{snap.label}</div>
                              <div className="text-[10px] text-slate-500 truncate">{snap.detail}</div>
                              <div className="text-[9px] text-slate-400 font-mono-num">
                                {new Date(snap.createdAtIso).toLocaleTimeString('en-IN', {
                                  hour: '2-digit',
                                  minute: '2-digit',
                                  second: '2-digit',
                                })}
                              </div>
                            </div>
                            <button
                              type="button"
                              onClick={() => handleRestoreUndoSnapshot(snap.id)}
                              className="shrink-0 px-2 py-1 text-[11px] font-semibold text-amber-950 bg-amber-200 hover:bg-amber-300 border border-amber-400 rounded"
                            >
                              Undo
                            </button>
                          </div>
                        ))}
                      </div>
                    </div>
                  )}
                </div>
              )}
              <div ref={sizePopoverRef} className="relative shrink-0">
                <button
                  type="button"
                  onClick={() => setShowSizePopover((v) => !v)}
                  title="Software Size Adjust (UI Zoom, Sidebar, Sub-Windows, Page Width & Reset Actual Size 100%) [Ctrl+Alt+0]"
                  className={`inline-flex items-center gap-1 px-2 py-1.5 text-xs font-medium border rounded-md transition-colors whitespace-nowrap shrink-0 ${
                    !isActualNativeDisplaySize
                      ? 'text-blue-800 bg-blue-50 border-blue-300 hover:bg-blue-100'
                      : 'text-slate-700 bg-white border-slate-300 hover:bg-slate-50'
                  }`}
                >
                  <SlidersHorizontal className="w-3.5 h-3.5 text-blue-700" />
                  <span className="hidden sm:inline">Size</span>
                  <span className="font-mono-num text-[10px] font-bold">
                    {displaySize.uiScalePct}%
                  </span>
                </button>

                {showSizePopover && (
                  <div className="absolute right-0 mt-1.5 w-80 max-w-[92vw] bg-white border border-slate-200 rounded-lg shadow-2xl p-3.5 z-50 text-xs space-y-3">
                    <div className="flex items-center justify-between gap-2 border-b border-slate-100 pb-2">
                      <span className="font-bold text-slate-900 flex items-center gap-1.5">
                        <SlidersHorizontal className="w-3.5 h-3.5 text-blue-700" />
                        Size &amp; Screen Fit
                      </span>
                      <div className="flex items-center gap-1.5">
                        <button
                          type="button"
                          onClick={() => {
                            setShowSizePopover(false);
                            setShowThemeModal(true);
                          }}
                          className="text-[11px] font-semibold text-blue-700 hover:underline"
                        >
                          Full Options
                        </button>
                        <button
                          type="button"
                          onClick={() => setShowSizePopover(false)}
                          className="p-0.5 text-slate-400 hover:text-slate-700 rounded"
                          aria-label="Close size control"
                        >
                          <X className="w-3.5 h-3.5" />
                        </button>
                      </div>
                    </div>

                    {/* UI & Font Scale */}
                    <div className="space-y-1.5">
                      <div className="flex items-center justify-between">
                        <span className="font-semibold text-slate-700">UI &amp; Font Size</span>
                        <span className="font-mono-num font-bold text-blue-700">
                          {displaySize.uiScalePct}%
                        </span>
                      </div>
                      <div className="flex items-center gap-1.5">
                        <button
                          type="button"
                          onClick={() =>
                            handleChangeDisplaySize({
                              ...displaySize,
                              uiScalePct: Math.max(85, displaySize.uiScalePct - 5),
                            })
                          }
                          className="px-2 py-1 border border-slate-300 rounded hover:bg-slate-100 font-mono-num font-bold"
                        >
                          −
                        </button>
                        <input
                          type="range"
                          min={85}
                          max={115}
                          step={5}
                          value={displaySize.uiScalePct}
                          onChange={(e) =>
                            handleChangeDisplaySize({
                              ...displaySize,
                              uiScalePct: Number(e.target.value),
                            })
                          }
                          className="flex-1 accent-blue-700"
                        />
                        <button
                          type="button"
                          onClick={() =>
                            handleChangeDisplaySize({
                              ...displaySize,
                              uiScalePct: Math.min(115, displaySize.uiScalePct + 5),
                            })
                          }
                          className="px-2 py-1 border border-slate-300 rounded hover:bg-slate-100 font-mono-num font-bold"
                        >
                          +
                        </button>
                      </div>
                    </div>

                    {/* Sidebar Size */}
                    <div className="space-y-1.5">
                      <div className="flex items-center justify-between">
                        <span className="font-semibold text-slate-700">Sidebar</span>
                        <div className="flex items-center gap-1.5">
                          <button
                            type="button"
                            onClick={() =>
                              handleChangeDisplaySize({
                                ...displaySize,
                                sidebarCollapsed: !displaySize.sidebarCollapsed,
                              })
                            }
                            className={`px-1.5 py-0.5 text-[10px] font-semibold rounded border ${
                              displaySize.sidebarCollapsed
                                ? 'bg-indigo-700 text-white border-indigo-700'
                                : 'bg-slate-100 text-slate-700 border-slate-300 hover:bg-slate-200'
                            }`}
                          >
                            {displaySize.sidebarCollapsed ? 'Expand' : 'Mini 68px'}
                          </button>
                          <span className="font-mono-num text-[11px] text-slate-600">
                            {displaySize.sidebarCollapsed ? 'Mini' : `${displaySize.sidebarWidthPx}px`}
                          </span>
                        </div>
                      </div>
                      <input
                        type="range"
                        min={190}
                        max={340}
                        step={4}
                        disabled={displaySize.sidebarCollapsed}
                        value={displaySize.sidebarWidthPx}
                        onChange={(e) =>
                          handleChangeDisplaySize({
                            ...displaySize,
                            sidebarWidthPx: Number(e.target.value),
                          })
                        }
                        className="w-full accent-blue-700 disabled:opacity-45"
                      />
                    </div>

                    {/* Sub-Windows (Modals) Size */}
                    <div className="space-y-1">
                      <div className="font-semibold text-slate-700 flex items-center gap-1">
                        <Maximize2 className="w-3 h-3 text-slate-500" />
                        Sub-Windows (Modals) Size
                      </div>
                      <div className="grid grid-cols-4 gap-1">
                        {(
                          [
                            ['compact', 'Compact'],
                            ['standard', 'Std'],
                            ['wide', 'Wide'],
                            ['fullscreen', 'Full'],
                          ] as Array<[SubWindowSizeMode, string]>
                        ).map(([mode, lbl]) => (
                          <button
                            key={mode}
                            type="button"
                            onClick={() =>
                              handleChangeDisplaySize({ ...displaySize, subWindowSize: mode })
                            }
                            className={`py-1 rounded border text-[11px] font-semibold ${
                              displaySize.subWindowSize === mode
                                ? 'bg-slate-900 text-white border-slate-900'
                                : 'bg-slate-50 text-slate-700 border-slate-200 hover:bg-slate-100'
                            }`}
                          >
                            {lbl}
                          </button>
                        ))}
                      </div>
                    </div>

                    {/* Workspace Width */}
                    <div className="space-y-1">
                      <div className="font-semibold text-slate-700 flex items-center gap-1">
                        <Monitor className="w-3 h-3 text-slate-500" />
                        Page Width
                      </div>
                      <div className="grid grid-cols-4 gap-1">
                        {(
                          [
                            ['narrow', '1280'],
                            ['standard', '1600'],
                            ['wide', '1880'],
                            ['full', '100%'],
                          ] as Array<[WorkspaceWidthMode, string]>
                        ).map(([mode, lbl]) => (
                          <button
                            key={mode}
                            type="button"
                            onClick={() =>
                              handleChangeDisplaySize({ ...displaySize, workspaceWidth: mode })
                            }
                            className={`py-1 rounded border text-[11px] font-semibold font-mono-num ${
                              displaySize.workspaceWidth === mode
                                ? 'bg-slate-900 text-white border-slate-900'
                                : 'bg-slate-50 text-slate-700 border-slate-200 hover:bg-slate-100'
                            }`}
                          >
                            {lbl}
                          </button>
                        ))}
                      </div>
                    </div>

                    {/* Default & Reset Actual Size Footer */}
                    <div className="pt-2 border-t border-slate-200 flex flex-wrap items-center justify-between gap-1.5">
                      <button
                        type="button"
                        onClick={handleApplyDefaultDisplaySize}
                        disabled={isDefaultDisplaySizeMatch}
                        className="px-2 py-1 text-[11px] font-medium text-slate-700 bg-slate-100 hover:bg-slate-200 rounded disabled:opacity-45 whitespace-nowrap"
                      >
                        Apply Default
                      </button>
                      <button
                        type="button"
                        onClick={() => handleSaveDefaultDisplaySize(displaySize)}
                        className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold text-blue-800 bg-blue-50 border border-blue-200 hover:bg-blue-100 rounded whitespace-nowrap"
                      >
                        <Star className="w-3 h-3" />
                        Save Default
                      </button>
                      <button
                        type="button"
                        onClick={handleResetActualSize}
                        disabled={isActualNativeDisplaySize}
                        title="Reset to 100% Actual Size [Ctrl+Alt+0]"
                        className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold text-white bg-slate-900 hover:bg-slate-800 rounded disabled:opacity-45 whitespace-nowrap"
                      >
                        <Minimize2 className="w-3 h-3" />
                        Reset 100%
                      </button>
                    </div>
                  </div>
                )}
              </div>
              <button
                type="button"
                onClick={() => setShowSpotlight(true)}
                title="Spotlight Command Palette (Search Sheets, Demands, Dealers, Actions) [Ctrl+Space]"
                className="inline-flex items-center gap-1 px-2 py-1.5 text-xs font-semibold text-indigo-900 bg-indigo-50 border border-indigo-300 hover:bg-indigo-100 rounded-md transition-colors whitespace-nowrap shrink-0"
              >
                <Command className="w-3.5 h-3.5 text-indigo-700" />
                <span className="hidden sm:inline">Spotlight</span>
                <kbd className="hidden xl:inline px-1 py-0.2 text-[9px] font-mono-num bg-white/80 text-indigo-900 border border-indigo-200 rounded">
                  Ctrl+Space
                </kbd>
              </button>
              <button
                type="button"
                onClick={() => setShowSapStrip((v) => !v)}
                title="Mini Floating SAP Quick-Punch Strip (Next SO + VL01N Items + Mark OBD)"
                className={`inline-flex items-center gap-1 px-2 py-1.5 text-xs font-medium border rounded-md transition-colors whitespace-nowrap shrink-0 ${
                  showSapStrip
                    ? 'text-sky-950 bg-sky-100 border-sky-400'
                    : 'text-slate-700 bg-white border-slate-300 hover:bg-slate-50'
                }`}
              >
                <ClipboardList className="w-3.5 h-3.5 text-sky-700" />
                <span className="hidden xl:inline">SAP Strip</span>
              </button>
              <button
                type="button"
                onClick={() => setShowCalcWidget((v) => !v)}
                title="Mini Floating Bags ↔ MT ↔ Freight Calculator"
                className={`inline-flex items-center gap-1 px-2 py-1.5 text-xs font-medium border rounded-md transition-colors whitespace-nowrap shrink-0 ${
                  showCalcWidget
                    ? 'text-amber-950 bg-amber-100 border-amber-400'
                    : 'text-slate-700 bg-white border-slate-300 hover:bg-slate-50'
                }`}
              >
                <Calculator className="w-3.5 h-3.5 text-amber-700" />
                <span className="hidden xl:inline">Calc</span>
              </button>
              <button
                type="button"
                onClick={() => setFocusMode((v) => !v)}
                title="Focus / Clean Workspace Mode (Hide Sidebar & Top Nav)"
                className={`inline-flex items-center gap-1 px-2 py-1.5 text-xs font-medium border rounded-md transition-colors whitespace-nowrap shrink-0 ${
                  focusMode
                    ? 'text-white bg-slate-900 border-slate-900'
                    : 'text-slate-700 bg-white border-slate-300 hover:bg-slate-50'
                }`}
              >
                <Focus className="w-3.5 h-3.5" />
                <span className="hidden xl:inline">Focus</span>
              </button>
              <button
                type="button"
                onClick={() => setShowThemeModal(true)}
                title="Switch Software Theme & Default Display [Alt+Shift+T]"
                className="inline-flex items-center gap-1 px-2 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md transition-colors whitespace-nowrap shrink-0"
              >
                <Palette className="w-3.5 h-3.5" />
                <span className="hidden sm:inline">Theme</span>
              </button>
              <button
                type="button"
                onClick={() => fileInputRef.current?.click()}
                title="Import Pending Order Excel / CSV [Alt+I]"
                className="gd-primary-btn inline-flex items-center gap-1.5 px-2.5 py-1.5 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-md transition-colors whitespace-nowrap shrink-0"
              >
                <Upload className="w-3.5 h-3.5" />
                <span>Import Pending File</span>
                <kbd className="hidden lg:inline px-1 py-0.2 text-[9px] font-mono-num bg-blue-900/50 text-white border border-blue-400/50 rounded">
                  Alt+I
                </kbd>
              </button>
            </div>
          </div>

          {/* Tier 2: Customizable Quick-Pin Bar (pin/unpin any sheet from Sidebar) */}
          {!focusMode && (
            <nav className="hidden md:flex items-center gap-1.5 pt-1.5 border-t border-slate-100 overflow-x-auto max-w-full text-xs font-medium text-slate-600">
              <span className="inline-flex items-center gap-1 text-[10px] font-semibold uppercase tracking-wider text-slate-400 pr-1 shrink-0">
                <Pin className="w-3 h-3 text-amber-500" />
                Pinned
              </span>
              {pinnedTabs
                .map((tabId) => SHEET_NAV_ITEMS.find((item) => item.id === tabId))
                .filter((item): item is (typeof SHEET_NAV_ITEMS)[number] => Boolean(item))
                .map((item) => (
                  <button
                    key={item.id}
                    type="button"
                    title={`${item.label} [${item.shortcut}] (Pin/Unpin in Sidebar)`}
                    onClick={() => setActiveTab(item.id)}
                    className={`inline-flex items-center gap-1 px-2 py-0.5 rounded border whitespace-nowrap shrink-0 transition-colors ${
                      activeTab === item.id
                        ? 'bg-blue-50 text-blue-900 border-blue-200 font-semibold'
                        : 'bg-transparent text-slate-600 border-transparent hover:bg-slate-100 hover:text-slate-900'
                    }`}
                  >
                    <span
                      className="w-1.5 h-1.5 rounded-full shrink-0"
                      style={{ backgroundColor: SHEET_TAB_COLORS[item.id] }}
                    />
                    <span>{item.label}</span>
                    <kbd className="px-1 text-[9px] font-mono-num bg-white/90 text-slate-500 border border-slate-200 rounded">
                      {item.shortcut}
                    </kbd>
                  </button>
                ))}
            </nav>
          )}
        </header>

        {/* Active Sheet Viewport */}
        <main className="flex-1 min-w-0 p-4 lg:p-5 gd-main-viewport w-full mx-auto">
          <div key={activeTab} className="gd-tab-enter">
          {activeTab === 'quick_input' && (
            <QuickInputView
              vehicleNo={vehicleNo}
              rawParties={rawParties}
              routeFilter={routeFilter}
              planMode={planMode}
              posCode={quickPosCode}
              selectedOrderDates={selectedOrderDates}
              quickFreightMode={quickFreightMode}
              quickFreightRate={quickFreightRate}
              defaultQuickFreightMode={defaultQuickFreightMode}
              recentFreightPresets={recentQuickFreightPresets}
              lastUnmatchedTokens={lastUnmatchedTokens}
              onChangeVehicleNo={setVehicleNo}
              onChangeRawParties={(val) => {
                setRawParties(val);
                if (lastUnmatchedTokens.length > 0) setLastUnmatchedTokens([]);
              }}
              onChangeRouteFilter={setRouteFilter}
              onChangePlanMode={setPlanMode}
              onChangePosCode={setQuickPosCode}
              onChangeSelectedOrderDates={setSelectedOrderDates}
              onChangeQuickFreightMode={setQuickFreightMode}
              onChangeQuickFreightRate={setQuickFreightRate}
              onChangeDefaultQuickFreightMode={handleChangeDefaultQuickFreightMode}
              onRemoveRecentFreightPreset={(idx) =>
                setRecentQuickFreightPresets((prev) => removeRecentQuickFreightPreset(prev, idx))
              }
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
              gateQueue={opsConfig.gateQueue || []}
              onAssignGateQueueVehicle={handleAssignGateQueueVehicle}
              partyRouteMaster={opsConfig.partyRouteMaster || []}
              milkRunTemplates={opsConfig.milkRunTemplates || []}
              onApplyMilkRunTemplate={(tpl) =>
                handleLoadQuickInputWithDraft({
                  tokensText: tpl.partyTokens.join(' '),
                  vehicleNo: tpl.vehicleNo,
                  routeFilter: tpl.route === 'ALL' ? '' : tpl.route,
                })
              }
              onOpenMasterSheet={() => setActiveTab('master_sheet')}
              onOpenSkippedDrawer={() => setShowSkippedOrdersModal(true)}
              onOpenPartyHistory={setPartyHistoryTarget}
              onManualCleanSalesOrders={handleManualCleanSalesOrders}
              onOpenSapSummary={(tab) => setSapSummaryModalTab(tab)}
              isDemoData={isDemoData}
              onRemoveDemoData={handleRemoveDemoOrResetData}
              shortNameAliases={shortNameAliases}
              vehicleWarnings={vehicleWarnings}
              restoredAutoDraftAt={restoredAutoDraftAt}
              onDismissAutoDraftBanner={() => setRestoredAutoDraftAt(null)}
              onBatchMultiTruckGenerate={handleBatchMultiTruckGenerate}
              yesterdayCarryForwardItems={yesterdayCarryForwardItems}
              onLoadCarryForwardDemand={handleLoadSingleDemand}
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
              fgDiff={fgDiff}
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
              logisticsMeta={currentMatrix ? getDemandMetaEntry(demandMeta, currentMatrix.demandId) : undefined}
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
              onBatchQuantityUpdates={handleBatchQuantityUpdates}
              onSalesOrderChange={handleMatrixSalesOrderChange}
              onInlineRowFieldChange={handleMatrixInlineRowFieldChange}
              onFillRowFieldDown={handleFillRowFieldDown}
              onEditRow={handleEditMatrixRow}
              onMoveRow={handleMoveMatrixRow}
              onReorderRow={handleReorderMatrixRow}
              onDeleteRow={handleDeleteMatrixRow}
              onDeleteColumn={handleDeleteMatrixColumn}
              onEditColumn={handleEditMatrixColumn}
              onClearEmptyRows={handleClearZeroQtyRows}
              onDeleteDemand={
                currentMatrix && !currentMatrix.isMultiDemand
                  ? () => setDeleteDefaultId(currentMatrix.demandId)
                  : undefined
              }
              onRenameVehicleNo={handleRenameVehicleNo}
              onUpdateDemandHeader={handleUpdateDemandHeader}
              headerEditOpen={showDemandHeaderEdit}
              onToggleHeaderEdit={() => setShowDemandHeaderEdit((v) => !v)}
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
              onOpenLoadingSequence={() => setActiveTab('loading_sequence')}
              onOpenA5Challan={() => setShowA5ChallanModal(true)}
              onOpenBatchChallan={() => setShowBatchChallanModal(true)}
              onOpenThermalSlip={() => setShowThermalModal(true)}
              onOpenBatchThermalSlips={
                distinctDemandCount > 0 ? () => void handleDownloadAllBatchThermalSlips() : undefined
              }
              onOpenTruckBalancer={() => setShowTruckBalancer(true)}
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
              onFitAvailableFgFifo={handleFitAvailableFgFifo}
              sapStripOpen={showSapStrip}
              onToggleSapStrip={() => setShowSapStrip((v) => !v)}
              onSaveMilkRunTemplate={handleSaveMilkRunTemplate}
              partyRouteMaster={opsConfig.partyRouteMaster || []}
              onOpenSkippedDrawer={() => setShowSkippedOrdersModal(true)}
              onOpenMasterSheet={() => setActiveTab('master_sheet')}
              baselineMatrix={baselineMatrix}
              onOpenPartyHistory={setPartyHistoryTarget}
              branding={activeBranding}
              onOpenBillingChallan={() => setShowDeliveryBillingModal(true)}
              onOpenBrandStudio={() => setShowBrandStampModal(true)}
              customFields={opsConfig.customBuilder?.customFields || []}
              customRules={opsConfig.customBuilder?.customRules || []}
              customTemplates={opsConfig.customBuilder?.customTemplates || []}
              onOpenSelfBuilder={() => setActiveTab('self_builder')}
              shortNameAliases={shortNameAliases}
              dayCloseLocked={
                currentMatrix && !currentMatrix.isMultiDemand
                  ? getDemandDayCloseLock(currentMatrix.demandId)
                  : null
              }
              onTogglePostponeDemand={handleTogglePostponeDemand}
              onQuickReassignHoldVehicle={handleReassignHoldVehicle}
              onUnlockDayClose={handleUnlockDayClose}
            />
          )}

          {activeTab === 'row_wise' && (
            <RowWiseDemandView
              currentMatrix={currentMatrix}
              cleanedData={cleanedData}
              archive={archive}
              partyRouteMaster={opsConfig.partyRouteMaster || []}
              onExportRowWiseExcel={handleExportRowWiseSafe}
              onExportWorkbook={handleExportWorkbookSafe}
              onLoadDemand={handleLoadSingleDemand}
              onEditLine={handleEditRowWiseLine}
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
                        shortcutHint="Alt+C"
                        onCopied={() =>
                          markSalesOrdersCopied(
                            uniqueNonEmpty(mergedMatrix.rows.map((r) => r.salesOrder))
                          )
                        }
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
                    title="Print B&W [Ctrl+P]"
                    className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md whitespace-nowrap"
                  >
                    <Printer className="w-3.5 h-3.5" />
                    <span>Print B&amp;W</span>
                    <kbd className="px-1 text-[10px] font-mono-num bg-slate-100 border border-slate-300 rounded">
                      Ctrl+P
                    </kbd>
                  </button>
                  {mergedMatrix && (
                    <button
                      type="button"
                      onClick={() =>
                        exportSingleMatrixExcel(mergedMatrix, cleanedData, 'all_merged', archive)
                      }
                      title="Export Merged .xlsx [Ctrl+Alt+E]"
                      className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md whitespace-nowrap"
                    >
                      <FileSpreadsheet className="w-3.5 h-3.5 text-blue-700" />
                      <span>Merged .xlsx</span>
                      <kbd className="px-1 text-[10px] font-mono-num bg-slate-100 border border-slate-300 rounded">
                        Ctrl+Alt+E
                      </kbd>
                    </button>
                  )}
                  {distinctDemandCount > 0 && (
                    <button
                      type="button"
                      disabled={allIndBatchPdfBusy}
                      onClick={() => void handleDownloadAllBatchThermalSlips()}
                      title="Sabhi Archived demands ke ek saath 80mm Thermal Gate Slips PDF download karein"
                      className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-amber-950 bg-amber-50 border border-amber-300 hover:bg-amber-100 rounded-md whitespace-nowrap disabled:opacity-50"
                    >
                      <Printer className="w-3.5 h-3.5 text-amber-700" />
                      <span>
                        {allIndBatchPdfBusy
                          ? 'Building 80mm...'
                          : `Batch 80mm Slips (${distinctDemandCount})`}
                      </span>
                    </button>
                  )}
                  <button
                    type="button"
                    onClick={handleExportWorkbookSafe}
                    title="Export Full Workbook [Alt+E]"
                    className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md whitespace-nowrap"
                  >
                    <FileSpreadsheet className="w-3.5 h-3.5 text-emerald-700" />
                    <span>Full Workbook .xlsx</span>
                    <kbd className="px-1 text-[10px] font-mono-num bg-slate-100 border border-slate-300 rounded">
                      Alt+E
                    </kbd>
                  </button>
                </div>
              </div>

              {mergedMatrix ? (
                <div className={demandHideClasses}>
                  <DemandMatrixTable
                    matrix={mergedMatrix}
                    cleanedData={cleanedData}
                    archive={archive}
                    fgStock={effectiveFgStock}
                    fgDeductionMode={fgDeductionMode}
                    fgBaselineAt={opsConfig.fgBaselineAt}
                    onLoadDemand={handleLoadSingleDemand}
                  />
                </div>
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
                        shortcutHint="Alt+C"
                        onCopied={() =>
                          markSalesOrdersCopied(
                            uniqueNonEmpty(
                              individualMatrices.flatMap((blk) =>
                                blk.rows.map((r) => r.salesOrder)
                              )
                            )
                          )
                        }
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
                    title="Har Individual Demand block par Unique QR dikhayein ya hide karein [Alt+Shift+3]"
                    className={`inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium rounded-md border whitespace-nowrap ${
                      showQrOnDemands
                        ? 'bg-emerald-50 text-emerald-800 border-emerald-300 hover:bg-emerald-100'
                        : 'bg-white text-slate-600 border-slate-300 hover:bg-slate-50'
                    }`}
                  >
                    <QrCode className="w-3.5 h-3.5" />
                    <span>Unique QR: {showQrOnDemands ? 'ON' : 'OFF'}</span>
                    <kbd className="px-1 text-[10px] font-mono-num bg-white/75 border border-slate-300 rounded">
                      Alt+⇧+3
                    </kbd>
                  </button>
                  {individualMatrices.length > 0 && (
                    <>
                      <button
                        type="button"
                        disabled={allIndBatchPdfBusy}
                        onClick={() => void handleDownloadAllBatchThermalSlips()}
                        title="Sabhi Individual demands ke ek saath 80mm Gate Slips PDF download karein"
                        className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-slate-900 bg-amber-50 border border-amber-300 hover:bg-amber-100 rounded-md whitespace-nowrap disabled:opacity-50"
                      >
                        <Printer className="w-3.5 h-3.5 text-amber-700" />
                        <span>
                          {allIndBatchPdfBusy
                            ? 'Building 80mm...'
                            : `Batch 80mm Slips (${individualMatrices.length})`}
                        </span>
                      </button>
                      <button
                        type="button"
                        disabled={allIndBatchPdfBusy}
                        onClick={async () => {
                          if (allIndBatchPdfBusy || individualMatrices.length === 0) return;
                          setAllIndBatchPdfBusy(true);
                          try {
                            await exportBatchDemandsPdf({
                              matrices: individualMatrices,
                              archive,
                              demandMeta,
                              defaultBagWeightKg,
                              branding: activeBranding,
                            });
                            pushToast(
                              'success',
                              'Batch A4 PDF Downloaded',
                              `${individualMatrices.length} truck demand sheets combined PDF ready.`
                            );
                          } catch (err) {
                            pushToast(
                              'error',
                              'Batch A4 Export Failed',
                              err instanceof Error ? err.message : 'PDF error'
                            );
                          } finally {
                            setAllIndBatchPdfBusy(false);
                          }
                        }}
                        title="Sabhi Individual demands ki ek combined A4 PDF download karein"
                        className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-rose-900 bg-rose-50 border border-rose-300 hover:bg-rose-100 rounded-md whitespace-nowrap disabled:opacity-50"
                      >
                        <FileText className="w-3.5 h-3.5" />
                        <span>Batch A4 PDF ({individualMatrices.length})</span>
                      </button>
                    </>
                  )}
                  <button
                    type="button"
                    onClick={() => window.print()}
                    title="Print All B&W [Ctrl+P]"
                    className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md whitespace-nowrap"
                  >
                    <Printer className="w-3.5 h-3.5" />
                    <span>Print All B&amp;W</span>
                    <kbd className="px-1 text-[10px] font-mono-num bg-slate-100 border border-slate-300 rounded">
                      Ctrl+P
                    </kbd>
                  </button>
                  <button
                    type="button"
                    onClick={handleExportWorkbookSafe}
                    title="Export Full Workbook [Alt+E]"
                    className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md whitespace-nowrap"
                  >
                    <FileSpreadsheet className="w-3.5 h-3.5 text-emerald-700" />
                    <span>Full Workbook .xlsx</span>
                    <kbd className="px-1 text-[10px] font-mono-num bg-slate-100 border border-slate-300 rounded">
                      Alt+E
                    </kbd>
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
                      className={`space-y-2 print-demand-page-break print-a4-single-page ${demandHideClasses}`}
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
                        logisticsMeta={getDemandMetaEntry(demandMeta, blk.demandId)}
                        defaultBagWeightKg={defaultBagWeightKg}
                        compact
                        showUniqueQr={showQrOnDemands}
                        shortNameAliases={shortNameAliases}
                        onLoadDemand={handleLoadSingleDemand}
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
              gateQueue={opsConfig.gateQueue || []}
              vehicleDirectory={opsConfig.vehicleDirectory}
              onUpdateGateQueue={(nextQueue) =>
                setOpsConfig((prev) => ({ ...prev, gateQueue: nextQueue }))
              }
              onAssignGateTruckToQuickInput={handleAssignGateQueueVehicle}
              onUpdateLogisticsMeta={handleUpdateLogisticsMeta}
              onLoadDemand={handleLoadSingleDemand}
              onGoToQuickInput={() => setActiveTab('quick_input')}
            />
          )}

          {activeTab === 'loading_sequence' && (
            <TruckLoadingSequenceView
              currentMatrix={currentMatrix}
              archive={archive}
              demandMeta={demandMeta}
              vehicleDirectory={opsConfig.vehicleDirectory}
              branding={activeBranding}
              onToast={(tone, title, msg) => pushToast(tone, title, msg || '')}
            />
          )}

          {activeTab === 'freight_ledger' && (
            <FreightSettlementView
              archive={archive}
              cleanedData={cleanedData}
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
              cleanedData={cleanedData}
              demandMeta={demandMeta}
              branding={activeBranding}
              shortNameAliases={shortNameAliases}
              pendingBatches={pendingBatches}
              defaultBagWeightKg={defaultBagWeightKg}
              onLoadDemand={handleLoadSingleDemand}
              onMarkObdForId={(id) => setMarkObdDefaultId(id)}
              onBulkMarkObd={handleBulkMarkObd}
              onBulkApplyObdPairs={handleBulkApplyObdPairs}
              onReassignHoldVehicle={handleReassignHoldVehicle}
              onDeleteDemandId={(id) => setDeleteDefaultId(id)}
              onOpenBackupModal={() => setShowBackupModal(true)}
              onOpenBulkObdModal={() => setShowBulkObdModal(true)}
              onOpenSapBillingReconciler={() => setShowSapBillingModal(true)}
              onOpenBatchChallan={() => setShowBatchChallanModal(true)}
              onGoToQuickInput={() => setActiveTab('quick_input')}
              onToast={(tone, title, msg) => pushToast(tone, title, msg)}
            />
          )}

          {activeTab === 'daily_summary' && (
            <DailySummaryView
              rows={dailySummaryRows}
              archive={archive}
              cleanedData={cleanedData}
              fgStock={effectiveFgStock}
              fgDeductionMode={fgDeductionMode}
              fgBaselineAt={opsConfig.fgBaselineAt}
              demandMeta={demandMeta}
              defaultBagWeightKg={defaultBagWeightKg}
              branding={activeBranding}
              dayCloseRecords={dayCloseRecords}
              onSaveDayCloseTarget={handleSaveDayCloseTarget}
              onCloseDayAndRollover={handleCloseDayAndRollover}
              onUnlockDayClose={handleUnlockDayClose}
              onReassignHoldVehicle={handleReassignHoldVehicle}
              onTogglePostponeDemand={handleTogglePostponeDemand}
              onUpdateLogisticsMeta={handleUpdateLogisticsMeta}
              onLoadDemand={handleLoadSingleDemand}
              onClearQuickInputAndGo={() => {
                handleClearQuickInput();
                setActiveTab('quick_input');
              }}
              onExportWorkbook={handleExportWorkbookSafe}
            />
          )}

          {activeTab === 'master_sheet' && (
            <MasterSheetView
              vehicleDirectory={opsConfig.vehicleDirectory}
              partyRouteMaster={opsConfig.partyRouteMaster || []}
              cleanedData={cleanedData}
              archive={archive}
              agencyRules={opsConfig.agencyRules}
              demandMeta={demandMeta}
              shortNameAliases={shortNameAliases}
              vehicleWarnings={vehicleWarnings}
              onSaveShortNameAliases={handleSaveShortNameAliases}
              onAutoGenerateAliases={handleAutoGenerateAliases}
              onDeleteShortNameAlias={handleDeleteShortNameAlias}
              onSaveVehicleWarnings={handleSaveVehicleWarnings}
              onSaveVehicleDirectory={(entries) =>
                setOpsConfig((prev) => ({ ...prev, vehicleDirectory: entries }))
              }
              onSavePartyRouteMaster={(entries) =>
                setOpsConfig((prev) => ({ ...prev, partyRouteMaster: entries }))
              }
              onQueuePartyInQuickInput={(tokens, veh) => {
                setRawParties((prev) => (prev.trim() ? `${prev.trim()} ${tokens}` : tokens));
                if (veh) setVehicleNo(veh);
                setActiveTab('quick_input');
                pushToast('info', 'Loaded from Master Sheet', `${tokens}${veh ? ` -> ${veh}` : ''}`);
              }}
              onToast={(tone, title, msg) => pushToast(tone, title, msg)}
            />
          )}

          {activeTab === 'self_builder' && (
            <SelfBuilderView
              config={normalizeCustomBuilderConfig(opsConfig.customBuilder)}
              archive={archive}
              cleanedData={cleanedData}
              fgStock={fgStock}
              demandMeta={demandMeta}
              defaultBagWeightKg={defaultBagWeightKg}
              onChangeConfig={(nextBuilder) =>
                setOpsConfig((prev) => ({
                  ...prev,
                  customBuilder: nextBuilder,
                }))
              }
              onOpenDemand={(did) => {
                handleLoadSingleDemand(did);
              }}
              onToast={(tone, title, msg) => pushToast(tone, title, msg)}
            />
          )}

          {activeTab === 'remaining_balance' && (
            <RemainingBalanceView
              rows={remainingBalanceRows}
              cleanedData={cleanedData}
              onDeductArchived={handleDeductArchived}
              onQuickAddSkippedTokens={(tokens) => handleQuickAddSkippedTokens(tokens)}
              onOpenSkippedDrawer={() => setShowSkippedOrdersModal(true)}
              activeVehicleLabel={
                currentMatrix && !currentMatrix.isMultiDemand
                  ? `${currentMatrix.vehicleNo} (${currentMatrix.colorCode})`
                  : undefined
              }
            />
          )}

          {activeTab === 'cleaned_data' && (
            <CleanedDataView
              rows={cleanedData}
              isDemoData={isDemoData}
              lastFileName={lastPendingImportFileName}
              pendingDiff={pendingDiff}
              onOpenPendingDiff={() => setShowPendingDiffModal(true)}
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
              onManualCleanSalesOrders={handleManualCleanSalesOrders}
              onOpenSapSummary={(tab) => setSapSummaryModalTab(tab)}
            />
          )}
          </div>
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
          onDownloadOfflineHtml={(includeData) => {
            void handleDownloadOfflineHtmlApp(includeData);
          }}
          onDownloadWindowsPortableKit={(includeData) => {
            void handleDownloadWindowsPortableKit(includeData);
          }}
          onDownloadExeBuilderKit={(includeData) => {
            void handleDownloadExeBuilderKit(includeData);
          }}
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
          vehicleDirectory={opsConfig.vehicleDirectory}
          partyRouteMaster={opsConfig.partyRouteMaster || []}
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
          quotaPausedUntilMs={cloudQuotaPausedUntilMs}
          syncMode={cloudSyncMode}
          onChangeSyncMode={handleChangeCloudSyncMode}
          onClose={() => setShowCloudModal(false)}
          onSignInGoogle={handleSignInGoogle}
          onOpenAccountLogin={() => {
            setAuthModalTab('login');
            setShowAuthModal(true);
          }}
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
          logisticsMeta={currentMatrix ? getDemandMetaEntry(demandMeta, currentMatrix.demandId) : undefined}
          archive={archive}
          defaultBagWeightKg={defaultBagWeightKg}
          branding={activeBranding}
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
          branding={activeBranding}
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
          onSyncMismatchPlannedQty={handleSyncSapMismatchQty}
          onLoadDemand={handleLoadSingleDemand}
        />
      )}

      {showSkippedOrdersModal && (
        <SkippedOrdersModal
          open={showSkippedOrdersModal}
          onClose={() => setShowSkippedOrdersModal(false)}
          cleanedData={cleanedData}
          archive={archive}
          currentMatrix={currentMatrix}
          isCurrentMatrixLocked={Boolean(
            currentMatrix && !currentMatrix.isMultiDemand && isDemandIdLocked(currentMatrix.demandId)
          )}
          onAddTokensToDemand={handleQuickAddSkippedTokens}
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
          currentPendingBags={cleanedData.reduce((s, r) => s + (Number(r.openQuantity) || 0), 0)}
          newFileTotalBags={pendingReuploadState.rows.reduce(
            (s, r) => s + (Number(r.openQuantity) || 0),
            0
          )}
          fromWatch={Boolean(pendingReuploadState.watchPendingSig)}
          diffPreview={pendingReuploadState.diffPreview || null}
          alreadyReducedDemandIds={pendingReuploadState.alreadyReducedDemandIds}
          archiveDemands={pendingReuploadState.archiveDemands}
          onCancel={() => {
            const target = pendingReuploadState;
            setPendingReuploadState(null);
            if (target?.watchPendingSig) {
              watchSessionSkipRef.current.add(`reconcile_cancel::${target.watchPendingSig}`);
            }
            pushToast(
              'info',
              'Pending Re-import Cancelled',
              `Purane Pending Orders (${cleanedRef.current.length} rows) abhi active hain. Nayi file load karne ke liye "Check Now" ya "11. Import File" dabayein.`
            );
          }}
          onConfirmSelective={(selectedDemandIds) => {
            const target = pendingReuploadState;
            setPendingReuploadState(null);
            if (!target) return;
            const { updatedCleaned, updatedArchive, adjustedCount } =
              adjustCleanedAgainstSelectedArchive(
                target.rows,
                archiveRef.current,
                selectedDemandIds
              );
            cleanedRef.current = updatedCleaned;
            archiveRef.current = updatedArchive;
            setCleanedData(updatedCleaned);
            setArchive(updatedArchive);
            if (target.watchPendingSig) {
              const seenMap = loadProcessedWatchSignatures();
              seenMap[target.watchPendingSig] = { ts: Date.now(), kind: 'pending_orders' };
              saveProcessedWatchSignatures(seenMap);
              watchSessionSkipRef.current.delete(`reconcile_cancel::${target.watchPendingSig}`);
              appendWatchLogEntry({
                fileName: target.fileName,
                detectedType: 'pending_orders',
                status: 'imported',
                message: `Synced ${target.rows.length} rows (${adjustedCount} adjusted across ${selectedDemandIds.length} demand(s)).`,
              });
            }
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
            const nextArchive = archiveRef.current.map((rec) =>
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
            );
            cleanedRef.current = target.rows;
            archiveRef.current = nextArchive;
            setCleanedData(target.rows);
            setArchive(nextArchive);
            if (target.watchPendingSig) {
              const seenMap = loadProcessedWatchSignatures();
              seenMap[target.watchPendingSig] = { ts: Date.now(), kind: 'pending_orders' };
              saveProcessedWatchSignatures(seenMap);
              watchSessionSkipRef.current.delete(`reconcile_cancel::${target.watchPendingSig}`);
              appendWatchLogEntry({
                fileName: target.fileName,
                detectedType: 'pending_orders',
                status: 'imported',
                message: `Synced ${target.rows.length} fresh rows As-Is (0 deduct).`,
              });
            }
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
              ? getDemandMetaEntry(demandMeta, (qrModalMatrix || currentMatrix)!.demandId)
              : undefined
          }
          archive={archive}
          defaultBagWeightKg={defaultBagWeightKg}
          brandName={appBrandTitle}
          branding={activeBranding}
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

      {qrScannedDemand && !qrStandaloneMode && (
        <QrScannedLandingModal
          standalone={false}
          decoded={qrScannedDemand}
          autoTriggered={qrAutoDownloaded}
          defaultBagWeightKg={defaultBagWeightKg}
          brandName={appBrandTitle}
          branding={activeBranding}
          currentDockStage={getDemandMetaEntry(demandMeta, qrScannedDemand.matrix.demandId)?.dockStage}
          onUpdateDockStage={(demandId, stage) => {
            handleUpdateLogisticsMeta(demandId, {
              dockStage: stage,
              stageUpdatedAt: new Date().toISOString(),
            });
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
          onDownloadPdf={() => {
            downloadDemandPdf(qrScannedDemand.matrix, {
              obdNo: qrScannedDemand.obdNo,
              meta: qrScannedDemand.logisticsMeta,
              defaultBagWeightKg,
              branding: activeBranding,
            });
          }}
          onLoadIntoDemandView={() => {
            setCurrentMatrix(qrScannedDemand.matrix);
            setActiveTab('demand_view');
            setQrScannedDemand(null);
            setQrStandaloneMode(false);
            try {
              if (window.location.protocol !== 'file:' && window.location.origin !== 'null') {
                const cleanUrl = `${window.location.origin}${window.location.pathname}`;
                window.history.replaceState({}, '', cleanUrl);
              }
            } catch {
              // Ignore
            }
          }}
          onDismiss={() => {
            setQrScannedDemand(null);
            setQrStandaloneMode(false);
            try {
              if (window.location.protocol !== 'file:' && window.location.origin !== 'null') {
                const cleanUrl = `${window.location.origin}${window.location.pathname}`;
                window.history.replaceState({}, '', cleanUrl);
              }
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
          displaySize={displaySize}
          defaultDisplaySize={defaultDisplaySize}
          themeSchedule={themeSchedule}
          onChangeThemeSchedule={handleChangeThemeSchedule}
          onSelectTheme={handleSelectTheme}
          onSetDefaultTheme={handleSetDefaultTheme}
          onChangeDensity={handleChangeDensity}
          onChangeDisplaySize={handleChangeDisplaySize}
          onSaveDefaultDisplaySize={handleSaveDefaultDisplaySize}
          onApplyDefaultDisplaySize={handleApplyDefaultDisplaySize}
          onResetActualSize={handleResetActualSize}
          onClose={() => setShowThemeModal(false)}
        />
      )}

      <UserGuideModal
        open={showUserGuideModal}
        brandName={appBrandTitle}
        onClose={() => setShowUserGuideModal(false)}
        onDownloaded={() =>
          pushToast(
            'success',
            'User Guide PDF Downloaded',
            `Complete ${appBrandTitle} Operations Manual PDF save ho gayi hai.`
          )
        }
      />

      <SupervisorPinModal
        mode={supervisorPinModalMode}
        currentPin={opsConfig.supervisorPin || ''}
        verifyRequest={pinVerifyRequest}
        onSavePin={(nextPin) => {
          setOpsConfig((prev) => ({
            ...prev,
            supervisorPin: nextPin,
          }));
          pushToast(
            'success',
            nextPin ? 'Supervisor PIN Enabled' : 'Supervisor PIN Removed',
            nextPin
              ? '4-Digit PIN Guard ab Hard Reset, Clear Archive, Delete Demand aur Unlock ko protect karega.'
              : 'Supervisor 4-digit PIN lock hata diya gaya hai.'
          );
        }}
        onClose={() => {
          setSupervisorPinModalMode(null);
          setPinVerifyRequest(null);
        }}
      />

      <ShortcutsHelpModal
        open={showShortcutsModal}
        onClose={() => setShowShortcutsModal(false)}
      />

      <OfflinePortableModal
        open={showOfflinePortableModal}
        pendingCount={cleanedData.length}
        archiveCount={archive.length}
        busyAction={offlineExportBusy}
        onClose={() => setShowOfflinePortableModal(false)}
        onDownloadOfflineHtml={(includeData) => {
          void handleDownloadOfflineHtmlApp(includeData);
        }}
        onDownloadWindowsPortableKit={(includeData) => {
          void handleDownloadWindowsPortableKit(includeData);
        }}
        onDownloadExeBuilderKit={(includeData) => {
          void handleDownloadExeBuilderKit(includeData);
        }}
      />

      <WatchFolderModal
        open={showWatchFolderModal}
        backend={watchBackend}
        config={watchConfig}
        watching={watchActive}
        scanningNow={watchScanningNow}
        needsPermissionResume={watchNeedsPermissionResume}
        lastScanAtIso={watchLastScanIso}
        scanHint={watchScanHint}
        logs={watchLogs}
        onClose={() => setShowWatchFolderModal(false)}
        onUpdateConfig={updateWatchConfigSafe}
        onPickFolder={() => {
          void handlePickWatchFolder();
        }}
        onResumeBrowserPermission={() => {
          void handleResumeBrowserWatchPermission();
        }}
        onToggleWatch={() => {
          void handleToggleWatchActive();
        }}
        onCheckNow={() => {
          void runWatchFolderScan(true);
        }}
        onClearProcessedHistory={() => {
          watchEpochRef.current += 1;
          clearProcessedWatchSignatures();
          watchSessionSkipRef.current.clear();
          watchErrorRetryRef.current.clear();
          watchFirstSeenRef.current.clear();
          const hasFolderLinked =
            watchBackend === 'electron'
              ? Boolean(watchConfigRef.current.electronFolderPath)
              : watchBackend === 'browser_fsa' && Boolean(watchBrowserDirHandleRef.current);
          pushToast(
            'info',
            'Cache Cleared & Re-Syncing',
            hasFolderLinked
              ? 'Cache cleared — folder ki latest file abhi dobara read ho rahi hai.'
              : 'Watch folder ki purani files ab next scan me fir se check hongi.'
          );
          if (hasFolderLinked) {
            void runWatchFolderScan(true);
          }
        }}
        onClearLogs={() => {
          setWatchLogs([]);
          saveWatchSyncLogs([]);
        }}
        onSaveBackupToWatchFolder={
          watchBackend === 'electron'
            ? () => {
                void handleSaveWatchBackupToFolder();
              }
            : undefined
        }
      />

      <SapCleanSummaryModal
        open={sapSummaryModalTab !== null}
        initialTab={sapSummaryModalTab || 'summary'}
        cleanedData={cleanedData}
        lastCleanStats={lastPendingCleanStats}
        lastFileName={lastPendingImportFileName}
        columnMapping={sapColumnMapping}
        dedupePartialSo={dedupePartialSo}
        canReimportLastFile={Boolean(lastPendingFileRef.current)}
        mappingErrorBanner={sapMappingPrompt?.message}
        fallbackHeaders={sapMappingPrompt?.headers}
        fallbackSampleRow={sapMappingPrompt?.sampleRow}
        onManualCleanSalesOrders={handleManualCleanSalesOrders}
        onReimportLastFile={() => {
          if (lastPendingFileRef.current) {
            setSapSummaryModalTab(null);
            setSapMappingPrompt(null);
            void processImportedPendingFile(lastPendingFileRef.current);
          }
        }}
        onClose={() => {
          setSapSummaryModalTab(null);
          setSapMappingPrompt(null);
        }}
        onSaveMappingConfig={(nextProfile, nextDedupe, reimportFile) => {
          saveSapColumnMapping(nextProfile);
          saveDedupePartialSoEnabled(nextDedupe);
          setSapColumnMapping(nextProfile);
          setDedupePartialSo(nextDedupe);
          const seenMap = loadProcessedWatchSignatures();
          let clearedErrors = false;
          for (const [sig, rec] of Object.entries(seenMap)) {
            if (getWatchProcessedKind(rec) === 'error') {
              delete seenMap[sig];
              clearedErrors = true;
            }
          }
          if (clearedErrors) saveProcessedWatchSignatures(seenMap);
          watchErrorRetryRef.current.clear();
          if (reimportFile && lastPendingFileRef.current) {
            setSapSummaryModalTab(null);
            setSapMappingPrompt(null);
            void processImportedPendingFile(lastPendingFileRef.current);
          } else {
            pushToast(
              'success',
              'SAP Mapping & Rules Saved',
              `Column mapping saved${nextDedupe ? ' · Partial-dispatch SO dedupe ON' : ' · Partial-dispatch SO dedupe OFF'}.`
            );
          }
        }}
        onApplyResolvedRoutes={(updates) => {
          const patchMap = new Map(updates.map((u) => [u.rowId, u.route]));
          setCleanedData((prev) =>
            prev.map((r) => {
              const nextRoute = patchMap.get(r.id);
              return nextRoute ? { ...r, route: nextRoute } : r;
            })
          );
          pushToast(
            'success',
            'Nestle Routes Updated',
            `Updated missing route number on ${updates.length} Pending Order row(s).`
          );
        }}
        onExportSummaryExcel={() => {
          void exportCleanedAndSummaryReportExcel(cleanedData)
            .then(() => {
              pushToast(
                'success',
                'Cleaned + Summary Excel Exported',
                'Downloaded Cleaned_Data + Summary_Report (.xlsx).'
              );
            })
            .catch((err) => {
              pushToast(
                'error',
                'Export Failed',
                err instanceof Error ? err.message : 'Unable to export Summary Report.'
              );
            });
        }}
      />

      <AuthAccountModal
        open={showAuthModal || showStartupAuthGate}
        isStartupGate={showStartupAuthGate}
        requireLoginOnStartup={requireLoginOnStartup}
        initialTab={authModalTab}
        firebaseUser={firebaseUser}
        userProfile={userProfile}
        cloudWorkspace={cloudWorkspace}
        authBusy={syncBusy}
        isAdmin={isCurrentUserAdmin}
        onClose={() => {
          if (!showStartupAuthGate) setShowAuthModal(false);
        }}
        onContinueOffline={() => {
          if (!requireLoginOnStartup) setShowAuthModal(false);
        }}
        onSignInGoogle={handleSignInGoogle}
        onSignInEmail={handleSignInEmail}
        onRegisterNewUser={handleRegisterNewUser}
        onSendForgotPassword={handleSendForgotPassword}
        onChangePassword={handleChangePassword}
        onUpdateDisplayName={handleUpdateDisplayName}
        onResendVerification={handleResendVerification}
        onRefreshVerification={handleRefreshVerification}
        onSignOut={handleSignOutCloud}
        onOpenAdminConsole={() => setShowAdminModal(true)}
        onOpenCloudSync={() => setShowCloudModal(true)}
        brandName={appBrandTitle}
      />

      <AdminConsoleModal
        open={showAdminModal}
        firebaseUser={firebaseUser}
        userProfile={userProfile}
        isCloudAdmin={isCurrentUserAdmin}
        hasActiveSupervisorPin={hasActiveSupervisorPin}
        requireLoginOnStartup={requireLoginOnStartup}
        authPolicySaving={authPolicySaving}
        appHealth={(() => {
          let storageBytes = 0;
          try {
            for (let i = 0; i < localStorage.length; i++) {
              const k = localStorage.key(i);
              if (k) {
                storageBytes += (k.length + (localStorage.getItem(k)?.length || 0)) * 2;
              }
            }
          } catch {
            storageBytes = 0;
          }
          const health: AppHealthSnapshot = {
            cleanedRowsCount: cleanedData.length,
            missingNestleRoutesCount: cleanedData.filter((r) => (r.route || '').trim() === '#').length,
            archiveRecordsCount: archive.length,
            archiveDemandsCount: getDistinctDemandSummaries(archive).length,
            fgStockItemsCount: fgStock.length,
            negativeStockCount: effectiveFgStock.filter((f) => f.stockQty < 0).length,
            productionReceiptsCount: opsConfig.productionReceipts.length,
            pendingPipelineCount: opsConfig.millPipeline.filter(
              (b) => b.status === 'SCHEDULED' || b.status === 'MILLING'
            ).length,
            backupsCount: backups.length,
            storageUsedKb: Math.round(storageBytes / 1024),
            watchActive,
            cloudConnected: Boolean(firebaseUser && cloudWorkspace),
            cloudJoinCode: cloudWorkspace?.joinCode || '',
            lastFileName: lastPendingImportFileName,
          };
          return health;
        })()}
        onClose={() => setShowAdminModal(false)}
        onToggleRequireLoginOnStartup={handleToggleRequireLoginOnStartup}
        onOpenSupervisorPin={() => setSupervisorPinModalMode('manage')}
        onOpenSapRouteFix={() => setSapSummaryModalTab('routes')}
        onNavigateTab={(tab) => setActiveTab(tab)}
        onCreateBackupNow={() => {
          void handleCreateBackup();
        }}
        onOpenAuthModal={(tab) => {
          setAuthModalTab(tab);
          setShowAuthModal(true);
        }}
        onSendPasswordResetToEmail={handleSendForgotPassword}
        onNotify={(type, title, msg) => pushToast(type, title, msg)}
      />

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

      <ResetDataOptionsModal
        open={showResetDataModal}
        isDemoData={isDemoData}
        pendingRowsCount={cleanedData.length}
        pendingTotalBags={cleanedData.reduce((s, r) => s + (Number(r.openQuantity) || 0), 0)}
        archiveDemandsCount={distinctDemandCount}
        colorCounter={colorCounter}
        onClose={() => setShowResetDataModal(false)}
        onResetPendingOnly={() => {
          setShowResetDataModal(false);
          executeResetPendingOrdersOnly(isDemoData);
        }}
        onResetPendingAndArchive={() => {
          setShowResetDataModal(false);
          executeClearPendingAndArchive();
        }}
        onHardResetAll={() => {
          setShowResetDataModal(false);
          handleHardResetEverything();
        }}
      />

      {/* Spotlight Command Palette, 2-Truck Balancer, Party History Drawer, Floating Calculator & 80mm Thermal Slip */}
      <SpotlightCommandModal
        open={showSpotlight}
        onClose={() => setShowSpotlight(false)}
        navTargets={SHEET_NAV_ITEMS.map((item) => ({
          id: item.id,
          label: item.label,
          shortcut: item.shortcut,
        }))}
        demandSummaries={getDistinctDemandSummaries(archive)}
        cleanedData={cleanedData}
        archive={archive}
        actions={
          [
            {
              id: 'toggle_focus',
              label: focusMode ? 'Exit Focus / Clean Mode' : 'Enter Focus / Clean Mode',
              hint: 'Hide sidebar & top bar for pure spreadsheet work',
              keywords: 'focus clean full screen hide sidebar zen',
              icon: 'focus',
              run: () => setFocusMode((v) => !v),
            },
            {
              id: 'open_balancer',
              label: '2-Truck Side-by-Side Balancer',
              hint: 'Move party stops between two trucks with live MT balance',
              keywords: 'truck balance split transfer move party side',
              icon: 'balancer',
              run: () => setShowTruckBalancer(true),
            },
            {
              id: 'open_thermal',
              label:
                currentMatrix && !currentMatrix.isMultiDemand
                  ? '80mm Thermal Gate Token / Bag-Bundle Tags'
                  : `Batch 80mm Thermal Slips PDF (${distinctDemandCount} Trucks)`,
              hint:
                currentMatrix && !currentMatrix.isMultiDemand
                  ? 'Print or download 80mm POS receipt slip / bag bundle tags'
                  : 'Download combined 80mm thermal gate token slips PDF for all archived demands',
              keywords: 'thermal 80mm slip gate token receipt print tag batch',
              icon: 'thermal',
              run: () => {
                if (currentMatrix && !currentMatrix.isMultiDemand) {
                  setShowThermalModal(true);
                } else if (distinctDemandCount > 0) {
                  void handleDownloadAllBatchThermalSlips();
                } else {
                  pushToast(
                    'warning',
                    'No Demand Ready',
                    'Pehle Quick Input me ek demand banayein ya Archive me saved demands check karein.'
                  );
                  setActiveTab('quick_input');
                }
              },
            },
            {
              id: 'toggle_sap_strip',
              label: showSapStrip ? 'Hide Mini SAP Quick-Punch Strip' : 'Open Mini SAP Quick-Punch Strip',
              hint: 'Floating Next SO + VL01N Items + Mark OBD strip across tabs',
              keywords: 'sap punch vl01n strip copy next so obd',
              icon: 'billing',
              run: () => setShowSapStrip((v) => !v),
            },
            {
              id: 'toggle_calc',
              label: showCalcWidget ? 'Hide Mini Weight & Freight Calc' : 'Open Mini Weight & Freight Calc',
              hint: 'Floating Bags ↔ KG ↔ MT ↔ Freight converter',
              keywords: 'calc calculator weight bags mt freight converter',
              icon: 'calc',
              run: () => setShowCalcWidget((v) => !v),
            },
            {
              id: 'open_theme',
              label: 'Themes, Display & Day/Night Scheduler',
              hint: 'Switch theme, table density, zoom, or auto sunrise/sunset',
              keywords: 'theme dark light sap excel tally schedule zoom size',
              icon: 'theme',
              run: () => setShowThemeModal(true),
            },
            {
              id: 'scan_qr',
              label: 'Scan Demand QR Code',
              hint: 'Camera / image QR scan to open or verify truck demand',
              keywords: 'qr scan camera demand slip',
              icon: 'qr',
              run: () => setShowQrScannerModal(true),
            },
            {
              id: 'toggle_sound',
              label: 'Toggle Sound Effects On / Off',
              hint: 'Mute or unmute dispatch chimes & alerts',
              keywords: 'sound audio mute bell chime voice',
              icon: 'sound',
              run: () => {
                const cur = loadSoundSettings();
                const next = saveSoundSettings({ ...cur, soundEnabled: !cur.soundEnabled });
                pushToast(
                  'info',
                  `Sound Effects ${next.soundEnabled ? 'ON' : 'Muted'}`,
                  next.soundEnabled ? 'Dispatch audio feedback enabled.' : 'All app sounds muted.'
                );
              },
            },
            {
              id: 'open_backup',
              label: 'Open Backup & Restore Manager',
              hint: 'Create snapshot, export Excel/JSON backup or Offline HTML',
              keywords: 'backup snapshot json restore offline html',
              icon: 'backup',
              run: () => setShowBackupModal(true),
            },
            {
              id: 'open_billing_challan',
              label: 'Delivery Challan & Billing Invoice Studio',
              hint: 'Generate GST/Dispatch Billing Invoice or Rule 55 Delivery Challan PDF',
              keywords: 'delivery challan billing invoice gst tax rate bill pdf',
              icon: 'billing',
              run: () => setShowDeliveryBillingModal(true),
            },
            {
              id: 'open_brand_stamp',
              label: 'App Rename, Firm Profile, Digital Stamp & Signature',
              hint: 'Rename app, upload/draw signature, generate rubber stamp',
              keywords: 'brand rename app name stamp signature seal firm company',
              icon: 'brand',
              run: () => setShowBrandStampModal(true),
            },
          ] satisfies SpotlightActionItem[]
        }
        onNavigateTab={(tab) => setActiveTab(tab)}
        onLoadDemand={handleLoadSingleDemand}
        onOpenPartyHistory={setPartyHistoryTarget}
        onQueuePartyToken={(tok) => {
          setRawParties((prev) => (prev.trim() ? `${prev.trim()} ${tok}` : tok));
          setActiveTab('quick_input');
        }}
      />

      <TruckBalancerModal
        open={showTruckBalancer}
        onClose={() => setShowTruckBalancer(false)}
        archive={archive}
        cleanedData={cleanedData}
        demandMeta={demandMeta}
        defaultBagWeightKg={defaultBagWeightKg}
        initialLeftDemandId={
          currentMatrix && !currentMatrix.isMultiDemand ? currentMatrix.demandId : undefined
        }
        isDemandIdLocked={isDemandIdLocked}
        onMoveRowBetweenDemands={handleMoveRowBetweenDemands}
      />

      <PartyHistoryDrawer
        target={partyHistoryTarget}
        onClose={() => setPartyHistoryTarget(null)}
        archive={archive}
        cleanedData={cleanedData}
        defaultBagWeightKg={defaultBagWeightKg}
        onLoadDemand={(id) => {
          setPartyHistoryTarget(null);
          handleLoadSingleDemand(id);
        }}
        onQueueToken={(tok, veh) => {
          setRawParties((prev) => (prev.trim() ? `${prev.trim()} ${tok}` : tok));
          if (veh) setVehicleNo(veh);
          setPartyHistoryTarget(null);
          setActiveTab('quick_input');
          pushToast('info', 'Party Queued', `Added ${tok}${veh ? ` -> ${veh}` : ''} in Quick Input.`);
        }}
      />

      <FloatingCalculatorWidget
        open={showCalcWidget}
        onClose={() => setShowCalcWidget(false)}
        defaultBagWeightKg={defaultBagWeightKg}
        currentMatrix={currentMatrix}
        archive={archive}
        demandMeta={demandMeta}
        vehicleDirectory={opsConfig.vehicleDirectory}
      />

      <FloatingSapPunchStrip
        open={showSapStrip}
        onClose={() => setShowSapStrip(false)}
        matrix={currentMatrix}
        materialSlocs={opsConfig.materialSlocs}
        onOpenMarkObd={() =>
          setMarkObdDefaultId(
            currentMatrix && !currentMatrix.isMultiDemand ? currentMatrix.demandId : ''
          )
        }
        onOpenDemandView={() => setActiveTab('demand_view')}
        onOpenSapPunchSheet={handleExportSapPunch}
      />

      <ThermalTicketModal
        open={showThermalModal}
        onClose={() => setShowThermalModal(false)}
        matrix={currentMatrix}
        archive={archive}
        logisticsMeta={currentMatrix ? getDemandMetaEntry(demandMeta, currentMatrix.demandId) : undefined}
        defaultBagWeightKg={defaultBagWeightKg}
        branding={activeBranding}
        shortNameAliases={shortNameAliases}
        onToast={(tone, title, detail) => pushToast(tone, title, detail || '')}
      />

      <BrandStampSignatureModal
        open={showBrandStampModal}
        onClose={() => setShowBrandStampModal(false)}
        branding={activeBranding}
        onSaveBranding={handleSaveBranding}
        notify={(tone, title, detail) => pushToast(tone, title, detail || '')}
      />

      <DeliveryBillingDocModal
        open={showDeliveryBillingModal}
        onClose={() => setShowDeliveryBillingModal(false)}
        activeMatrix={currentMatrix}
        archive={archive}
        cleanedData={cleanedData}
        demandMeta={demandMeta}
        defaultBagWeightKg={defaultBagWeightKg}
        branding={activeBranding}
        onSaveBranding={handleSaveBranding}
        savedSkuRates={opsConfig.billingSkuRates || {}}
        onSaveSkuRates={handleSaveBillingSkuRates}
        partyBillingDetails={opsConfig.partyBillingDetails || {}}
        onSavePartyBillingDetails={handleSavePartyBillingDetails}
        onAdvanceDocSequence={handleAdvanceDocSequence}
        onOpenBrandStudio={() => setShowBrandStampModal(true)}
        notify={(tone, title, detail) => pushToast(tone, title, detail || '')}
      />

      {/* Toast Notification Stack */}
      {toasts.length > 0 && (
        <div className="no-print fixed bottom-4 right-4 z-50 flex flex-col gap-2 max-w-sm w-full pointer-events-none">
          {toasts.map((t) => (
            <div
              key={t.id}
              className={`gd-toast-enter pointer-events-auto bg-white border rounded-lg shadow-lg px-4 py-3 flex items-start justify-between gap-3 text-xs ${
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
